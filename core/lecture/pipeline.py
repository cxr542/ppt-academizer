"""Prepare (scripts) and render (video) pipeline for lecture jobs."""

from __future__ import annotations

import functools
import logging
import threading
import time
import urllib.error
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, List, Optional, Tuple

from core.lecture.jobs import Job, JobStore
from core.lecture.script_writer import OllamaClient, deck_glossary, write_script
from core.lecture.slides import SlideText, extract_slide_texts, render_slide_pngs
from core.lecture.speech_text import load_pronunciation, plain_speech_text, to_speech_text
from core.lecture.tts_client import HttpSynthesizer, Synthesizer
from core.lecture.video import Segment, assemble_video

log = logging.getLogger("ppt-academizer.lecture")
_RENDER_LOCK = threading.Lock()
_RETRYABLE = ('tts_failed', 'render_failed')  # slides intact; only synthesis/assembly failed
_TTS_RETRY_WAITS = (5, 10, 20)  # seconds; the voice model can still be warming up after a restart
_sleep = time.sleep


class RenderRejected(Exception):
    def __init__(self, code: str):
        super().__init__(code)
        self.code = code


@dataclass
class LectureDeps:
    render_pngs: Callable[[Path, Path], List[Path]]
    extract_texts: Callable[[Path], List[SlideText]]
    write_script: Callable[[Path, SlideText, str, str], str]
    synthesizer: Synthesizer
    assemble: Callable[[List[Segment], Path, Path], Path]
    pronunciation: List[Tuple[str, str]]

    @classmethod
    def default(cls) -> "LectureDeps":
        client = OllamaClient()
        return cls(
            render_pngs=render_slide_pngs,
            extract_texts=extract_slide_texts,
            write_script=functools.partial(write_script, client=client),
            synthesizer=HttpSynthesizer(),
            assemble=assemble_video,
            pronunciation=load_pronunciation(),
        )


def _fail(store: JobStore, job: Job, code: str, msg: str, slide: Optional[int] = None) -> None:
    log.exception(msg)
    job.status = "failed"
    job.error_code = code
    job.error_slide = slide
    try:
        store.save(job)
    except Exception:
        log.exception("could not persist failed job state")


def prepare_job(store: JobStore, job_id: str, deps: LectureDeps) -> None:
    job = store.get(job_id)
    if job is None:
        return
    try:
        job.status = "preparing"
        job.progress = 0.0
        store.save(job)
        source = job.dir / "source.pptx"
        try:
            pngs = list(deps.render_pngs(source, job.dir / "slides"))
            texts = list(deps.extract_texts(source))
            if len(pngs) != len(texts):
                raise ValueError("png count %d != text count %d" % (len(pngs), len(texts)))
        except Exception:
            _fail(store, job, "convert_failed", "lecture convert failed (job %s)" % job_id)
            return
        slides = []
        total = len(texts)
        terms = deck_glossary(texts)
        for st in texts:
            st.glossary = terms
        try:
            for i, (png, st) in enumerate(zip(pngs, texts)):
                prev_t = texts[i - 1].title if i > 0 else ""
                next_t = texts[i + 1].title if i + 1 < total else ""
                script = deps.write_script(png, st, prev_t, next_t)
                slides.append({"index": st.index, "has_notes": bool(st.notes), "script": script})
                job.slides = slides
                job.progress = (i + 1) / total
                store.save(job)
        except Exception:
            _fail(store, job, "script_failed", "lecture script failed (job %s)" % job_id,
                  slide=len(slides) + 1)
            return
        job.slides = slides
        job.status = "scripts_ready"
        job.progress = 1.0
        store.save(job)
    except Exception:
        _fail(store, job, "convert_failed", "lecture prepare crashed (job %s)" % job_id)


def _synthesize_slide(deps: LectureDeps, script: str) -> bytes:
    """One slide's voice.

    - The service rejects the text (HTTP error): retry once with plain text.
    - The service is unreachable or times out (e.g. the model is still loading after a restart):
      wait and retry a few times before giving up.
    """
    text = to_speech_text(script, deps.pronunciation)
    waits = list(_TTS_RETRY_WAITS)
    while True:
        try:
            return deps.synthesizer.synthesize(text)
        except urllib.error.HTTPError:
            plain = plain_speech_text(text)
            if not plain or plain == text:
                raise
            log.warning("voice service rejected a slide; retrying with plain text")
            return deps.synthesizer.synthesize(plain)
        except OSError:  # URLError, connection refused, timeouts
            if not waits:
                raise
            wait = waits.pop(0)
            log.warning("voice service not ready; retrying in %ss", wait)
            _sleep(wait)


def start_render(store: JobStore, job_id: str, scripts: List[str]) -> None:
    """Validate and atomically claim a job for rendering (raises RenderRejected)."""
    with _RENDER_LOCK:
        job = store.get(job_id)
        retryable = job is not None and job.status == "failed" and job.error_code in _RETRYABLE
        if job is None or (job.status != "scripts_ready" and not retryable):
            raise RenderRejected("not_ready")
        if len(scripts) != len(job.slides):
            raise RenderRejected("count_mismatch")
        for slide, script in zip(job.slides, scripts):
            slide["script"] = script
        job.status = "rendering"
        job.error_code = None
        job.error_slide = None
        job.progress = 0.0
        store.save(job)


def render_job(store: JobStore, job_id: str, scripts: List[str], deps: LectureDeps,
               claimed: bool = False) -> None:
    if not claimed:
        start_render(store, job_id, scripts)
    job = store.get(job_id)
    if job is None:
        return
    try:
        total = len(scripts)
        audio_dir = job.dir / "audio"
        audio_dir.mkdir(exist_ok=True)
        segments = []
        slide_no = 0
        try:
            for i, script in enumerate(scripts, 1):
                slide_no = i
                png = job.dir / "slides" / ("%02d.png" % i)
                if script.strip() == "":
                    segments.append(Segment(png, None))
                else:
                    wav_bytes = _synthesize_slide(deps, script)
                    wav = audio_dir / ("%02d.wav" % i)
                    wav.write_bytes(wav_bytes)
                    segments.append(Segment(png, wav))
                job.progress = 0.9 * i / total
                store.save(job)
        except Exception:
            _fail(store, job, "tts_failed", "lecture tts failed (job %s, slide %d)" % (job_id, slide_no),
                  slide=slide_no)
            return
        try:
            deps.assemble(segments, job.dir / "lecture.mp4", job.dir / "work")
        except Exception:
            _fail(store, job, "render_failed", "lecture render failed (job %s)" % job_id)
            return
        job.status = "done"
        job.progress = 1.0
        store.save(job)
    except Exception:
        _fail(store, job, "render_failed", "lecture render crashed (job %s)" % job_id)
