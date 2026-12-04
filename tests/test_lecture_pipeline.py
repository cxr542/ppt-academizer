from __future__ import annotations

import time
from pathlib import Path
from urllib.error import URLError

import pytest

from core.lecture.jobs import JobStore
from core.lecture.pipeline import LectureDeps, RenderRejected, prepare_job, render_job, start_render
from core.lecture.slides import SlideText


@pytest.fixture(autouse=True)
def no_real_sleep(monkeypatch):
    from core.lecture import pipeline
    monkeypatch.setattr(pipeline, "_sleep", lambda s: None)


class FakeSynth:
    def __init__(self, fail=False):
        self.calls = []
        self.fail = fail

    def synthesize(self, text):
        if self.fail:
            raise URLError("tts down")
        self.calls.append(text)
        return b"RIFFfake"


def make_deps(tmp_path, n=3, write_fail=False, synth=None, convert_fail=False, pngs=None):
    segments_seen = []

    def render_pngs(src, out_dir):
        if convert_fail:
            raise RuntimeError("soffice")
        out_dir = Path(out_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        res = []
        for i in range(1, (pngs if pngs is not None else n) + 1):
            p = out_dir / ("%02d.png" % i)
            p.write_bytes(b"png")
            res.append(p)
        return res

    def extract_texts(src):
        return [SlideText(i, "제목%d" % i, "본문", "노트" if i == 2 else "") for i in range(1, n + 1)]

    titles = []

    def write_script(png, slide, prev_t, next_t):
        titles.append((prev_t, next_t))
        if write_fail:
            raise URLError("ollama down")
        return "대본%d" % slide.index

    def assemble(segments, out, work_dir):
        segments_seen.extend(segments)
        Path(out).write_bytes(b"mp4")
        return Path(out)

    deps = LectureDeps(render_pngs=render_pngs, extract_texts=extract_texts,
                       write_script=write_script, synthesizer=synth or FakeSynth(),
                       assemble=assemble, pronunciation=[("CMP", "씨엠피")])
    deps.segments_seen = segments_seen
    deps.titles = titles
    return deps


def new_job(tmp_path):
    store = JobStore(tmp_path / "jobs")
    return store, store.create(b"pptx").id


def test_prepare_goes_to_scripts_ready_with_progress(tmp_path):
    store, jid = new_job(tmp_path)
    deps = make_deps(tmp_path)
    prepare_job(store, jid, deps)
    job = store.get(jid)
    assert job.status == "scripts_ready" and job.progress == 1.0
    assert [s["script"] for s in job.slides] == ["대본1", "대본2", "대본3"]
    assert job.slides[1]["has_notes"] is True and job.slides[0]["has_notes"] is False
    assert deps.titles == [("", "제목2"), ("제목1", "제목3"), ("제목2", "")]
    assert (job.dir / "slides" / "01.png").exists()


def test_prepare_marks_failed_when_ollama_down(tmp_path):
    store, jid = new_job(tmp_path)
    prepare_job(store, jid, make_deps(tmp_path, write_fail=True))
    job = store.get(jid)
    assert job.status == "failed" and job.error_code == "script_failed"


def test_prepare_convert_failures(tmp_path):
    store, jid = new_job(tmp_path)
    prepare_job(store, jid, make_deps(tmp_path, convert_fail=True))
    assert store.get(jid).error_code == "convert_failed"
    store, jid = new_job(tmp_path)
    prepare_job(store, jid, make_deps(tmp_path, pngs=2))
    assert store.get(jid).error_code == "convert_failed"


def test_render_rejects_wrong_count_and_not_ready(tmp_path):
    store, jid = new_job(tmp_path)
    deps = make_deps(tmp_path)
    with pytest.raises(RenderRejected) as e:
        render_job(store, jid, ["a"], deps)
    assert e.value.code == "not_ready" and store.get(jid).status == "queued"
    prepare_job(store, jid, deps)
    with pytest.raises(RenderRejected) as e:
        render_job(store, jid, ["a"], deps)
    assert e.value.code == "count_mismatch" and store.get(jid).status == "scripts_ready"


def test_render_uses_speech_text_and_silence_for_empty(tmp_path):
    store, jid = new_job(tmp_path)
    synth = FakeSynth()
    deps = make_deps(tmp_path, synth=synth)
    prepare_job(store, jid, deps)
    render_job(store, jid, ["CMP 20%", "", "  "], deps)
    job = store.get(jid)
    assert synth.calls == ["씨엠피 이십 퍼센트"]
    assert deps.segments_seen[1].wav is None and deps.segments_seen[0].wav is not None
    assert job.status == "done" and job.progress == 1.0
    assert (job.dir / "lecture.mp4").exists()
    assert job.slides[0]["script"] == "CMP 20%"


def test_render_marks_failed_when_tts_down(tmp_path):
    store, jid = new_job(tmp_path)
    deps = make_deps(tmp_path, synth=FakeSynth(fail=True))
    prepare_job(store, jid, deps)
    render_job(store, jid, ["a", "b", "c"], deps)
    assert store.get(jid).error_code == "tts_failed" and store.get(jid).status == "failed"


def test_render_marks_failed_when_assemble_fails(tmp_path):
    store, jid = new_job(tmp_path)
    deps = make_deps(tmp_path)
    prepare_job(store, jid, deps)

    def boom(*a, **k):
        raise RuntimeError("ffmpeg")

    deps.assemble = boom
    render_job(store, jid, ["a", "b", "c"], deps)
    assert store.get(jid).error_code == "render_failed"


def test_get_rejects_bad_ids(tmp_path):
    store = JobStore(tmp_path)
    assert store.get("../etc") is None and store.get("A" * 32) is None
    assert store.get("0" * 32) is None


def test_purge_expired(tmp_path):
    store = JobStore(tmp_path, ttl_seconds=100)
    old, new = store.create(b"x"), store.create(b"y")
    old.created_at = 1000.0
    store.save(old)
    new.created_at = 1090.0
    store.save(new)
    assert store.purge_expired(1150.0) == 1
    assert store.get(old.id) is None and store.get(new.id) is not None


def test_fail_interrupted_after_restart(tmp_path):
    store = JobStore(tmp_path)
    job = store.create(b"x")
    job.status = "preparing"
    store.save(job)
    done = store.create(b"y")
    done.status = "done"
    store.save(done)
    store2 = JobStore(tmp_path)
    assert store2.fail_interrupted() == 1
    assert store2.get(job.id).status == "failed" and store2.get(job.id).error_code == "interrupted"
    assert store2.get(done.id).status == "done"


def test_start_render_claims_once(tmp_path):
    store, jid = new_job(tmp_path)
    deps = make_deps(tmp_path)
    prepare_job(store, jid, deps)
    start_render(store, jid, ["a", "b", "c"])
    assert store.get(jid).status == "rendering"
    with pytest.raises(RenderRejected) as e:
        start_render(store, jid, ["a", "b", "c"])
    assert e.value.code == "not_ready"
    render_job(store, jid, ["a", "b", "c"], deps, claimed=True)
    job = store.get(jid)
    assert job.status == "done" and (job.dir / "lecture.mp4").exists()


def test_purge_removes_orphans_and_tmp_files(tmp_path):
    import os
    store = JobStore(tmp_path, ttl_seconds=100)
    orphan = tmp_path / ("a" * 32)
    orphan.mkdir()
    os.utime(str(orphan), (1000.0, 1000.0))
    job = store.create(b"x")
    stale = job.dir / "job.json.abcd1234.tmp"
    stale.write_text("{")
    os.utime(str(stale), (time.time() - 120, time.time() - 120))
    fresh = job.dir / "job.json.ffff0000.tmp"
    fresh.write_text("{")  # may belong to a save() in flight
    assert store.purge_expired(time.time()) == 1
    assert not orphan.exists() and job.dir.exists()
    assert not stale.exists() and fresh.exists()


def test_purge_ignores_non_job_directories(tmp_path):
    import os
    store = JobStore(tmp_path, ttl_seconds=100)
    other = tmp_path / "lost+found"
    other.mkdir()
    os.utime(str(other), (1000.0, 1000.0))
    assert store.purge_expired(time.time()) == 0
    assert other.exists()


def test_start_render_retries_tts_and_render_failures(tmp_path):
    for code in ("tts_failed", "render_failed"):
        store, jid = new_job(tmp_path / code)
        deps = make_deps(tmp_path)
        prepare_job(store, jid, deps)
        job = store.get(jid)
        job.status, job.error_code = "failed", code
        store.save(job)
        start_render(store, jid, ["a", "b", "c"])
        got = store.get(jid)
        assert got.status == "rendering" and got.error_code is None


def test_start_render_does_not_retry_other_failures(tmp_path):
    for code in ("convert_failed", "script_failed", "interrupted"):
        store, jid = new_job(tmp_path / code)
        job = store.get(jid)
        job.status, job.error_code = "failed", code
        store.save(job)
        with pytest.raises(RenderRejected):
            start_render(store, jid, [])


# --- one slide the voice model rejects must not sink the whole job (2026-12-04) ------------------

class PickySynth:
    """Rejects text containing a bad character the way the voice service does (HTTP 500)."""

    def __init__(self, bad="★", error=None):
        self.bad, self.calls, self.error = bad, [], error

    def synthesize(self, text):
        self.calls.append(text)
        if self.bad in text:
            from urllib.error import HTTPError
            raise self.error or HTTPError("http://tts/synthesize", 500, "boom", {}, None)
        return b"RIFFfake"


def test_render_retries_a_rejected_slide_with_plain_text(tmp_path):
    store, jid = new_job(tmp_path)
    synth = PickySynth()
    deps = make_deps(tmp_path, synth=synth)
    prepare_job(store, jid, deps)
    render_job(store, jid, ["좋아요 ★ 끝", "둘째", "셋째"], deps)
    assert store.get(jid).status == "done"
    assert synth.calls[:2] == ["좋아요 ★ 끝", "좋아요 끝"]


def test_render_records_which_slide_failed(tmp_path):
    store, jid = new_job(tmp_path)

    class AlwaysBadSecond(PickySynth):
        def synthesize(self, text):
            from urllib.error import HTTPError
            self.calls.append(text)
            if text.startswith("둘째"):
                raise HTTPError("http://tts/synthesize", 500, "boom", {}, None)
            return b"RIFFfake"

    deps = make_deps(tmp_path, synth=AlwaysBadSecond())
    prepare_job(store, jid, deps)
    render_job(store, jid, ["첫째", "둘째", "셋째"], deps)
    job = store.get(jid)
    assert job.status == "failed" and job.error_code == "tts_failed"
    assert job.error_slide == 2
    assert job.to_public()["error_slide"] == 2
    start_render(store, jid, ["첫째", "둘째 수정", "셋째"])
    assert store.get(jid).error_slide is None


def test_render_waits_and_retries_while_the_voice_service_warms_up(tmp_path, monkeypatch):
    from core.lecture import pipeline
    waits = []
    monkeypatch.setattr(pipeline, "_sleep", waits.append)

    class WarmingSynth:
        def __init__(self):
            self.calls = 0

        def synthesize(self, text):
            self.calls += 1
            if self.calls <= 2:
                raise URLError("tts warming up")
            return b"RIFFfake"

    store, jid = new_job(tmp_path)
    synth = WarmingSynth()
    deps = make_deps(tmp_path, synth=synth)
    prepare_job(store, jid, deps)
    render_job(store, jid, ["하나", "둘", "셋"], deps)
    assert store.get(jid).status == "done"
    assert waits == [5, 10]


def test_render_gives_up_when_the_voice_service_stays_unreachable(tmp_path, monkeypatch):
    from core.lecture import pipeline
    waits = []
    monkeypatch.setattr(pipeline, "_sleep", waits.append)
    store, jid = new_job(tmp_path)
    synth = PickySynth(error=URLError("tts down"))
    deps = make_deps(tmp_path, synth=synth)
    prepare_job(store, jid, deps)
    render_job(store, jid, ["★ 하나", "둘", "셋"], deps)
    assert synth.calls == ["★ 하나"] * 4
    assert waits == [5, 10, 20]
    job = store.get(jid)
    assert job.status == "failed" and job.error_code == "tts_failed" and job.error_slide == 1
