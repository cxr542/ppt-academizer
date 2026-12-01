"""MeloTTS HTTP service. melo/torch are imported lazily (not at module top)."""

from __future__ import annotations

import io
import re
import threading
import wave
from array import array
from typing import Any, Callable, List, Optional

from fastapi import FastAPI, HTTPException
from fastapi.responses import Response
from pydantic import BaseModel


class SynthesizeRequest(BaseModel):
    text: str
    speed: float = 1.0


SENTENCE_GAP_SECONDS = 0.1  # MeloTTS already trails each sentence with ~0.9 s
_SENTENCE_END = re.compile(r"(?<=[.!?])\s+")


def split_sentences(text: str, max_len: int = 180) -> List[str]:
    """Split on sentence ends (. ! ?) only; very long sentences fall back to commas.

    MeloTTS splits Korean text at every comma and synthesizes each piece on its own,
    which resets the intonation mid-sentence and sounds choppy. We hand it whole
    sentences instead and let the model voice commas as short pauses.
    """
    out: List[str] = []
    for sent in (s.strip() for s in _SENTENCE_END.split(text.strip())):
        if not sent:
            continue
        if len(sent) <= max_len:
            out.append(sent)
            continue
        chunk = ""
        for piece in re.split(r"(?<=,)\s*", sent):
            if chunk and len(chunk) + 1 + len(piece) > max_len:
                out.append(chunk)
                chunk = piece
            else:
                chunk = (chunk + " " + piece).strip() if chunk else piece
        if chunk:
            out.append(chunk)
    return out


def _to_wav(samples: List[float], rate: int) -> bytes:
    pcm = array("h", (max(-32767, min(32767, int(x * 32767))) for x in samples))
    buf = io.BytesIO()
    with wave.open(buf, "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(rate)
        w.writeframes(pcm.tobytes())
    return buf.getvalue()


def synthesize_sentences(model: Any, speaker: int, text: str, speed: float = 1.0) -> bytes:
    """One MeloTTS call per sentence (its own comma splitting disabled), joined with a pause."""
    model.split_sentences_into_pieces = lambda t, language, quiet=False: [t]
    rate = int(model.hps.data.sampling_rate)
    gap = [0.0] * int(rate * SENTENCE_GAP_SECONDS)
    samples: List[float] = []
    for i, sentence in enumerate(split_sentences(text)):
        audio = model.tts_to_file(sentence, speaker, None, speed=speed, quiet=True)
        if i:
            samples.extend(gap)
        samples.extend(audio.tolist() if hasattr(audio, "tolist") else list(audio))
    return _to_wav(samples, rate)


def _device() -> str:
    try:
        import torch  # type: ignore
        return "cuda" if torch.cuda.is_available() else "cpu"
    except Exception:
        return "cpu"


def _default_model_factory() -> Any:
    from melo.api import TTS  # type: ignore
    return TTS(language="KR", device=_device())


def create_app(model_factory: Callable[[], Any]) -> FastAPI:
    app = FastAPI()
    state = {"model": None}  # type: dict
    build_lock = threading.Lock()
    run_lock = threading.Lock()

    def get_model() -> Any:
        if state["model"] is None:
            with build_lock:
                if state["model"] is None:
                    state["model"] = model_factory()
        return state["model"]

    @app.get("/health")
    def health():
        return {"ok": True, "device": _device()}

    @app.post("/synthesize")
    def synthesize(req: SynthesizeRequest):
        text = req.text.strip()
        if not text:
            raise HTTPException(status_code=422, detail="text is empty")
        with run_lock:
            model = get_model()
            speaker = model.hps.data.spk2id["KR"]
            data = synthesize_sentences(model, speaker, text, speed=req.speed)
        return Response(content=data, media_type="audio/wav")

    return app


def _app_from_env() -> Optional[FastAPI]:
    return create_app(_default_model_factory)


app = _app_from_env()
