"""MeloTTS HTTP service. melo/torch are imported lazily (not at module top)."""

from __future__ import annotations

import os
import tempfile
import threading
from typing import Any, Callable, Optional

from fastapi import FastAPI, HTTPException
from fastapi.responses import Response
from pydantic import BaseModel


class SynthesizeRequest(BaseModel):
    text: str
    speed: float = 1.0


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
            fd, path = tempfile.mkstemp(suffix=".wav")
            os.close(fd)
            try:
                model.tts_to_file(text, speaker, path, speed=req.speed)
                with open(path, "rb") as f:
                    data = f.read()
            finally:
                try:
                    os.remove(path)
                except OSError:
                    pass
        return Response(content=data, media_type="audio/wav")

    return app


def _app_from_env() -> Optional[FastAPI]:
    return create_app(_default_model_factory)


app = _app_from_env()
