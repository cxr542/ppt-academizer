"""HTTP client for the MeloTTS service (urllib only)."""

from __future__ import annotations

import json
import os
import urllib.request
from typing import Optional

try:  # Protocol is in typing from 3.8
    from typing import Protocol
except ImportError:  # pragma: no cover
    Protocol = object  # type: ignore


class Synthesizer(Protocol):
    def synthesize(self, text: str) -> bytes:
        """Return WAV bytes for text."""


class HttpSynthesizer:
    def __init__(self, base_url: Optional[str] = None, timeout: float = 120):
        url = base_url or os.environ.get("LECTURE_TTS_URL") or "http://tts:8000"
        self.base_url = url.rstrip("/")
        self.timeout = timeout

    def synthesize(self, text: str) -> bytes:
        req = urllib.request.Request(
            self.base_url + "/synthesize",
            data=json.dumps({"text": text, "speed": 1.0}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=self.timeout) as resp:
            return resp.read()

    def healthy(self, timeout: float = 1.0) -> bool:
        try:
            req = urllib.request.Request(self.base_url + "/health", method="GET")
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return getattr(resp, "status", 200) == 200
        except Exception:
            return False
