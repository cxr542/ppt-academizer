"""Readiness check for the lecture-video feature (never raises)."""

from __future__ import annotations

import json
import os
import shutil
import time
import urllib.request
from typing import Callable, Optional, Tuple

from core.lecture.tts_client import HttpSynthesizer

_CACHE_SECONDS = 30.0
_cache: Optional[Tuple[float, bool]] = None
_clock: Callable[[], float] = time.monotonic


def reset_cache(clock: Optional[Callable[[], float]] = None) -> None:
    """Drop the cached network result (tests); optionally inject a clock."""
    global _cache, _clock
    _cache = None
    _clock = clock or time.monotonic


def _norm(name: str) -> str:
    name = (name or "").strip()
    return name[: -len(":latest")] if name.endswith(":latest") else name


def _network_ok() -> bool:
    base = (os.environ.get("OLLAMA_URL") or "http://ollama:11434").rstrip("/")
    want = _norm(os.environ.get("LECTURE_SCRIPT_MODEL") or "gemma4:e4b")
    try:
        with urllib.request.urlopen(base + "/api/tags", timeout=1.0) as resp:
            if getattr(resp, "status", 200) != 200:
                return False
            data = json.loads(resp.read().decode("utf-8"))
        have = {_norm(m.get("name", "")) for m in data.get("models", []) if isinstance(m, dict)}
        if want not in have:
            return False
    except Exception:
        return False
    try:
        return bool(HttpSynthesizer().healthy())
    except Exception:
        return False


def lecture_configured() -> bool:
    global _cache
    try:
        if not os.environ.get("STUDIO_TOKEN_SECRET", "").strip():
            return False
        for tool in ("soffice", "pdftoppm", "ffmpeg"):
            if shutil.which(tool) is None:
                return False
        now = _clock()
        if _cache is not None and now - _cache[0] < _CACHE_SECONDS:
            return _cache[1]
        ok = _network_ok()
        _cache = (now, ok)
        return ok
    except Exception:
        return False
