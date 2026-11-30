from __future__ import annotations

import json

from core.lecture import tts_client
from core.lecture.tts_client import HttpSynthesizer
from tests.asgi_client import AsgiClient
from tts.server import create_app

WAV = b"RIFF\x00\x00\x00\x00WAVEfmt "


class _Resp:
    def __init__(self, body, status=200):
        self._body, self.status = body, status

    def read(self):
        return self._body

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


def test_http_synthesizer_posts_text(monkeypatch):
    seen = {}

    def fake_urlopen(req, timeout=None):
        seen["url"] = req.full_url
        seen["sent"] = json.loads(req.data.decode("utf-8"))
        seen["timeout"] = timeout
        return _Resp(WAV)

    monkeypatch.setattr(tts_client.urllib.request, "urlopen", fake_urlopen)
    wav = HttpSynthesizer(base_url="http://x:1/").synthesize("안녕하세요")
    assert seen["sent"] == {"text": "안녕하세요", "speed": 1.0}
    assert seen["url"] == "http://x:1/synthesize"
    assert wav == WAV


def test_http_synthesizer_default_url_from_env(monkeypatch):
    monkeypatch.delenv("LECTURE_TTS_URL", raising=False)
    assert HttpSynthesizer().base_url == "http://tts:8000"
    monkeypatch.setenv("LECTURE_TTS_URL", "http://h:9")
    assert HttpSynthesizer().base_url == "http://h:9"


def test_healthy(monkeypatch):
    monkeypatch.setattr(tts_client.urllib.request, "urlopen",
                        lambda req, timeout=None: _Resp(b"{}", 200))
    assert HttpSynthesizer(base_url="http://x").healthy() is True

    def boom(req, timeout=None):
        raise OSError("down")

    monkeypatch.setattr(tts_client.urllib.request, "urlopen", boom)
    assert HttpSynthesizer(base_url="http://x").healthy() is False


class FakeMelo:
    class _D:
        spk2id = {"KR": 3}

    class hps:
        data = None

    def __init__(self):
        self.hps = type("H", (), {"data": self._D()})()
        self.calls = []

    def tts_to_file(self, text, speaker, path, speed=1.0):
        self.calls.append((text, speaker, speed))
        with open(path, "wb") as f:
            f.write(WAV)


def test_tts_app_synthesize_and_reject_empty():
    made = []

    def factory():
        made.append(1)
        return FakeMelo()

    client = AsgiClient(create_app(factory))
    h = client.get("/health").json()
    assert h["ok"] is True and h["device"] in ("cuda", "cpu")
    r = client.post("/synthesize", json={"text": "안녕"})
    assert r.status_code == 200
    assert r.headers["content-type"] == "audio/wav"
    assert r.content == WAV
    client.post("/synthesize", json={"text": "또", "speed": 0.9})
    assert len(made) == 1  # model built once
    assert client.post("/synthesize", json={"text": "  "}).status_code == 422
