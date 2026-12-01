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
    """Mimics melo.api.TTS: splits on commas unless told otherwise, returns float audio."""

    class _D:
        spk2id = {"KR": 3}
        sampling_rate = 100

    def __init__(self):
        self.hps = type("H", (), {"data": self._D()})()
        self.calls = []

    @staticmethod
    def split_sentences_into_pieces(text, language, quiet=False):
        return [p.strip() for p in text.split(",") if p.strip()]

    def tts_to_file(self, text, speaker, output_path=None, speed=1.0, quiet=False):
        pieces = self.split_sentences_into_pieces(text, "KR", quiet)
        self.calls.append((pieces, speaker, speed))
        audio = [0.5] * (10 * len(pieces))  # 0.1 s per piece at 100 Hz
        assert output_path is None
        return audio


def _wav_info(data):
    import io
    import wave

    with wave.open(io.BytesIO(data)) as w:
        return w.getframerate(), w.getnframes(), w.getnchannels(), w.getsampwidth()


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
    assert _wav_info(r.content)[0] == 100
    client.post("/synthesize", json={"text": "또", "speed": 0.9})
    assert len(made) == 1  # model built once
    assert client.post("/synthesize", json={"text": "  "}).status_code == 422


def test_synthesizes_whole_sentences_without_comma_splits():
    model = FakeMelo()
    client = AsgiClient(create_app(lambda: model))
    r = client.post("/synthesize", json={"text": "첫 문장은 쉼표, 그리고 쉼표를 포함합니다. 둘째 문장입니다!"})
    assert r.status_code == 200
    # one synthesis call per sentence, commas kept inside the sentence
    assert [c[0] for c in model.calls] == [["첫 문장은 쉼표, 그리고 쉼표를 포함합니다."], ["둘째 문장입니다!"]]
    rate, frames, channels, width = _wav_info(r.content)
    from tts.server import SENTENCE_GAP_SECONDS

    # 0.1 s + gap + 0.1 s at 100 Hz, mono 16-bit
    assert (rate, channels, width) == (100, 1, 2)
    assert frames == 10 + int(100 * SENTENCE_GAP_SECONDS) + 10


def test_split_sentences():
    from tts.server import split_sentences

    assert split_sentences("하나, 둘. 셋입니다! 넷?") == ["하나, 둘.", "셋입니다!", "넷?"]
    assert split_sentences("마침표 없는 문장") == ["마침표 없는 문장"]
    long = "가" * 100 + ", " + "나" * 100 + ", " + "다" * 10 + "."
    parts = split_sentences(long, max_len=180)
    assert all(len(p) <= 180 for p in parts) and "".join(parts).replace(" ", "") == long.replace(" ", "")
