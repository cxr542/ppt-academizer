from __future__ import annotations

import base64
import io
import json

from core.lecture.script_writer import OllamaClient, build_prompt, write_script
from core.lecture.slides import SlideText


def test_prompt_carries_source_text_and_rules():
    p = build_prompt(SlideText(3, "비용 효율화", "FinOps 20~30% 절감", ""), "통합 인터페이스", "결론")
    assert "FinOps 20~30% 절감" in p
    assert "그림의 글자가 깨져 보이면 원문 텍스트를 따르세요" in p
    assert "표의 수치는 빠짐없이" in p
    assert "이 슬라이드는" in p
    assert "통합 인터페이스" in p and "결론" in p


def test_prompt_puts_notes_first():
    p = build_prompt(SlideText(2, "t", "본문", "강사 노트"), "", "")
    assert p.index("강사 노트") < p.index("본문")
    assert "노트를 우선" in p


def test_prompt_for_image_only_slide():
    p = build_prompt(SlideText(4, "", "", ""), "", "")
    assert "원문 텍스트 없음" in p


def test_chat_strips_think_and_sends_image(monkeypatch):
    sent = {}

    def fake_urlopen(req, timeout):
        sent["body"] = json.loads(req.data)
        sent["url"] = req.full_url
        return io.BytesIO(json.dumps({"message": {"content": "<think>x</think> 대본입니다."}}).encode())

    monkeypatch.setattr("core.lecture.script_writer.urllib.request.urlopen", fake_urlopen)
    out = OllamaClient("http://o:11434", "gemma4:e4b").chat("p", b"PNG")
    assert out == "대본입니다."
    assert sent["url"] == "http://o:11434/api/chat"
    assert sent["body"]["model"] == "gemma4:e4b" and sent["body"]["stream"] is False
    assert sent["body"]["options"] == {"temperature": 0.4}
    assert sent["body"]["messages"][0]["images"] == [base64.b64encode(b"PNG").decode()]


def test_client_defaults_from_env(monkeypatch):
    monkeypatch.delenv("OLLAMA_URL", raising=False)
    monkeypatch.delenv("LECTURE_SCRIPT_MODEL", raising=False)
    c = OllamaClient()
    assert c.base_url == "http://ollama:11434" and c.model == "gemma4:e4b"
    monkeypatch.setenv("OLLAMA_URL", "http://x:1/")
    monkeypatch.setenv("LECTURE_SCRIPT_MODEL", "m")
    c = OllamaClient()
    assert c.base_url == "http://x:1" and c.model == "m"


def test_network_error_propagates(monkeypatch):
    import urllib.error

    def boom(req, timeout):
        raise urllib.error.URLError("down")

    monkeypatch.setattr("core.lecture.script_writer.urllib.request.urlopen", boom)
    import pytest
    with pytest.raises(urllib.error.URLError):
        OllamaClient("http://o", "m").chat("p", b"x")


def test_write_script_reads_png_and_prompts(tmp_path):
    png = tmp_path / "s.png"
    png.write_bytes(b"IMG")
    calls = {}

    class Fake:
        def chat(self, prompt, image_png):
            calls["prompt"], calls["img"] = prompt, image_png
            return "결과"

    out = write_script(png, SlideText(1, "제목", "본문", ""), "", "다음", Fake())
    assert out == "결과" and calls["img"] == b"IMG" and "본문" in calls["prompt"]
