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
    assert p.index("[강사 노트]") < p.index("[슬라이드 원문 텍스트]")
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


# --- script prompt and cleanup (k8s / CONTRABASS test decks, 2026-12-04) ----------------------

def test_prompt_forbids_markup_notes_and_unspeakable_things():
    p = build_prompt(SlideText(1, "t", "본문", ""), "", "")
    assert "백틱" in p and "마크다운" in p
    assert "URL" in p and "이메일" in p
    assert "수식 기호" in p
    assert "강사 노트" in p and "언급" in p


def test_clean_script_drops_markdown_marks():
    from core.lecture.script_writer import clean_script
    raw = "## 제목\n- **핵심**은 `index.html` 입니다.\n* 둘째 문장입니다."
    assert clean_script(raw) == "제목\n핵심은 index.html 입니다.\n둘째 문장입니다."
    assert clean_script("평범한 대본입니다.") == "평범한 대본입니다."


def test_write_script_returns_cleaned_text(tmp_path):
    png = tmp_path / "s.png"
    png.write_bytes(b"IMG")

    class Fake:
        def chat(self, prompt, image_png):
            return "**중요** `nginx` 설정입니다."

    assert write_script(png, SlideText(1, "t", "x", ""), "", "", Fake()) == "중요 nginx 설정입니다."


def test_deck_glossary_lists_terms_seen_on_two_or_more_slides():
    from core.lecture.script_writer import deck_glossary

    texts = [
        SlideText(1, "VMware 윈백 전략", "콘트라베이스 도입", ""),
        SlideText(2, "시장", "윈백 매출 증가를 보여줍니다", ""),
        SlideText(3, "콘트라베이스", "VMware 대안입니다", ""),
    ]
    terms = deck_glossary(texts).split(", ")
    assert set(terms) >= {"VMware", "윈백", "콘트라베이스"}
    assert "보여줍니다" not in terms and "시장" not in terms  # one slide, or a verb ending


def test_deck_glossary_is_capped_and_empty_for_a_one_slide_deck():
    from core.lecture.script_writer import GLOSSARY_MAX_TERMS, deck_glossary

    assert deck_glossary([SlideText(1, "윈백", "윈백", "")]) == ""
    word = ["용어%s" % chr(0xAC00 + i) for i in range(30)]
    many = [SlideText(i, " ".join(word), "", "") for i in (1, 2)]
    assert len(deck_glossary(many).split(", ")) == GLOSSARY_MAX_TERMS


def test_prompt_carries_deck_glossary():
    p = build_prompt(SlideText(5, "", "", "", glossary="윈백, 콘트라베이스"), "", "")
    assert "[이 덱의 용어]" in p and "윈백, 콘트라베이스" in p
    assert "[이 덱의 용어]" not in build_prompt(SlideText(5, "", "", ""), "", "")
