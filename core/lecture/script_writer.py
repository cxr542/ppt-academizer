"""Lecture script drafting with an Ollama vision model (urllib only)."""

from __future__ import annotations

import base64
import json
import os
import re
import urllib.request
from pathlib import Path
from typing import Optional

from core.lecture.slides import SlideText

_RULES = """당신은 IT 교육 강사입니다. 이 슬라이드 한 장을 수강생에게 설명하는 강의 대본을 한국어로 쓰세요.
- 4~7문장, 말하듯 자연스럽게, 존댓말("~입니다", "~해요" 섞어도 됨)
- "이 슬라이드는" 같은 표현으로 시작하지 말 것
- 슬라이드에 없는 사실을 지어내지 말 것. 표의 수치는 빠짐없이 다루세요
- 그림의 글자가 깨져 보이면 원문 텍스트를 따르세요. 원문이 없으면 "이 덱의 용어" 목록의 표기를 따르세요
- 노트가 있으면 노트를 우선 반영하세요. 단, "강사 노트에 나와 있듯이"처럼 노트나 슬라이드를 언급하지 말고 내용만 말하세요
- 마크다운과 백틱(`), 별표, 제목·목록 기호는 쓰지 말 것. 코드, 명령어, 파일 경로는 읽는 말로 풀어 쓰거나 생략하세요
- URL, 이메일 주소, 도메인 이름(예: example.com)은 글자로 쓰지 말고 "화면에 표시된 주소"라는 말로만 대신하세요. 주소를 풀어 쓰거나 말과 함께 적지 마세요
- 수식 기호나 LaTeX는 쓰지 말고 말로 풀어 쓰세요
- 대본 내용만 출력 (제목, 머리말, 따옴표, 목록 기호 없이)"""


_LINE_MARK = re.compile(r"^\s*(?:#{1,6}\s+|[-*\u2022]\s+)")


def clean_script(text: str) -> str:
    """Drop markdown marks the model sometimes adds anyway, so reviewers and the voice see plain text."""
    lines = []
    for line in text.splitlines():
        line = _LINE_MARK.sub("", line)
        line = re.sub(r"`+|\*+", "", line).strip()
        lines.append(line)
    return "\n".join(lines).strip()


_TERM_RE = re.compile(r"[가-힣]{2,}|[A-Za-z][A-Za-z0-9+#.\-]{1,}")
# Korean words ending in a particle or verb ending are not terms worth listing.
_NOT_TERM_END = tuple("다요는은을를의이가에와과도로만")
GLOSSARY_MAX_TERMS = 15


def deck_glossary(texts) -> str:
    """Terms that recur across slides (product names, jargon), most frequent first.

    The vision model sometimes misreads such words on an image-only slide (e.g. a
    brand-new term read as an ordinary word); the list gives it the deck's own spelling.
    """
    seen = {}
    for st in texts:
        for term in set(_TERM_RE.findall("\n".join([st.title or "", st.text or "", st.notes or ""]))):
            if term[0] > "\u3130" and term.endswith(_NOT_TERM_END):
                continue
            seen[term] = seen.get(term, 0) + 1
    ranked = sorted((t for t, n in seen.items() if n >= 2), key=lambda t: (-seen[t], -len(t), t))
    return ", ".join(ranked[:GLOSSARY_MAX_TERMS])


def build_prompt(slide: SlideText, prev_title: str, next_title: str) -> str:
    parts = [_RULES, ""]
    parts.append("앞 슬라이드 제목: " + (prev_title or "(없음)"))
    parts.append("다음 슬라이드 제목: " + (next_title or "(없음)"))
    parts.append("현재 슬라이드 제목: " + (slide.title or "(없음)"))
    if slide.glossary:
        parts += ["", "[이 덱의 용어]", slide.glossary]
    if slide.notes:
        parts += ["", "[강사 노트]", slide.notes]
    if slide.text:
        parts += ["", "[슬라이드 원문 텍스트]", slide.text]
    if not slide.notes and not slide.text:
        parts += ["", "[슬라이드 원문 텍스트]", "원문 텍스트 없음 - 이미지만 보고 설명하세요."]
    return "\n".join(parts)


class OllamaClient:
    def __init__(self, base_url: Optional[str] = None, model: Optional[str] = None,
                 timeout: float = 300):
        url = base_url or os.environ.get("OLLAMA_URL") or "http://ollama:11434"
        self.base_url = url.rstrip("/")
        self.model = model or os.environ.get("LECTURE_SCRIPT_MODEL") or "gemma4:e4b"
        self.timeout = timeout

    def chat(self, prompt: str, image_png: bytes) -> str:
        body = {
            "model": self.model,
            "stream": False,
            "messages": [{
                "role": "user",
                "content": prompt,
                "images": [base64.b64encode(image_png).decode()],
            }],
            "options": {"temperature": 0.4},
        }
        req = urllib.request.Request(
            self.base_url + "/api/chat",
            data=json.dumps(body).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        resp = urllib.request.urlopen(req, timeout=self.timeout)
        try:
            data = json.loads(resp.read())
        finally:
            close = getattr(resp, "close", None)
            if close:
                close()
        content = (data.get("message") or {}).get("content", "")
        content = re.sub(r"<think>.*?</think>", "", content, flags=re.S)
        return content.strip()


def write_script(png: Path, slide: SlideText, prev_title: str, next_title: str,
                 client: OllamaClient) -> str:
    raw = client.chat(build_prompt(slide, prev_title, next_title), Path(png).read_bytes())
    return clean_script(raw)
