"""Speech text conversion: pronunciation dictionary + Korean number reading."""
from __future__ import annotations

import json
import re
from pathlib import Path
from typing import List, Optional, Tuple

DEFAULT_PRONUNCIATION = Path(__file__).resolve().parents[2] / "config" / "pronunciation.json"

_DIGITS = ["영", "일", "이", "삼", "사", "오", "육", "칠", "팔", "구"]
_SMALL_UNITS = ["", "십", "백", "천"]
_BIG_UNITS = ["", "만", "억", "조"]


def load_pronunciation(path: Optional[Path] = None) -> List[Tuple[str, str]]:
    src = Path(path) if path is not None else DEFAULT_PRONUNCIATION
    data = json.loads(src.read_text(encoding="utf-8"))
    pairs = [(item["from"], item["to"]) for item in data]
    pairs.sort(key=lambda p: len(p[0]), reverse=True)
    return pairs


def apply_pronunciation(text: str, entries: List[Tuple[str, str]]) -> str:
    # Single pass so a replacement is never re-matched by a later entry.
    if not entries:
        return text
    ordered = sorted(entries, key=lambda p: len(p[0]), reverse=True)
    table = dict(ordered)
    pattern = re.compile("|".join(_bounded(k) for k, _ in ordered))
    return pattern.sub(lambda m: table[m.group(0)], text)


def _bounded(key: str) -> str:
    """Match an English key only as a whole word (Korean particles may follow directly)."""
    out = re.escape(key)
    if key[:1].isascii() and key[:1].isalpha():
        out = r"(?<![A-Za-z])" + out
    if key[-1:].isascii() and key[-1:].isalpha():
        out = out + r"(?![A-Za-z])"
    return out


_LETTER_NAMES = {
    "A": "에이", "B": "비", "C": "씨", "D": "디", "E": "이", "F": "에프", "G": "지", "H": "에이치",
    "I": "아이", "J": "제이", "K": "케이", "L": "엘", "M": "엠", "N": "엔", "O": "오", "P": "피",
    "Q": "큐", "R": "알", "S": "에스", "T": "티", "U": "유", "V": "브이", "W": "더블유", "X": "엑스",
    "Y": "와이", "Z": "지",
}
_ACRONYM_RE = re.compile(r"(?<![A-Za-z])[A-Z]{2,6}(?![A-Za-z])")


def spell_acronyms(text: str) -> str:
    """Read all-caps acronyms the dictionary does not know letter by letter (XYZ -> 엑스와이지)."""
    return _ACRONYM_RE.sub(lambda m: "".join(_LETTER_NAMES[c] for c in m.group(0)), text)


def _group_to_korean(g: int) -> str:
    out = []
    for pos in range(3, -1, -1):
        d = (g // 10 ** pos) % 10
        if d == 0:
            continue
        if d == 1 and pos > 0:
            out.append(_SMALL_UNITS[pos])
        else:
            out.append(_DIGITS[d] + _SMALL_UNITS[pos])
    return "".join(out)


def sino_korean(n: int) -> str:
    if n == 0:
        return "영"
    if n >= _MAX_READABLE:
        return str(n)
    parts = []
    big = 0
    while n > 0:
        g = n % 10000
        if g:
            if g == 1 and big > 0:
                parts.append(_BIG_UNITS[big])
            else:
                parts.append(_group_to_korean(g) + _BIG_UNITS[big])
        n //= 10000
        big += 1
    return "".join(reversed(parts))


_NUM = r"\d+(?:,\d{3})*(?:\.\d+)?"
_UNIT = r"(?:%|개월|[일분초년월배장원명회])"
_RANGE_RE = re.compile(r"(%s)\s*~\s*(%s)\s*(%s)" % (_NUM, _NUM, _UNIT))
_NUM_UNIT_RE = re.compile(r"(%s)\s*(%s)" % (_NUM, _UNIT))


_MAX_READABLE = 10 ** 16  # beyond the unit table (up to 조) numbers stay as digits


def _read_number(s: str) -> Optional[str]:
    s = s.replace(",", "")
    if int(s.split(".", 1)[0]) >= _MAX_READABLE:
        return None
    if "." in s:
        whole, frac = s.split(".", 1)
        return "%s 점 %s" % (sino_korean(int(whole)), " ".join(_DIGITS[int(c)] for c in frac))
    return sino_korean(int(s))


def _unit_word(u: str) -> str:
    return "퍼센트" if u == "%" else u


def _range_sub(m) -> str:
    a, b = _read_number(m.group(1)), _read_number(m.group(2))
    if a is None or b is None:
        return m.group(0)
    return "%s에서 %s %s" % (a, b, _unit_word(m.group(3)))


def _num_unit_sub(m) -> str:
    n = _read_number(m.group(1))
    if n is None:
        return m.group(0)
    return "%s %s" % (n, _unit_word(m.group(2)))


_DOT_DATE_RE = re.compile(r"(?<![\d.])(\d{4})\.\s*(\d{1,2})\.\s*(\d{1,2})\.?(?![\d.])")
# "100억", "3,000만", "1.5조": the magnitude word is part of the number, so it is read together with it.
_MAGNITUDE_RE = re.compile(r"(%s)\s*([만억조])" % _NUM)


def _dot_date_sub(m) -> str:
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if not (1 <= mo <= 12 and 1 <= d <= 31):
        return m.group(0)
    return "%d년 %d월 %d일" % (y, mo, d)


def _magnitude_sub(m) -> str:
    n = _read_number(m.group(1))
    if n is None:
        return m.group(0)
    return n + m.group(2)


def read_numbers(text: str) -> str:
    text = _DOT_DATE_RE.sub(_dot_date_sub, text)
    text = _MAGNITUDE_RE.sub(_magnitude_sub, text)
    return _NUM_UNIT_RE.sub(_num_unit_sub, _RANGE_RE.sub(_range_sub, text))


# --- symbols the voice model cannot read -------------------------------------------------------
# MeloTTS stops with an error on markdown/code symbols (backticks, "/", ...). Slide scripts that
# explain code or list image sources contain them, so they are turned into speakable text here.

_URL_RE = re.compile(r"(?:https?://|www\.)[\x21-\x7e]+")
_URL_TAIL = ".,;:!?)]}'\""
_EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+")
_DOMAIN_TLDS = "com|net|org|io|kr|dev|ai|app|me|edu|gov|info|biz|cloud"
_DOMAIN_RE = re.compile(r"(?<![\w@.-])(?:[A-Za-z0-9-]+\.)+(?:%s)(?![A-Za-z0-9-])" % _DOMAIN_TLDS, re.IGNORECASE)
_ADDRESS_TWICE_RE = re.compile(r"화면에 표시된 주소(?:인|은|는|이|가)? 화면에 표시된 주소")
_FORMULA_RE = re.compile(r"\$[^$]{1,200}\$")
_FRACTION_RE = re.compile(r"(?<![\w/])(\d{1,3})/(\d{1,3})(?![\w/])")
_DROPPED = re.compile(r"[`*]")
_SPACED = re.compile(r"[/:=;()\[\]{}<>@#$^&+|\\_]")
_SAFE_ONLY = re.compile(r"[^0-9A-Za-z가-힣\s.,!?%~'\"-]")


def _url_sub(m) -> str:
    url = m.group(0)
    tail = ""
    while url and url[-1] in _URL_TAIL:
        tail = url[-1] + tail
        url = url[:-1]
    return "화면에 표시된 주소" + tail


def replace_unreadable(text: str) -> str:
    """Web addresses (with or without http/www), e-mail addresses and formulas are shown on screen; do not read them out."""
    text = _URL_RE.sub(_url_sub, text)
    text = _EMAIL_RE.sub("화면에 표시된 메일 주소", text)
    text = _DOMAIN_RE.sub("화면에 표시된 주소", text)
    text = _ADDRESS_TWICE_RE.sub("화면에 표시된 주소", text)
    return _FORMULA_RE.sub("화면에 표시된 수식", text)


def _fraction_sub(m) -> str:
    a, b = _read_number(m.group(1)), _read_number(m.group(2))
    return "%s 분의 %s" % (b, a)


def strip_symbols(text: str) -> str:
    """Remove markdown marks and turn code symbols into spaces (after fractions are read)."""
    text = _FRACTION_RE.sub(_fraction_sub, text)
    text = _SPACED.sub(" ", _DROPPED.sub("", text))
    return re.sub(r"[ \t]{2,}", " ", text).strip()


def plain_speech_text(text: str) -> str:
    """Last-resort text for a retry: Korean, ASCII letters, digits and basic punctuation only."""
    return re.sub(r"[ \t]{2,}", " ", _SAFE_ONLY.sub(" ", text)).strip()


def to_speech_text(script: str, entries: List[Tuple[str, str]]) -> str:
    text = apply_pronunciation(replace_unreadable(script), entries)
    return read_numbers(spell_acronyms(strip_symbols(text)))
