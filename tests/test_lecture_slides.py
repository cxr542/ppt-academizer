from __future__ import annotations

import shutil

import pytest
from pptx import Presentation

from core.lecture.slides import count_slides, extract_slide_texts, render_slide_pngs


def make_deck(tmp_path):
    prs = Presentation()
    s1 = prs.slides.add_slide(prs.slide_layouts[1])  # title + content
    s1.shapes.title.text = "개념"
    s1.placeholders[1].text = "FinOps 20%"
    s2 = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    s2.notes_slide.notes_text_frame.text = "노트 우선"
    prs.slides.add_slide(prs.slide_layouts[6])
    path = tmp_path / "deck.pptx"
    prs.save(str(path))
    return path


def test_extract_slide_texts(tmp_path):
    deck = make_deck(tmp_path)
    slides = extract_slide_texts(deck)
    assert [s.index for s in slides] == [1, 2, 3]
    assert slides[0].title == "개념" and "FinOps 20%" in slides[0].text
    assert slides[1].notes == "노트 우선"
    assert slides[2].text == "" and slides[2].notes == ""


def test_count_slides(tmp_path):
    assert count_slides(make_deck(tmp_path)) == 3


def test_render_slide_pngs_calls_soffice_then_pdftoppm(tmp_path):
    deck = make_deck(tmp_path)
    out = tmp_path / "out"
    calls = []

    def fake_soffice(args, **kw):
        calls.append(("soffice", args))
        (out / "deck.pdf").write_bytes(b"%PDF")

    def fake_run(cmd, **kw):
        calls.append(("run", cmd))
        for i in (1, 2, 3):
            (out / f"page-{i}.png").write_bytes(b"png")

    pngs = render_slide_pngs(deck, out, run=fake_run, soffice=fake_soffice)
    assert [p.name for p in pngs] == ["01.png", "02.png", "03.png"]
    assert all(p.exists() for p in pngs)
    assert calls[0][1][:3] == ["--headless", "--convert-to", "pdf"]
    assert calls[1][1][0] == "pdftoppm" and "-png" in calls[1][1] and "-scale-to-x" in calls[1][1]


@pytest.mark.skipif(
    shutil.which("soffice") is None or shutil.which("pdftoppm") is None,
    reason="LibreOffice/pdftoppm not installed",
)
def test_render_slide_pngs_real(tmp_path):
    deck = make_deck(tmp_path)
    pngs = render_slide_pngs(deck, tmp_path / "out")
    assert [p.name for p in pngs] == ["01.png", "02.png", "03.png"]
    assert all(p.stat().st_size > 0 for p in pngs)
