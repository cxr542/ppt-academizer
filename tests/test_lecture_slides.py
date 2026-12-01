from __future__ import annotations

import shutil
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches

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
        assert kw["timeout"] == 300
        (Path(args[args.index("--outdir") + 1]) / "deck.pdf").write_bytes(b"%PDF")

    def fake_run(cmd, **kw):
        calls.append(("run", cmd))
        assert kw["timeout"] == 120
        for i in (1, 2, 3):
            Path(str(cmd[-1]) + f"-{i}.png").write_bytes(b"png")

    pngs = render_slide_pngs(deck, out, run=fake_run, soffice=fake_soffice)
    assert [p.name for p in pngs] == ["01.png", "02.png", "03.png"]
    assert all(p.exists() for p in pngs)
    assert calls[0][1][:3] == ["--headless", "--convert-to", "pdf"]
    cmd = calls[1][1]
    assert cmd[0] == "pdftoppm" and "-png" in cmd
    # aspect-preserving: long edge only, so 4:3 decks are not stretched (ffmpeg letterboxes)
    assert cmd[cmd.index("-scale-to") + 1] == "1920"
    assert "-scale-to-x" not in cmd and "-scale-to-y" not in cmd


@pytest.mark.skipif(
    shutil.which("soffice") is None or shutil.which("pdftoppm") is None,
    reason="LibreOffice/pdftoppm not installed",
)
def test_render_slide_pngs_real(tmp_path):
    deck = make_deck(tmp_path)
    pngs = render_slide_pngs(deck, tmp_path / "out")
    assert [p.name for p in pngs] == ["01.png", "02.png", "03.png"]
    assert all(p.stat().st_size > 0 for p in pngs)


def _fakes(out, npages, pad=1, write_pdf=True):
    def fake_soffice(args, **kw):
        if write_pdf:
            (Path(args[args.index("--outdir") + 1]) / "deck.pdf").write_bytes(b"%PDF")

    def fake_run(cmd, **kw):
        for i in range(1, npages + 1):
            Path(str(cmd[-1]) + "-" + str(i).zfill(pad) + ".png").write_bytes(b"png" + bytes([i]))

    return fake_soffice, fake_run


def test_hidden_slide_skipped(tmp_path):
    deck = make_deck(tmp_path)
    prs = Presentation(str(deck))
    prs.slides[1]._element.set("show", "0")
    prs.save(str(deck))
    assert count_slides(deck) == 2
    slides = extract_slide_texts(deck)
    assert [s.index for s in slides] == [1, 2]
    assert slides[1].notes == ""


def test_table_and_line_break_text(tmp_path):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s.shapes.add_textbox(0, 0, Inches(3), Inches(1))
    tb.text_frame.text = "첫줄\v둘째줄"
    tbl = s.shapes.add_table(2, 2, 0, Inches(2), Inches(4), Inches(1)).table
    for r, row in enumerate([("A", "B"), ("C", "D")]):
        for c, v in enumerate(row):
            tbl.cell(r, c).text = v
    path = tmp_path / "t.pptx"
    prs.save(str(path))
    text = extract_slide_texts(path)[0].text
    assert "첫줄\n둘째줄" in text
    assert "A | B" in text and "C | D" in text


def test_render_fewer_pages_than_slides_raises(tmp_path):
    deck = make_deck(tmp_path)
    so, run = _fakes(tmp_path / "out", 2)
    with pytest.raises(RuntimeError):
        render_slide_pngs(deck, tmp_path / "out", run=run, soffice=so)


def test_render_missing_pdf_raises(tmp_path):
    deck = make_deck(tmp_path)
    so, run = _fakes(tmp_path / "out", 3, write_pdf=False)
    with pytest.raises(RuntimeError, match="PDF"):
        render_slide_pngs(deck, tmp_path / "out", run=run, soffice=so)


def test_render_ignores_stale_files_and_orders_numerically(tmp_path):
    prs = Presentation()
    for _ in range(12):
        prs.slides.add_slide(prs.slide_layouts[6])
    deck = tmp_path / "deck.pptx"
    prs.save(str(deck))
    out = tmp_path / "out"
    out.mkdir()
    (out / "page-99.png").write_bytes(b"stale")
    (out / "01.png").write_bytes(b"old")
    so, run = _fakes(out, 12, pad=2)
    pngs = render_slide_pngs(deck, out, run=run, soffice=so)
    assert [p.name for p in pngs] == ["%02d.png" % i for i in range(1, 13)]
    assert [p.read_bytes()[-1] for p in pngs] == list(range(1, 13))
    assert not (out / ".render-tmp").exists()


def test_render_uses_prepared_copy_and_embedded_fonts(tmp_path):
    import zipfile as _zf
    deck = make_deck(tmp_path)
    with _zf.ZipFile(deck, "a") as z:
        z.writestr("ppt/fonts/font1.fntdata", b"EOT")
    seen = {}

    def fake_soffice(args, **kw):
        seen["src"] = args[-1]
        seen["env"] = kw.get("env") or {}
        (Path(args[args.index("--outdir") + 1]) / "deck.pdf").write_bytes(b"%PDF")

    def fake_run(cmd, **kw):
        for i in (1, 2, 3):
            Path(str(cmd[-1]) + f"-{i}.png").write_bytes(b"png")

    def fake_convert(src, dst):
        dst.write_bytes(b"TTF")
        return True

    render_slide_pngs(deck, tmp_path / "out", run=fake_run, soffice=fake_soffice, convert=fake_convert)
    assert seen["src"] != str(deck) and seen["src"].endswith("deck.pptx")  # render copy, same name
    assert seen["env"].get("FONTCONFIG_FILE", "").endswith("fonts.conf")


def test_render_without_embedded_fonts_sets_no_fontconfig(tmp_path):
    deck = make_deck(tmp_path)
    seen = {}

    def fake_soffice(args, **kw):
        seen["env"] = kw.get("env") or {}
        (Path(args[args.index("--outdir") + 1]) / "deck.pdf").write_bytes(b"%PDF")

    def fake_run(cmd, **kw):
        for i in (1, 2, 3):
            Path(str(cmd[-1]) + f"-{i}.png").write_bytes(b"png")

    render_slide_pngs(deck, tmp_path / "out", run=fake_run, soffice=fake_soffice, convert=lambda s, d: True)
    assert "FONTCONFIG_FILE" not in seen["env"]
