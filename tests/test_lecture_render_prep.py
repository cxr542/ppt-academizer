"""Render-only preparation: orphan placeholders and embedded fonts."""

from __future__ import annotations

import zipfile
from pathlib import Path

from core.lecture.render_prep import (
    detach_orphan_placeholders,
    extract_embedded_fonts,
    prepare_render_copy,
)

NS = (
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
)

SLIDE = (
    f'<p:sld {NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/>'
    '<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/>'
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR"/><a:t>CMP 핵심기술</a:t></a:r></a:p></p:txBody>'
    '</p:sp></p:spTree></p:cSld></p:sld>'
)

LAYOUT = (
    f'<p:sldLayout {NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/>'
    '<p:nvPr><p:ph type="title" hasCustomPrompt="1"/></p:nvPr></p:nvSpPr>'
    '<p:spPr><a:xfrm><a:off x="587375" y="450215"/><a:ext cx="625171" cy="306687"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
    '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0"><a:spAutoFit/></a:bodyPr>'
    '<a:lstStyle><a:lvl1pPr><a:defRPr sz="2200"><a:solidFill><a:schemeClr val="bg1"/></a:solidFill>'
    '</a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:r><a:t>Title</a:t></a:r></a:p></p:txBody>'
    '</p:sp></p:spTree></p:cSld></p:sldLayout>'
)

MASTER_NO_TITLE = f'<p:sldMaster {NS}><p:cSld><p:spTree/></p:cSld></p:sldMaster>'
MASTER_WITH_TITLE = (
    f'<p:sldMaster {NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="t"/><p:cNvSpPr/>'
    '<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp></p:spTree></p:cSld></p:sldMaster>'
)


def test_orphan_title_placeholder_becomes_plain_shape_with_layout_style():
    out = detach_orphan_placeholders(SLIDE, LAYOUT, MASTER_NO_TITLE)
    assert "<p:ph" not in out
    assert 'sz="2200"' in out and 'val="bg1"' in out  # layout text style inlined
    assert 'wrap="none"' in out  # layout bodyPr inlined
    assert '<a:off x="587375" y="450215"/>' in out  # layout position used when the slide has none
    assert "CMP 핵심기술" in out


def test_placeholder_backed_by_master_is_left_alone():
    assert detach_orphan_placeholders(SLIDE, LAYOUT, MASTER_WITH_TITLE) == SLIDE


def _deck_with_fonts(tmp_path: Path, names=("font1.fntdata", "font2.fntdata")) -> Path:
    deck = tmp_path / "deck.pptx"
    with zipfile.ZipFile(deck, "w") as z:
        z.writestr("ppt/presentation.xml", "<p/>")
        for n in names:
            z.writestr("ppt/fonts/" + n, b"EOTDATA")
    return deck


def test_extract_embedded_fonts_converts_each_font(tmp_path):
    deck = _deck_with_fonts(tmp_path)
    seen = []

    def fake_convert(src: Path, dst: Path) -> bool:
        seen.append(src.name)
        dst.write_bytes(b"TTF")
        return True

    n = extract_embedded_fonts(deck, tmp_path / "fonts", convert=fake_convert)
    assert n == 2 and sorted(seen) == ["font1.fntdata", "font2.fntdata"]
    assert sorted(p.name for p in (tmp_path / "fonts").glob("*.ttf")) == ["font1.ttf", "font2.ttf"]


def test_extract_embedded_fonts_skips_failures(tmp_path):
    deck = _deck_with_fonts(tmp_path)
    n = extract_embedded_fonts(deck, tmp_path / "fonts", convert=lambda s, d: False)
    assert n == 0


def test_prepare_render_copy_keeps_name_and_writes_fontconfig(tmp_path):
    deck = _deck_with_fonts(tmp_path)

    def fake_convert(src, dst):
        dst.write_bytes(b"TTF")
        return True

    copy, fonts_conf = prepare_render_copy(deck, tmp_path / "work", convert=fake_convert)
    assert copy.name == "deck.pptx" and copy.exists() and copy != deck
    assert fonts_conf is not None and fonts_conf.exists()
    conf = fonts_conf.read_text()
    assert str(tmp_path / "work" / "fonts") in conf and "/etc/fonts/fonts.conf" in conf


def test_prepare_render_copy_without_fonts_has_no_fontconfig(tmp_path):
    deck = _deck_with_fonts(tmp_path, names=())
    copy, fonts_conf = prepare_render_copy(deck, tmp_path / "work", convert=lambda s, d: True)
    assert copy.exists() and fonts_conf is None



def _rels(target_type: str, target: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/%s" '
        'Target="%s"/></Relationships>' % (target_type, target)
    )


def test_prepare_render_copy_detaches_orphan_title_in_package(tmp_path):
    """Regression: the slide entry is written before its rels/layout/master are read."""
    deck = tmp_path / "deck.pptx"
    with zipfile.ZipFile(deck, "w", zipfile.ZIP_DEFLATED) as z:
        # A slide that gets rewritten (so the copy's offsets shift) comes first; then, as in
        # the CMP deck, rels/layouts/masters are stored before the remaining slides.
        z.writestr("ppt/slides/slide3.xml", SLIDE)
        z.writestr("ppt/slides/_rels/slide3.xml.rels", _rels("slideLayout", "../slideLayouts/slideLayout1.xml"))
        for n in (1, 2):
            z.writestr("ppt/slides/_rels/slide%d.xml.rels" % n, _rels("slideLayout", "../slideLayouts/slideLayout1.xml"))
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", _rels("slideMaster", "../slideMasters/slideMaster1.xml"))
        z.writestr("ppt/slideLayouts/slideLayout1.xml", LAYOUT)
        z.writestr("ppt/slideMasters/slideMaster1.xml", MASTER_NO_TITLE)
        for n in (1, 2):
            z.writestr("ppt/slides/slide%d.xml" % n, SLIDE)
    copy_path, _ = prepare_render_copy(deck, tmp_path / "work", convert=lambda s, d: False)
    with zipfile.ZipFile(copy_path) as z:
        assert z.testzip() is None
        for n in (1, 2, 3):
            out = z.read("ppt/slides/slide%d.xml" % n).decode("utf-8")
            assert "<p:ph" not in out and 'sz="2200"' in out


def test_invisible_text_outlines_are_removed():
    from core.lecture.render_prep import strip_invisible_text_outlines

    xml = (
        f'<p:sld {NS}><a:defRPr sz="2200"><a:ln><a:solidFill><a:schemeClr val="accent1"><a:alpha val="0"/>'
        '</a:schemeClr></a:solidFill></a:ln><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></a:defRPr>'
        '<a:rPr><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></a:rPr>'
        '<a:rPr><a:ln><a:noFill/></a:ln></a:rPr></p:sld>'
    )
    out = strip_invisible_text_outlines(xml)
    assert 'val="accent1"' not in out  # fully transparent outline dropped
    assert '<a:noFill/></a:ln>' not in out  # no-fill outline dropped
    assert 'val="FF0000"' in out  # a visible red outline is kept
    assert 'val="bg1"' in out  # the text fill itself is untouched


def test_text_without_outlines_is_returned_unchanged():
    from core.lecture.render_prep import strip_invisible_text_outlines

    assert strip_invisible_text_outlines(SLIDE) == SLIDE
