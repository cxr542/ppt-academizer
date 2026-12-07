"""Prepare a render-only copy of a deck so LibreOffice draws it like PowerPoint.

Two LibreOffice gaps seen on real decks (CMP 핵심기술, 2026-12-01):

1. Embedded fonts. PowerPoint stores them as EOT (``ppt/fonts/*.fntdata``), which
   LibreOffice does not read, so text falls back to another font, wraps differently
   and spills out of its boxes. We convert them to TTF with ``eot2ttf`` and point
   LibreOffice at them through a job-local fontconfig file.
2. Invisible text outlines. A run outline (``a:ln``) with a fully transparent or no
   fill is invisible in PowerPoint, but LibreOffice turns it into hollow outline text,
   so the text disappears. We drop such outlines; visible outlines stay.
3. Orphan placeholders. A slide placeholder whose type does not exist on the slide
   master (e.g. a cover title on a master without a title placeholder) is dropped by
   LibreOffice entirely. We turn such placeholders into plain shapes that carry the
   layout's position, body and text style.

4. Text box slack. The Korean/Latin fallback fonts on the server are a little wider than
   PowerPoint's, so a line that just fits in PowerPoint wraps in LibreOffice and spills over
   the box below it (an e-mail address cut at its hyphen on a closing slide, 2026-12-07).
   Plain text boxes (no fill, no outline) get 8% more width, keeping their alignment anchor.

Only the render copy is changed; text extraction keeps reading the original deck.
"""

from __future__ import annotations

import copy
import posixpath
import shutil
import subprocess
import zipfile
from pathlib import Path
from typing import Callable, Optional, Tuple

from lxml import etree

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)


def _ph_key(ph) -> str:
    t = ph.get("type", "body")
    return "title" if t == "ctrTitle" else t


def _q(tag: str) -> str:
    prefix, local = tag.split(":")
    return "{%s}%s" % (NS[prefix], local)


def detach_orphan_placeholders(slide_xml: str, layout_xml: str, master_xml: str) -> str:
    """Return slide XML where placeholders missing from the master are plain shapes."""
    slide = etree.fromstring(slide_xml.encode("utf-8"), _PARSER)
    layout = etree.fromstring(layout_xml.encode("utf-8"), _PARSER)
    master = etree.fromstring(master_xml.encode("utf-8"), _PARSER)
    master_types = {_ph_key(ph) for ph in master.iterfind(".//p:ph", NS)}
    layout_by_type = {}
    for sp in layout.iterfind(".//p:sp", NS):
        ph = sp.find("./p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is not None:
            layout_by_type.setdefault(_ph_key(ph), sp)

    changed = False
    for sp in slide.iterfind(".//p:sp", NS):
        ph = sp.find("./p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is None:
            continue
        key = _ph_key(ph)
        if key in master_types:
            continue
        lay = layout_by_type.get(key)
        ph.getparent().remove(ph)
        changed = True
        if lay is None:
            continue
        sp_pr = sp.find("./p:spPr", NS)
        lay_pr = lay.find("./p:spPr", NS)
        if sp_pr is not None and lay_pr is not None:
            if sp_pr.find("./a:xfrm", NS) is None and lay_pr.find("./a:xfrm", NS) is not None:
                sp_pr.insert(0, copy.deepcopy(lay_pr.find("./a:xfrm", NS)))
            if sp_pr.find("./a:prstGeom", NS) is None and lay_pr.find("./a:prstGeom", NS) is not None:
                xfrm = sp_pr.find("./a:xfrm", NS)
                pos = list(sp_pr).index(xfrm) + 1 if xfrm is not None else 0
                sp_pr.insert(pos, copy.deepcopy(lay_pr.find("./a:prstGeom", NS)))
        tx = sp.find("./p:txBody", NS)
        lay_tx = lay.find("./p:txBody", NS)
        if tx is None or lay_tx is None:
            continue
        body = tx.find("./a:bodyPr", NS)
        lay_body = lay_tx.find("./a:bodyPr", NS)
        if body is not None and lay_body is not None and not body.attrib and len(body) == 0:
            tx.replace(body, copy.deepcopy(lay_body))
        lst = tx.find("./a:lstStyle", NS)
        lay_lst = lay_tx.find("./a:lstStyle", NS)
        if lay_lst is not None and len(lay_lst):
            if lst is None:
                tx.insert(1, copy.deepcopy(lay_lst))
            elif len(lst) == 0:
                tx.replace(lst, copy.deepcopy(lay_lst))

    if not changed:
        return slide_xml
    return etree.tostring(slide, xml_declaration=True, encoding="UTF-8", standalone=True).decode("utf-8")


_RUN_PROPS = ("rPr", "defRPr", "endParaRPr")


def _outline_is_invisible(ln) -> bool:
    if ln.find("./a:noFill", NS) is not None:
        return True
    fill = ln.find("./a:solidFill", NS)
    if fill is None or len(fill) == 0:
        return False
    alpha = fill[0].find("./a:alpha", NS)
    return alpha is not None and alpha.get("val") == "0"


def strip_invisible_text_outlines(xml: str) -> str:
    """Drop run outlines that PowerPoint draws as nothing (transparent or no fill)."""
    if "<a:ln" not in xml:
        return xml
    root = etree.fromstring(xml.encode("utf-8"), _PARSER)
    removed = False
    for tag in _RUN_PROPS:
        for props in root.iter("{%s}%s" % (NS["a"], tag)):
            for ln in props.findall("./a:ln", NS):
                if _outline_is_invisible(ln):
                    props.remove(ln)
                    removed = True
    if not removed:
        return xml
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True).decode("utf-8")


def eot_to_ttf(src: Path, dst: Path) -> bool:
    """Convert one EOT font with ``eot2ttf``; False when the tool is missing or fails."""
    if shutil.which("eot2ttf") is None:
        return False
    try:
        subprocess.run(["eot2ttf", str(src), str(dst)], check=True, capture_output=True, timeout=60)
    except (subprocess.SubprocessError, OSError):
        return False
    return dst.exists() and dst.stat().st_size > 0


def extract_embedded_fonts(
    pptx: Path, dest: Path, convert: Callable[[Path, Path], bool] = eot_to_ttf
) -> int:
    """Write the deck's embedded fonts to ``dest`` as TTF; return how many converted."""
    dest = Path(dest)
    dest.mkdir(parents=True, exist_ok=True)
    raw = dest / "raw"
    raw.mkdir(exist_ok=True)
    count = 0
    with zipfile.ZipFile(pptx) as z:
        for name in z.namelist():
            if not name.startswith("ppt/fonts/") or name.endswith("/"):
                continue
            base = posixpath.basename(name)
            src = raw / base
            src.write_bytes(z.read(name))
            ttf = dest / (Path(base).stem + ".ttf")
            if convert(src, ttf):
                count += 1
            elif ttf.exists():
                ttf.unlink()
    shutil.rmtree(raw, ignore_errors=True)
    return count


def _rels_target(z: zipfile.ZipFile, part: str, rel_type_suffix: str) -> Optional[str]:
    rels = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    if rels not in z.namelist():
        return None
    root = etree.fromstring(z.read(rels), _PARSER)
    for rel in root.iter("{%s}Relationship" % _REL_NS):
        if rel.get("Type", "").endswith(rel_type_suffix):
            return posixpath.normpath(posixpath.join(posixpath.dirname(part), rel.get("Target")))
    return None


TEXTBOX_SLACK = 1.08
_BOX_FILLS = ("solidFill", "gradFill", "blipFill", "pattFill", "grpFill")


def _is_plain_textbox(sp) -> bool:
    if sp.find("./p:nvSpPr/p:cNvSpPr", NS) is None or sp.find("./p:nvSpPr/p:cNvSpPr", NS).get("txBox") != "1":
        return False
    sppr = sp.find("./p:spPr", NS)
    body = sp.find("./p:txBody/a:bodyPr", NS)
    if sppr is None or body is None or body.get("wrap", "square") != "square" or body.get("vert", "horz") != "horz":
        return False
    xfrm = sppr.find("./a:xfrm", NS)
    if xfrm is None or xfrm.get("rot") or xfrm.find("./a:off", NS) is None or xfrm.find("./a:ext", NS) is None:
        return False
    if any(sppr.find("./a:%s" % f, NS) is not None for f in _BOX_FILLS):
        return False
    ln = sppr.find("./a:ln", NS)
    if ln is not None and any(ln.find("./a:%s" % f, NS) is not None for f in _BOX_FILLS):
        return False
    return any((t.text or "").strip() for t in sp.iterfind(".//a:t", NS))


def add_textbox_slack(xml: str, ratio: float = TEXTBOX_SLACK) -> str:
    """Widen plain text boxes by ``ratio`` so wider fallback fonts do not wrap lines PowerPoint keeps."""
    if 'txBox="1"' not in xml:
        return xml
    root = etree.fromstring(xml.encode("utf-8"), _PARSER)
    changed = False
    for sp in root.iterfind(".//p:sp", NS):
        if not _is_plain_textbox(sp):
            continue
        xfrm = sp.find("./p:spPr/a:xfrm", NS)
        off, ext = xfrm.find("./a:off", NS), xfrm.find("./a:ext", NS)
        x, cx = int(off.get("x")), int(ext.get("cx"))
        grow = int(round(cx * ratio)) - cx
        algn = sp.find("./p:txBody/a:p/a:pPr", NS)
        algn = algn.get("algn", "l") if algn is not None else "l"
        ext.set("cx", str(cx + grow))
        if algn == "ctr":
            off.set("x", str(x - grow // 2))
        elif algn == "r":
            off.set("x", str(x - grow))
        changed = True
    if not changed:
        return xml
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True).decode("utf-8")


def _write_fixed_copy(src: Path, dst: Path) -> None:
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        names = set(zin.namelist())
        for info in zin.infolist():
            data = zin.read(info.filename)
            name = info.filename
            if name.startswith("ppt/slides/slide") and name.endswith(".xml"):
                layout = _rels_target(zin, name, "/slideLayout")
                master = _rels_target(zin, layout, "/slideMaster") if layout else None
                if layout in names and master in names:
                    try:
                        fixed = detach_orphan_placeholders(
                            data.decode("utf-8"), zin.read(layout).decode("utf-8"),
                            zin.read(master).decode("utf-8"))
                        data = fixed.encode("utf-8")
                    except etree.XMLSyntaxError:
                        pass  # leave an unparsable slide as it was
            # writestr() rewrites the ZipInfo it is given (offsets, sizes); pass a copy so
            # later reads from the source archive still see the source's own metadata.
            if name.startswith(("ppt/slides/slide", "ppt/slideLayouts/slideLayout",
                                 "ppt/slideMasters/slideMaster")) and name.endswith(".xml"):
                try:
                    data = strip_invisible_text_outlines(data.decode("utf-8")).encode("utf-8")
                except etree.XMLSyntaxError:
                    pass
            if name.startswith("ppt/slides/slide") and name.endswith(".xml"):
                try:
                    data = add_textbox_slack(data.decode("utf-8")).encode("utf-8")
                except etree.XMLSyntaxError:
                    pass
            zout.writestr(copy.copy(info), data)


def _fontconfig(fonts_dir: Path, work: Path) -> Path:
    conf = work / "fonts.conf"
    conf.write_text(
        '<?xml version="1.0"?>\n<!DOCTYPE fontconfig SYSTEM "fonts.dtd">\n<fontconfig>\n'
        "  <include ignore_missing=\"yes\">/etc/fonts/fonts.conf</include>\n"
        "  <dir>%s</dir>\n  <cachedir>%s</cachedir>\n</fontconfig>\n"
        % (fonts_dir, work / "fontcache"),
        encoding="utf-8",
    )
    return conf


def prepare_render_copy(
    pptx: Path, work: Path, convert: Callable[[Path, Path], bool] = eot_to_ttf
) -> Tuple[Path, Optional[Path]]:
    """Make ``work/src/<same name>`` for LibreOffice and an optional fontconfig file."""
    pptx = Path(pptx)
    work = Path(work)
    src_dir = work / "src"
    src_dir.mkdir(parents=True, exist_ok=True)
    copy_path = src_dir / pptx.name
    try:
        _write_fixed_copy(pptx, copy_path)
    except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError):
        shutil.copyfile(pptx, copy_path)
    fonts_dir = work / "fonts"
    if extract_embedded_fonts(pptx, fonts_dir, convert=convert) == 0:
        return copy_path, None
    return copy_path, _fontconfig(fonts_dir, work)
