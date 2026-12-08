"""Slide PNG rendering and slide text/notes extraction for lecture videos."""

from __future__ import annotations

import re
import shutil
import subprocess
from dataclasses import dataclass
from pathlib import Path

from office.soffice import get_soffice_env
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from core.lecture.render_prep import eot_to_ttf, prepare_render_copy


@dataclass
class SlideText:
    index: int  # 1-based
    title: str
    text: str
    notes: str
    glossary: str = ""  # deck-wide terms, filled in by the pipeline


def _para_text(para) -> str:
    return para.text.replace("\v", "\n").strip()


def _shape_lines(shape) -> list:
    lines = []
    if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
        for para in shape.text_frame.paragraphs:
            t = _para_text(para)
            if t:
                lines.append(t)
    elif getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            cells = [" ".join(_para_text(p) for p in c.text_frame.paragraphs if _para_text(p))
                     for c in row.cells]
            if any(cells):
                lines.append(" | ".join(cells))
    elif getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.GROUP:
        for sub in shape.shapes:
            lines.extend(_shape_lines(sub))
    return lines


def _visible_slides(prs) -> list:
    return [s for s in prs.slides if s._element.get("show") != "0"]


def extract_slide_texts(pptx: Path) -> list:
    prs = Presentation(str(pptx))
    result = []
    for i, slide in enumerate(_visible_slides(prs), start=1):
        title_shape = slide.shapes.title
        title = title_shape.text_frame.text.strip() if title_shape is not None else ""
        lines = []
        for shape in slide.shapes:
            if title_shape is not None and shape.shape_id == title_shape.shape_id:
                continue
            lines.extend(_shape_lines(shape))
        if not title:
            # No title placeholder text: fall back to the first text line.
            title = lines[0] if lines else ""
        notes = ""
        if slide.has_notes_slide:
            tf = slide.notes_slide.notes_text_frame
            notes = tf.text.strip() if tf is not None else ""
        result.append(SlideText(i, title, "\n".join(lines), notes))
    return result


def count_slides(pptx: Path) -> int:
    return len(_visible_slides(Presentation(str(pptx))))


def run_soffice(args: list, env: dict = None, **kwargs) -> subprocess.CompletedProcess:
    """Run LibreOffice with its sandbox-safe environment plus any extra variables."""
    full_env = get_soffice_env()
    if env:
        full_env.update(env)
    return subprocess.run(["soffice"] + list(args), env=full_env, **kwargs)


def render_slide_pngs(pptx: Path, out_dir: Path, run=subprocess.run, soffice=run_soffice,
                      convert=eot_to_ttf) -> list:
    pptx = Path(pptx)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    expected = count_slides(pptx)
    work = out_dir / ".render-tmp"
    shutil.rmtree(work, ignore_errors=True)
    work.mkdir()
    try:
        # LibreOffice draws a prepared copy: embedded fonts installed, orphan placeholders fixed.
        render_src, fonts_conf = prepare_render_copy(pptx, work / "prep", convert=convert)
        extra_env = {"FONTCONFIG_FILE": str(fonts_conf)} if fonts_conf else {}
        soffice(
            ["--headless", "--convert-to", "pdf", "--outdir", str(work), str(render_src)],
            env=extra_env,
            check=True,
            capture_output=True,
            timeout=300,
        )
        pdf = work / (pptx.stem + ".pdf")
        if not pdf.exists():
            raise RuntimeError("LibreOffice did not produce a PDF for %s" % pptx.name)
        run(
            ["pdftoppm", "-png", "-scale-to", "1920", str(pdf), str(work / "page")],
            check=True,
            capture_output=True,
            timeout=120,
        )
        pages = []
        for p in work.glob("page-*.png"):
            m = re.fullmatch(r"page-(\d+)\.png", p.name)
            if m:
                pages.append((int(m.group(1)), p))
        pages.sort()
        if not pages:
            raise RuntimeError("pdftoppm produced no PNG pages")
        if len(pages) != expected:
            raise RuntimeError("rendered %d pages but deck has %d visible slides" % (len(pages), expected))
        pngs = []
        for n, (_, p) in enumerate(pages, start=1):
            dest = out_dir / ("%02d.png" % n)
            if dest.exists():
                dest.unlink()
            shutil.move(str(p), str(dest))
            pngs.append(dest)
        return pngs
    finally:
        shutil.rmtree(work, ignore_errors=True)
