"""Slide PNG rendering and slide text/notes extraction for lecture videos."""

from __future__ import annotations

import re
import subprocess
from dataclasses import dataclass
from pathlib import Path

from office.soffice import run_soffice
from pptx import Presentation


@dataclass
class SlideText:
    index: int  # 1-based
    title: str
    text: str
    notes: str


def _shape_lines(shape) -> list:
    lines = []
    if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
        for para in shape.text_frame.paragraphs:
            t = "".join(r.text for r in para.runs).strip() or para.text.strip()
            if t:
                lines.append(t)
    elif getattr(shape, "shape_type", None) == 6:  # group
        for sub in shape.shapes:
            lines.extend(_shape_lines(sub))
    return lines


def extract_slide_texts(pptx: Path) -> list:
    prs = Presentation(str(pptx))
    result = []
    for i, slide in enumerate(prs.slides, start=1):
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
            notes = slide.notes_slide.notes_text_frame.text.strip()
        result.append(SlideText(i, title, "\n".join(lines), notes))
    return result


def count_slides(pptx: Path) -> int:
    return len(Presentation(str(pptx)).slides)


def render_slide_pngs(pptx: Path, out_dir: Path, run=subprocess.run, soffice=run_soffice) -> list:
    pptx = Path(pptx)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    soffice(
        ["--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx)],
        check=True,
        capture_output=True,
    )
    pdf = out_dir / (pptx.stem + ".pdf")
    run(
        ["pdftoppm", "-png", "-scale-to-x", "1920", "-scale-to-y", "1080", str(pdf), str(out_dir / "page")],
        check=True,
        capture_output=True,
    )
    pages = []
    for p in out_dir.glob("page-*.png"):
        m = re.fullmatch(r"page-(\d+)\.png", p.name)
        if m:
            pages.append((int(m.group(1)), p))
    pages.sort()
    pngs = []
    for n, (_, p) in enumerate(pages, start=1):
        dest = out_dir / f"{n:02d}.png"
        p.replace(dest)
        pngs.append(dest)
    return pngs
