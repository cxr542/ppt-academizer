from __future__ import annotations

import shutil
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, List, Optional

SILENT_SECONDS = 3
LEAD_SECONDS = 0.5
TAIL_SECONDS = 0.5
FADE_SECONDS = 0.03
TIMEOUT = 600

_VIDEO_FILTER = (
    "scale=1920:1080:force_original_aspect_ratio=decrease,"
    "pad=1920:1080:(ow-iw)/2:(oh-ih)/2,format=yuv420p"
)


@dataclass
class Segment:
    png: Path
    wav: Optional[Path] = None


def nice_prefix() -> List[str]:
    """Run ffmpeg at low CPU priority so /academize on the same host stays responsive."""
    return ["nice", "-n", "10"] if shutil.which("nice") else []


def _fmt(x: float) -> str:
    return ("%.3f" % x).rstrip("0").rstrip(".")


def segment_cmd(seg: Segment, out: Path, audio_seconds: Optional[float] = None) -> List[str]:
    cmd = ["ffmpeg", "-y", "-nostdin", "-loop", "1", "-framerate", "30", "-i", str(seg.png)]
    if seg.wav is None:
        cmd += ["-f", "lavfi", "-i", "anullsrc=r=44100:cl=mono", "-t", str(SILENT_SECONDS)]
    else:
        af = "adelay=500:all=1,apad=pad_dur=0.5,afade=t=in:st=0:d=0.03"
        if audio_seconds is not None:
            start = audio_seconds + LEAD_SECONDS + TAIL_SECONDS - FADE_SECONDS
            af += ",afade=t=out:st=%s:d=0.03" % _fmt(start)
        cmd += ["-i", str(seg.wav), "-af", af]
    cmd += [
        "-vf", _VIDEO_FILTER, "-r", "30",
        "-c:v", "libx264", "-preset", "veryfast", "-threads", "4", "-tune", "stillimage",
        "-c:a", "aac", "-b:a", "192k", "-ar", "44100", "-ac", "1",
        "-shortest", str(out),
    ]
    return cmd


def concat_cmd(list_file: Path, out: Path) -> List[str]:
    return ["ffmpeg", "-y", "-f", "concat", "-safe", "0", "-nostdin", "-i", str(list_file),
            "-c", "copy", "-movflags", "+faststart", str(out)]


def ffprobe_duration(path: Path) -> float:
    r = subprocess.run(
        ["ffprobe", "-v", "error", "-show_entries", "format=duration", "-of", "default=nw=1:nk=1", str(path)],
        check=True, capture_output=True, text=True, timeout=60,
    )
    return float(r.stdout.strip())


def assemble_video(
    segments: List[Segment],
    out: Path,
    work_dir: Path,
    run: Callable = subprocess.run,
    probe: Callable[[Path], float] = ffprobe_duration,
) -> Path:
    work_dir = Path(work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)
    nice = nice_prefix()
    parts = []
    for i, seg in enumerate(segments, 1):
        part = work_dir / ("seg_%03d.mp4" % i)
        secs = probe(seg.wav) if seg.wav is not None else None
        run(nice + segment_cmd(seg, part, audio_seconds=secs), check=True, timeout=TIMEOUT)
        parts.append(part)
    list_file = work_dir / "concat.txt"
    list_file.write_text("".join("file '%s'\n" % p.resolve() for p in parts), encoding="utf-8")
    run(nice + concat_cmd(list_file, Path(out)), check=True, timeout=TIMEOUT)
    return Path(out)
