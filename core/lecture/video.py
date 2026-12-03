from __future__ import annotations

import math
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
FPS = 30
SAMPLE_RATE = 48000
# 16 video frames at 30 fps (0.5333 s) are exactly 25 AAC frames (1024 samples) at 48 kHz. A segment
# whose length is a multiple of this ends on the same instant in both tracks, so joining any
# number of segments leaves no hole in either track and the voice cannot drift against the pictures.
ALIGN_SECONDS = 16 / FPS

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


def segment_total_seconds(audio_seconds: float) -> float:
    """Length of one segment: lead + speech + tail, rounded up to the shared frame grid."""
    needed = audio_seconds + LEAD_SECONDS + TAIL_SECONDS
    return math.ceil(needed / ALIGN_SECONDS - 1e-9) * ALIGN_SECONDS


def segment_cmd(seg: Segment, out: Path, audio_seconds: Optional[float] = None) -> List[str]:
    cmd = ["ffmpeg", "-y", "-nostdin", "-loop", "1", "-framerate", str(FPS), "-i", str(seg.png)]
    if seg.wav is None:
        total = math.ceil(SILENT_SECONDS / ALIGN_SECONDS - 1e-9) * ALIGN_SECONDS
        cmd += ["-f", "lavfi", "-i", "anullsrc=r=%d:cl=mono" % SAMPLE_RATE]
    else:
        total = segment_total_seconds(audio_seconds if audio_seconds is not None else 0.0)
        # whole_dur pads the audio to exactly `total` on every ffmpeg version; a bare "apad" plus "-t"
        # only pads on ffmpeg 7+ (Debian's 5.1 stopped at the end of the speech).
        af = "aresample=%d,adelay=500:all=1,apad=whole_dur=%s,afade=t=in:st=0:d=0.03" % (SAMPLE_RATE, _fmt(total))
        if audio_seconds is not None:
            af += ",afade=t=out:st=%s:d=0.03" % _fmt(total - FADE_SECONDS)
        cmd += ["-i", str(seg.wav), "-af", af]
    # Both tracks are cut to exactly `total` by "-t" alone. Not "-shortest": it stopped the video only after
    # the encoder had read ahead, leaving every segment's video ~0.6 s longer than its audio. Not
    # "-frames:v" either: ffmpeg 5.1 (the server's) closes the whole file, audio included, when the video
    # reaches that frame count, which cut the speech short.
    cmd += [
        "-vf", _VIDEO_FILTER, "-r", str(FPS),
        "-c:v", "libx264", "-preset", "veryfast", "-threads", "4", "-tune", "stillimage",
        "-c:a", "aac", "-b:a", "192k", "-ar", str(SAMPLE_RATE), "-ac", "1",
        "-t", "%.6f" % total, str(out),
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
