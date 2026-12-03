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


def silent_total_seconds() -> float:
    return math.ceil(SILENT_SECONDS / ALIGN_SECONDS - 1e-9) * ALIGN_SECONDS


def segment_video_cmd(seg: Segment, out: Path, total: float) -> List[str]:
    """One slide as a silent H.264 clip of exactly `total` seconds (a whole number of frames).

    Cut with "-t" only: not "-shortest" (it left every clip ~0.6 s longer than its audio) and not
    "-frames:v" (ffmpeg 5.1 closes the whole file when the video reaches that count). ffmpeg compares
    frame times with "-t" in whole microseconds and drops a frame that lands exactly on it, so
    "-t total" yields exactly total x 30 frames (cutting half a frame early would lose one).
    """
    return [
        "ffmpeg", "-y", "-nostdin", "-loop", "1", "-framerate", str(FPS), "-i", str(seg.png),
        "-vf", _VIDEO_FILTER, "-r", str(FPS),
        "-c:v", "libx264", "-preset", "veryfast", "-threads", "4", "-tune", "stillimage",
        "-an", "-t", "%.6f" % total, str(out),
    ]


def segment_audio_cmd(seg: Segment, out: Path, total: float, audio_seconds: Optional[float]) -> List[str]:
    """One slide's sound as lossless 48 kHz mono PCM of exactly `total` seconds.

    Kept lossless on purpose: the AAC encoder runs once over the joined track (see mux_cmd). Encoding
    each slide separately put one AAC priming frame (21 ms) at every join, so the voice crept 0.02 s
    later per slide (1.2 s by slide 60).
    """
    if seg.wav is None:
        src = ["-f", "lavfi", "-i", "anullsrc=r=%d:cl=mono" % SAMPLE_RATE]
        af: List[str] = []
    else:
        # whole_dur pads the audio to exactly `total` on every ffmpeg version; a bare "apad" plus "-t"
        # only pads on ffmpeg 7+ (Debian's 5.1 stopped at the end of the speech).
        chain = "aresample=%d,adelay=500:all=1,apad=whole_dur=%.6f,afade=t=in:st=0:d=0.03" % (SAMPLE_RATE, total)
        if audio_seconds is not None:
            chain += ",afade=t=out:st=%s:d=0.03" % _fmt(total - FADE_SECONDS)
        src = ["-i", str(seg.wav)]
        af = ["-af", chain]
    return (
        ["ffmpeg", "-y", "-nostdin"] + src + af
        + ["-ac", "1", "-ar", str(SAMPLE_RATE), "-c:a", "pcm_s16le", "-t", "%.6f" % total, str(out)]
    )


def mux_cmd(video_list: Path, audio_list: Path, out: Path) -> List[str]:
    """Join the silent clips and the PCM clips, and encode AAC once for the whole track."""
    return [
        "ffmpeg", "-y", "-nostdin",
        "-f", "concat", "-safe", "0", "-i", str(video_list),
        "-f", "concat", "-safe", "0", "-i", str(audio_list),
        "-map", "0:v:0", "-map", "1:a:0",
        "-c:v", "copy", "-c:a", "aac", "-b:a", "192k", "-ar", str(SAMPLE_RATE), "-ac", "1",
        "-movflags", "+faststart", str(out),
    ]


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
    clips: List[Path] = []
    sounds: List[Path] = []
    for i, seg in enumerate(segments, 1):
        clip = work_dir / ("seg_%03d.mp4" % i)
        sound = work_dir / ("seg_%03d.wav" % i)
        if seg.wav is None:
            total, secs = silent_total_seconds(), None
        else:
            secs = probe(seg.wav)
            total = segment_total_seconds(secs)
        run(nice + segment_video_cmd(seg, clip, total), check=True, timeout=TIMEOUT)
        run(nice + segment_audio_cmd(seg, sound, total, secs), check=True, timeout=TIMEOUT)
        clips.append(clip)
        sounds.append(sound)
    video_list = work_dir / "video.txt"
    audio_list = work_dir / "audio.txt"
    video_list.write_text("".join("file '%s'\n" % p.resolve() for p in clips), encoding="utf-8")
    audio_list.write_text("".join("file '%s'\n" % p.resolve() for p in sounds), encoding="utf-8")
    run(nice + mux_cmd(video_list, audio_list, Path(out)), check=True, timeout=TIMEOUT)
    return Path(out)
