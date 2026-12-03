from __future__ import annotations

import shutil
import struct
import wave
from pathlib import Path

import pytest

from core.lecture.video import (
    ALIGN_SECONDS,
    Segment,
    assemble_video,
    ffprobe_duration,
    mux_cmd,
    nice_prefix,
    segment_audio_cmd,
    segment_total_seconds,
    segment_video_cmd,
)

SPEECH = Segment(Path("01.png"), Path("01.wav"))
SILENT = Segment(Path("02.png"), None)


def test_segment_video_cmd_has_no_audio_and_an_exact_length():
    cmd = segment_video_cmd(SPEECH, Path("01.mp4"), 11.2)
    assert "-an" in cmd and "-c:a" not in cmd and "-shortest" not in cmd
    assert "scale=1920:1080" in " ".join(cmd) and "yuv420p" in " ".join(cmd) and cmd[cmd.index("-r") + 1] == "30"
    # 11.2 s = exactly 336 frames; ffmpeg drops the frame that lands on -t, so no half-frame trick is needed
    assert float(cmd[cmd.index("-t") + 1]) == pytest.approx(11.2)
    # "-frames:v" would stop the whole file on ffmpeg 5.1
    assert "-frames:v" not in cmd


def test_segment_video_cmd_encoder_is_cheap_and_polite():
    cmd = segment_video_cmd(SPEECH, Path("01.mp4"), 11.2)
    assert cmd[cmd.index("-preset") + 1] == "veryfast"
    assert cmd[cmd.index("-threads") + 1] == "4"
    assert "-nostdin" in cmd and cmd.index("-nostdin") < cmd.index("-i")


def test_segment_audio_cmd_with_speech_is_lossless_and_exactly_as_long():
    cmd = segment_audio_cmd(SPEECH, Path("01.wav.out"), 11.2, audio_seconds=10.0)
    joined = " ".join(cmd)
    # lossless PCM: the AAC encoder runs once over the whole track, not once per slide
    assert "pcm_s16le" in cmd and "aac" not in cmd
    assert "aresample=48000" in joined and "adelay=500:all=1" in joined and "areverse" not in joined
    assert "apad=whole_dur=11.2" in joined and "pad_dur" not in joined
    assert "afade=t=in:st=0:d=0.03" in joined and "afade=t=out:st=11.17:d=0.03" in joined
    assert cmd[cmd.index("-ar") + 1] == "48000" and cmd[cmd.index("-ac") + 1] == "1"
    assert float(cmd[cmd.index("-t") + 1]) == pytest.approx(11.2)
    assert "-shortest" not in cmd and "-frames:v" not in cmd


def test_segment_audio_cmd_silent_is_three_point_two_seconds():
    cmd = segment_audio_cmd(SILENT, Path("02.wav.out"), 3.2, audio_seconds=None)
    assert "anullsrc=r=48000:cl=mono" in " ".join(cmd) and "pcm_s16le" in cmd
    assert float(cmd[cmd.index("-t") + 1]) == pytest.approx(3.2)


def test_segment_total_seconds_is_on_the_shared_frame_grid():
    # 16 video frames at 30 fps == 25 AAC frames at 48 kHz: both tracks end on the same sample
    assert ALIGN_SECONDS == pytest.approx(16 / 30)
    assert segment_total_seconds(10.0) == pytest.approx(11.2)
    assert segment_total_seconds(12.5) == pytest.approx(13.866667, abs=1e-5)
    assert segment_total_seconds(8.3) == pytest.approx(9.6)
    exact = 20 * ALIGN_SECONDS - 1.0  # already on the grid after the 1 s lead+tail
    assert segment_total_seconds(exact) == pytest.approx(20 * ALIGN_SECONDS)
    for a in (0.2, 3.3, 7.77, 41.0, 90.01):
        t = segment_total_seconds(a)
        assert t >= a + 1.0 - 1e-9 and t - (a + 1.0) < ALIGN_SECONDS + 1e-9
        assert (t / ALIGN_SECONDS) == pytest.approx(round(t / ALIGN_SECONDS))


def test_mux_cmd_joins_video_and_audio_and_encodes_aac_once():
    cmd = mux_cmd(Path("v.txt"), Path("a.txt"), Path("out.mp4"))
    assert cmd[:2] == ["ffmpeg", "-y"] and "-nostdin" in cmd and cmd[-1] == "out.mp4"
    assert cmd.count("concat") == 2 and cmd.count("-safe") == 2
    assert cmd[cmd.index("-c:v") + 1] == "copy" and cmd[cmd.index("-c:a") + 1] == "aac"
    assert "-map" in cmd and "0:v:0" in cmd and "1:a:0" in cmd
    assert cmd[cmd.index("-movflags") + 1] == "+faststart"


def test_nice_prefix_only_when_available(monkeypatch):
    monkeypatch.setattr("core.lecture.video.shutil.which", lambda n: "/usr/bin/nice")
    assert nice_prefix() == ["nice", "-n", "10"]
    monkeypatch.setattr("core.lecture.video.shutil.which", lambda n: None)
    assert nice_prefix() == []


def test_assemble_prefixes_nice(tmp_path, monkeypatch):
    monkeypatch.setattr("core.lecture.video.shutil.which", lambda n: "/usr/bin/nice")
    ran = []
    assemble_video([Segment(tmp_path / "1.png", None)], tmp_path / "o.mp4", tmp_path,
                   run=lambda c, **k: ran.append(c), probe=lambda p: 1.0)
    assert all(c[:4] == ["nice", "-n", "10", "ffmpeg"] for c in ran)


def test_assemble_runs_video_and_audio_per_segment_then_one_mux(tmp_path, monkeypatch):
    monkeypatch.setattr("core.lecture.video.shutil.which", lambda n: None)
    ran = []
    segs = [Segment(tmp_path / "1.png", tmp_path / "1.wav"), Segment(tmp_path / "2.png", None)]
    out = assemble_video(segs, tmp_path / "out.mp4", tmp_path, run=lambda c, **k: ran.append(c), probe=lambda p: 2.0)
    assert len(ran) == 5  # video + audio for each slide, then the mux
    assert ran[-1] == mux_cmd(tmp_path / "video.txt", tmp_path / "audio.txt", out)
    assert out == tmp_path / "out.mp4"
    assert "afade=t=out:st=3.17:d=0.03" in " ".join(ran[1])  # 2.0 s + 1.0 s -> 3.2 s grid -> fade at 3.17
    assert (tmp_path / "video.txt").read_text().count("file ") == 2
    assert (tmp_path / "audio.txt").read_text().count("file ") == 2


@pytest.mark.skipif(shutil.which("ffmpeg") is None or shutil.which("ffprobe") is None, reason="ffmpeg missing")
def test_assemble_with_real_ffmpeg(tmp_path):
    from PIL import Image

    png = tmp_path / "s.png"
    Image.new("RGB", (320, 180), (200, 30, 30)).save(png)
    wav = tmp_path / "n.wav"
    with wave.open(str(wav), "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(22050)
        w.writeframes(b"".join(struct.pack("<h", 3000 if (i // 50) % 2 else -3000) for i in range(22050)))
    out = assemble_video([Segment(png, wav), Segment(png, None)], tmp_path / "out.mp4", tmp_path / "work")
    assert out.exists() and ffprobe_duration(out) > 3.0


def _stream_durations(path):
    import subprocess

    out = subprocess.run(
        ["ffprobe", "-v", "error", "-show_entries", "stream=codec_type,duration", "-of", "csv=p=0", str(path)],
        check=True, capture_output=True, text=True,
    ).stdout.split()
    return {line.split(",")[0]: float(line.split(",")[1]) for line in out}


def _write_tone(path, seconds, rate=22050):
    with wave.open(str(path), "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(rate)
        n = int(rate * seconds)
        w.writeframes(b"".join(struct.pack("<h", 3000 if (i // 50) % 2 else -3000) for i in range(n)))


def _wav_seconds(path):
    with wave.open(str(path)) as w:
        return w.getnframes() / w.getframerate()


def _tone_burst_wav(path, seconds, rate=22050):
    """Speech stand-in: a 10 ms tone burst right at the start, then silence."""
    import math

    n = int(rate * seconds)
    frames = b"".join(struct.pack("<h", int(20000 * math.sin(j * 0.3)) if j < rate // 100 else 0) for j in range(n))
    with wave.open(str(path), "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(rate)
        w.writeframes(frames)


def _burst_onsets(video_path):
    """Seconds at which the 10 ms tone bursts start in the decoded audio of the final file."""
    import subprocess
    from array import array

    raw = subprocess.run(
        ["ffmpeg", "-v", "error", "-i", str(video_path), "-vn", "-ac", "1", "-ar", "16000", "-f", "s16le", "-"],
        check=True, capture_output=True,
    ).stdout
    a = array("h")
    a.frombytes(raw)
    onsets, last = [], -10.0
    thr = 0.2 * 32768
    for i, v in enumerate(a):
        if abs(v) > thr and i / 16000 - last > 0.5:
            onsets.append(i / 16000)
            last = i / 16000
    return onsets


def _slide_starts(video_path):
    import re
    import subprocess

    info = subprocess.run(
        ["ffmpeg", "-i", str(video_path), "-vf", "select='gt(scene,0.3)',showinfo", "-an", "-f", "null", "-"],
        capture_output=True, text=True,
    ).stderr
    return [0.0] + [float(x) for x in re.findall(r"pts_time:([0-9.]+)", info)]


@pytest.mark.skipif(shutil.which("ffmpeg") is None or shutil.which("ffprobe") is None, reason="ffmpeg missing")
def test_voice_stays_in_sync_with_the_pictures_however_many_slides(tmp_path):
    """Regression (CMP deck, 2026-12-03). Two defects made the voice drift ahead of the pictures:
    `-shortest` left every slide's video ~0.64 s longer than its audio (a 0.64 s hole in the audio
    track per slide), and, once that was fixed, AAC-encoding each slide separately put one 21 ms AAC
    priming frame at every join (0.02 s of drift per slide, 1.2 s by slide 60)."""
    from PIL import Image

    pngs = []
    for i, colour in enumerate(((0, 0, 0), (255, 255, 255))):
        p = tmp_path / ("c%d.png" % i)
        Image.new("RGB", (320, 180), colour).save(p)  # alternate so every slide change is a scene cut
        pngs.append(p)
    lengths = [2.3, 5.1, 1.2, 6.8, 3.3, 4.4, 2.9, 5.9, 1.7, 4.8, 3.6, 6.1]
    segs = []
    for k, secs in enumerate(lengths):
        w = tmp_path / ("w%d.wav" % k)
        _tone_burst_wav(w, secs)
        segs.append(Segment(pngs[k % 2], w))
    work = tmp_path / "work"
    out = assemble_video(segs, tmp_path / "out.mp4", work)

    # each slide's video and audio are the same length (to the millisecond), never off by ~0.6 s
    for k in range(1, len(segs) + 1):
        v = _stream_durations(work / ("seg_%03d.mp4" % k))["video"]
        a = _wav_seconds(work / ("seg_%03d.wav" % k))
        assert abs(v - a) < 0.005, (k, v, a)

    starts = _slide_starts(out)
    onsets = _burst_onsets(out)
    assert len(onsets) == len(starts) == len(lengths)
    offsets = [o - s for o, s in zip(onsets, starts)]
    # speech starts 0.5 s into every slide; it must not creep later (was +0.02 s per slide)
    assert max(offsets) - min(offsets) < 0.05, offsets
    assert all(abs(x - 0.5) < 0.1 for x in offsets), offsets

    d = _stream_durations(out)
    assert abs(d["video"] - d["audio"]) < 0.1, d
