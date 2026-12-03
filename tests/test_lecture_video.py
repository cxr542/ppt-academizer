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
    concat_cmd,
    ffprobe_duration,
    nice_prefix,
    segment_cmd,
    segment_total_seconds,
)


def test_segment_cmd_with_audio():
    cmd = " ".join(segment_cmd(Segment(Path("01.png"), Path("01.wav")), Path("01.mp4")))
    assert "adelay=500:all=1" in cmd and "pad_dur" not in cmd
    # explicit total length: a bare apad does not pad on ffmpeg 5.1 (the server's version)
    assert "apad=whole_dur=" in cmd
    assert "afade=t=in:st=0:d=0.03" in cmd and "areverse" not in cmd
    assert "scale=1920:1080" in cmd and "yuv420p" in cmd and "-r 30" in cmd
    # video and audio are cut to the same exact length, never by "-shortest" (video ran ~0.6 s long)
    # ("-frames:v" is avoided too: ffmpeg 5.1 closes the audio when the video hits that frame count)
    assert "-shortest" not in cmd and "-t" in cmd.split() and "-frames:v" not in cmd.split()
    assert "aresample=48000" in cmd and "-ar 48000" in cmd


def test_segment_cmd_encoder_is_cheap_and_polite():
    cmd = segment_cmd(Segment(Path("01.png"), Path("01.wav")), Path("01.mp4"))
    assert cmd[cmd.index("-preset") + 1] == "veryfast"
    assert cmd[cmd.index("-threads") + 1] == "4"
    assert "-nostdin" in cmd and cmd.index("-nostdin") < cmd.index("-i")


def test_concat_cmd_faststart_and_nostdin():
    cmd = concat_cmd(Path("list.txt"), Path("out.mp4"))
    assert "-nostdin" in cmd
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


def test_segment_cmd_fade_out_from_audio_seconds():
    cmd = " ".join(segment_cmd(Segment(Path("01.png"), Path("01.wav")), Path("01.mp4"), audio_seconds=4.0))
    # 4.0 s of speech + 1.0 s lead/tail -> 5.0 s -> rounded up to 10 x 16/30 s = 5.3333 s
    assert "afade=t=out:st=5.303:d=0.03" in cmd


def test_segment_cmd_silent_is_three_seconds():
    cmd = segment_cmd(Segment(Path("02.png"), None), Path("02.mp4"))
    assert "anullsrc=r=48000:cl=mono" in " ".join(cmd)
    # 3 s of silence rounded up to the same 16-frame grid: 3.2 s = 96 frames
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


def test_concat_cmd():
    cmd = concat_cmd(Path("list.txt"), Path("out.mp4"))
    assert cmd[:5] == ["ffmpeg", "-y", "-f", "concat", "-safe"]
    assert "copy" in cmd and cmd[-1] == "out.mp4"


def test_assemble_runs_each_segment_then_concat(tmp_path, monkeypatch):
    monkeypatch.setattr("core.lecture.video.shutil.which", lambda n: None)
    ran = []
    segs = [Segment(tmp_path / "1.png", tmp_path / "1.wav"), Segment(tmp_path / "2.png", None)]
    out = assemble_video(segs, tmp_path / "out.mp4", tmp_path, run=lambda c, **k: ran.append(c), probe=lambda p: 2.0)
    assert len(ran) == 3 and ran[-1][:5] == ["ffmpeg", "-y", "-f", "concat", "-safe"]
    assert out == tmp_path / "out.mp4"
    assert "afade=t=out:st=3.17:d=0.03" in " ".join(ran[0])  # 2.0 s + 1.0 s -> 3.2 s grid -> fade at 3.17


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


@pytest.mark.skipif(shutil.which("ffmpeg") is None or shutil.which("ffprobe") is None, reason="ffmpeg missing")
def test_segments_keep_audio_and_video_the_same_length_so_slides_stay_in_sync(tmp_path):
    """Regression (CMP deck, 2026-12-03): `-shortest` left each video ~0.6 s longer than its audio.
    After concat that is a 0.6 s hole in the audio per slide, so the voice drifted ahead of the
    pictures (3 s by slide 5) and sounded cut off."""
    from PIL import Image

    png = tmp_path / "s.png"
    Image.new("RGB", (320, 180), (20, 60, 120)).save(png)
    wavs = []
    for i, secs in enumerate((10.0, 12.5, 8.3, 4.1, 17.77), 1):
        w = tmp_path / ("a%d.wav" % i)
        _write_tone(w, secs)
        wavs.append(w)
    segs = [Segment(png, w) for w in wavs] + [Segment(png, None)]
    work = tmp_path / "work"
    out = assemble_video(segs, tmp_path / "out.mp4", work)

    for part in sorted(work.glob("seg_*.mp4")):
        d = _stream_durations(part)
        assert abs(d["video"] - d["audio"]) < 0.03, (part.name, d)

    d = _stream_durations(out)
    assert abs(d["video"] - d["audio"]) < 0.1, d

    import subprocess

    pkts = subprocess.run(
        ["ffprobe", "-v", "error", "-select_streams", "a", "-show_entries", "packet=duration_time", "-of", "csv=p=0", str(out)],
        check=True, capture_output=True, text=True,
    ).stdout.split()
    # a hole in the audio track shows up as one stretched packet at each join (was 0.64 s)
    assert max(float(x) for x in pkts if x) < 0.1
