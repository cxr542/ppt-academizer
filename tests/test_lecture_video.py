from __future__ import annotations

import shutil
import struct
import wave
from pathlib import Path

import pytest

from core.lecture.video import Segment, assemble_video, concat_cmd, ffprobe_duration, nice_prefix, segment_cmd


def test_segment_cmd_with_audio():
    cmd = " ".join(segment_cmd(Segment(Path("01.png"), Path("01.wav")), Path("01.mp4")))
    assert "adelay=500:all=1" in cmd and "apad=pad_dur=0.5" in cmd
    assert "afade=t=in:st=0:d=0.03" in cmd and "areverse" not in cmd
    assert "scale=1920:1080" in cmd and "yuv420p" in cmd and "-r 30" in cmd and "-shortest" in cmd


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
    assert "afade=t=out:st=4.97:d=0.03" in cmd


def test_segment_cmd_silent_is_three_seconds():
    cmd = segment_cmd(Segment(Path("02.png"), None), Path("02.mp4"))
    assert "anullsrc=r=44100:cl=mono" in " ".join(cmd) and cmd[cmd.index("-t") + 1] == "3"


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
    assert "afade=t=out:st=2.97:d=0.03" in " ".join(ran[0])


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
