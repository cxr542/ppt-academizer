"""deploy/self-host/docker-compose.yml 구조 검사 (PyYAML 없이 텍스트로)."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Dict

COMPOSE = Path(__file__).resolve().parents[1] / "deploy" / "self-host" / "docker-compose.yml"


def _blocks() -> Dict[str, str]:
    text = COMPOSE.read_text(encoding="utf-8")
    m = re.search(r"^services:\s*$", text, re.M)
    assert m, "services: missing"
    body = re.split(r"^volumes:\s*$", text[m.end():], maxsplit=1, flags=re.M)[0]
    parts = re.split(r"^  ([A-Za-z0-9_-]+):\s*$", body, flags=re.M)
    out = {}
    for i in range(1, len(parts) - 1, 2):
        lines = [ln for ln in parts[i + 1].splitlines() if not ln.lstrip().startswith("#")]
        out[parts[i]] = "\n".join(lines)
    return out


def test_services_exist() -> None:
    assert {"api", "ollama", "tts"} <= set(_blocks())


def test_gpu_services_use_nvidia_runtime_and_no_ports() -> None:
    b = _blocks()
    for name in ("ollama", "tts"):
        assert "runtime: nvidia" in b[name]
        assert "NVIDIA_VISIBLE_DEVICES" in b[name]
        assert "ports:" not in b[name]


def test_api_wiring_and_no_depends_on() -> None:
    api = _blocks()["api"]
    for key in ("OLLAMA_URL", "LECTURE_TTS_URL", "LECTURE_JOBS_DIR"):
        assert key in api
    assert "depends_on" not in api
    assert "127.0.0.1:8765:8765" in api and "mem_limit: 16g" in api


def test_ollama_uses_named_volume_and_short_keep_alive() -> None:
    text = COMPOSE.read_text(encoding="utf-8")
    ollama = _blocks()["ollama"]
    assert "ollama-models:/root/.ollama" in ollama
    assert "./ollama" not in ollama
    assert re.search(r"^volumes:\s*\n  ollama-models:", text, re.M)
    assert 'OLLAMA_KEEP_ALIVE: "1m"' in ollama


def test_dockerignore_keeps_build_context_small() -> None:
    root = Path(__file__).resolve().parents[1]
    lines = {ln.strip() for ln in (root / ".dockerignore").read_text(encoding="utf-8").splitlines()}
    for entry in ("deploy", ".git", ".venv", ".superpowers", "tests"):
        assert entry in lines
    # everything the Dockerfile COPYs must stay in the context
    copied = re.findall(r"^COPY (\S+)", (root / "Dockerfile").read_text(encoding="utf-8"), re.M)
    for src in copied:
        top = src.split("/")[0]
        assert top not in lines and top + "/" not in lines
