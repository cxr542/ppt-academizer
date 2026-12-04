"""Persistent lecture-video job store (job.json per job directory)."""

from __future__ import annotations

import json
import os
import re
import shutil
import time
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional

try:
    from typing import Literal
except ImportError:  # pragma: no cover
    from typing_extensions import Literal

JobStatus = Literal["queued", "preparing", "scripts_ready", "rendering", "done", "failed"]
_ID_RE = re.compile(r"^[0-9a-f]{32}$")
_ACTIVE = ("queued", "preparing", "rendering")


@dataclass
class Job:
    id: str
    status: JobStatus
    progress: float
    slides: List[dict]
    error_code: Optional[str]
    created_at: float
    dir: Path
    error_slide: Optional[int] = None  # 1-based slide the voice or script step stopped on

    def to_public(self) -> dict:
        return {
            "job_id": self.id,
            "status": self.status,
            "progress": self.progress,
            "slides": self.slides,
            "error_code": self.error_code,
            "error_slide": self.error_slide,
        }


class JobStore:
    def __init__(self, root: Optional[Path] = None, ttl_seconds: int = 86400):
        if root is None:
            root = Path(os.environ.get("LECTURE_JOBS_DIR", "/tmp/lecture-jobs"))
        self.root = Path(root)
        self.ttl_seconds = ttl_seconds
        self.root.mkdir(parents=True, exist_ok=True)

    def create(self, pptx_bytes: bytes) -> Job:
        job_id = uuid.uuid4().hex
        d = self.root / job_id
        d.mkdir(parents=True)
        (d / "source.pptx").write_bytes(pptx_bytes)
        job = Job(id=job_id, status="queued", progress=0.0, slides=[], error_code=None,
                  created_at=time.time(), dir=d)
        self.save(job)
        return job

    def get(self, job_id: str) -> Optional[Job]:
        if not isinstance(job_id, str) or not _ID_RE.match(job_id):
            return None
        d = self.root / job_id
        try:
            data = json.loads((d / "job.json").read_text(encoding="utf-8"))
            return Job(id=job_id, status=data["status"], progress=float(data["progress"]),
                       slides=list(data["slides"]), error_code=data.get("error_code"),
                       created_at=float(data["created_at"]), dir=d,
                       error_slide=data.get("error_slide"))
        except (OSError, ValueError, KeyError, TypeError):
            return None

    def save(self, job: Job) -> None:
        data = {"status": job.status, "progress": job.progress, "slides": job.slides,
                "error_code": job.error_code, "created_at": job.created_at,
                "error_slide": job.error_slide}
        tmp = job.dir / ("job.json.%s.tmp" % uuid.uuid4().hex[:8])
        tmp.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        os.replace(str(tmp), str(job.dir / "job.json"))

    def _all(self):
        for d in self.root.iterdir():
            if d.is_dir():
                job = self.get(d.name)
                if job is not None:
                    yield job

    def purge_expired(self, now: float) -> int:
        n = 0
        for d in list(self.root.iterdir()):
            if not d.is_dir() or not _ID_RE.match(d.name):
                continue
            job = self.get(d.name)
            if job is not None:
                created = job.created_at
                for tmp in d.glob("job.json.*.tmp"):
                    try:
                        if now - tmp.stat().st_mtime > 60:  # younger ones may be a save() in flight
                            tmp.unlink()
                    except OSError:
                        pass
            else:
                try:
                    created = d.stat().st_mtime
                except OSError:
                    continue
            if created + self.ttl_seconds < now:
                shutil.rmtree(d, ignore_errors=True)
                n += 1
        return n

    def fail_interrupted(self) -> int:
        n = 0
        for job in list(self._all()):
            if job.status in _ACTIVE:
                job.status = "failed"
                job.error_code = "interrupted"
                self.save(job)
                n += 1
        return n
