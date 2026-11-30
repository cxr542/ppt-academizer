"""/lecture API: upload a deck, review scripts, render and download the lecture video."""

from __future__ import annotations

import asyncio
import logging
import os
import tempfile
import time
from pathlib import Path
from typing import List, Optional

from fastapi import APIRouter, BackgroundTasks, Depends, File, Header, HTTPException, UploadFile
from fastapi.responses import FileResponse
from pydantic import BaseModel

from api.errors import UNREADABLE_PPTX_ERRORS, internal_server_error, unreadable_pptx_error
from core.lecture.jobs import JobStore
from core.lecture.pipeline import LectureDeps, RenderRejected, prepare_job, render_job, start_render
from core.lecture.slides import count_slides
from core.lecture.token import verify_studio_token
from core.upload_limits import file_too_large_message, max_upload_bytes

log = logging.getLogger("ppt-academizer.lecture")
router = APIRouter(prefix="/lecture")

_store: Optional[JobStore] = None
_deps: Optional[LectureDeps] = None
_semaphore: Optional[asyncio.Semaphore] = None
_semaphore_loop: Optional[asyncio.AbstractEventLoop] = None


def get_store() -> JobStore:
    global _store
    if _store is None:
        _store = JobStore()
    return _store


def get_deps() -> LectureDeps:
    global _deps
    if _deps is None:
        _deps = LectureDeps.default()
    return _deps


def lecture_slot() -> asyncio.Semaphore:
    """One lecture job at a time (separate from the academize slot)."""
    global _semaphore, _semaphore_loop
    loop = asyncio.get_running_loop()
    if _semaphore is None or _semaphore_loop is not loop:
        _semaphore, _semaphore_loop = asyncio.Semaphore(1), loop
    return _semaphore


def require_studio_token(authorization: Optional[str] = Header(None)) -> None:
    secret = os.environ.get("STUDIO_TOKEN_SECRET", "").strip()
    if not secret:
        raise HTTPException(status_code=503, detail="강의영상 기능이 설정되지 않았습니다.")
    token = ""
    if authorization and authorization.lower().startswith("bearer "):
        token = authorization[7:].strip()
    if not token or not verify_studio_token(token, secret, int(time.time() * 1000)):
        raise HTTPException(status_code=401, detail="인증이 필요합니다.")


def max_slides() -> int:
    raw = os.environ.get("LECTURE_MAX_SLIDES", "").strip()
    return int(raw) if raw.isdigit() and int(raw) > 0 else 60


def _count_slides_bytes(data: bytes) -> int:
    fd, name = tempfile.mkstemp(suffix=".pptx")
    try:
        with os.fdopen(fd, "wb") as fh:
            fh.write(data)
        return count_slides(Path(name))
    finally:
        try:
            os.unlink(name)
        except OSError:
            pass


async def _prepare_in_slot(store: JobStore, job_id: str, deps: LectureDeps) -> None:
    async with lecture_slot():
        await asyncio.to_thread(prepare_job, store, job_id, deps)


async def _render_in_slot(store: JobStore, job_id: str, scripts: List[str], deps: LectureDeps) -> None:
    async with lecture_slot():
        await asyncio.to_thread(render_job, store, job_id, scripts, deps, True)


class RenderRequest(BaseModel):
    scripts: List[str]


def _job_or_404(store: JobStore, job_id: str):
    job = store.get(job_id)
    if job is None:
        raise HTTPException(status_code=404, detail="작업을 찾을 수 없습니다.")
    return job


@router.post("/jobs", status_code=202, dependencies=[Depends(require_studio_token)])
async def create_job(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    store: JobStore = Depends(get_store),
    deps: LectureDeps = Depends(get_deps),
):
    try:
        if not (file.filename or "").lower().endswith(".pptx"):
            raise HTTPException(status_code=400, detail="PowerPoint(.pptx) 파일만 올릴 수 있습니다.")
        limit = max_upload_bytes()
        data = await file.read(limit + 1)
        if len(data) > limit:
            raise HTTPException(status_code=413, detail=file_too_large_message())
        try:
            n = await asyncio.to_thread(_count_slides_bytes, data)
        except UNREADABLE_PPTX_ERRORS as e:
            raise unreadable_pptx_error(e) from e
        if n == 0:
            raise HTTPException(status_code=400, detail="슬라이드가 없는 파일입니다.")
        cap = max_slides()
        if n > cap:
            raise HTTPException(
                status_code=400,
                detail="슬라이드는 최대 %d장까지 지원합니다. (현재 %d장)" % (cap, n),
            )
        job = await asyncio.to_thread(store.create, data)
        await asyncio.to_thread(store.purge_expired, time.time())
        background_tasks.add_task(_prepare_in_slot, store, job.id, deps)
        return {"job_id": job.id}
    except HTTPException:
        raise
    except Exception as e:
        raise internal_server_error(e) from e


@router.get("/jobs/{job_id}", dependencies=[Depends(require_studio_token)])
def get_job(job_id: str, store: JobStore = Depends(get_store)):
    return _job_or_404(store, job_id).to_public()


@router.get("/jobs/{job_id}/slides/{n}.png", dependencies=[Depends(require_studio_token)])
def get_slide_png(job_id: str, n: int, store: JobStore = Depends(get_store)):
    job = _job_or_404(store, job_id)
    path = job.dir / "slides" / ("%02d.png" % n)
    if n < 1 or n > len(job.slides) or not path.is_file():
        raise HTTPException(status_code=404, detail="슬라이드 이미지를 찾을 수 없습니다.")
    return FileResponse(path, media_type="image/png")


@router.post("/jobs/{job_id}/render", status_code=202, dependencies=[Depends(require_studio_token)])
async def render(
    job_id: str,
    body: RenderRequest,
    background_tasks: BackgroundTasks,
    store: JobStore = Depends(get_store),
    deps: LectureDeps = Depends(get_deps),
):
    try:
        if await asyncio.to_thread(store.get, job_id) is None:
            raise HTTPException(status_code=404, detail="작업을 찾을 수 없습니다.")
        try:
            await asyncio.to_thread(start_render, store, job_id, body.scripts)
        except RenderRejected as e:
            if e.code == "count_mismatch":
                raise HTTPException(status_code=422, detail="대본 개수가 슬라이드 수와 다릅니다.") from e
            raise HTTPException(status_code=409, detail="대본이 준비되지 않았거나 이미 렌더링 중입니다.") from e
        background_tasks.add_task(_render_in_slot, store, job_id, list(body.scripts), deps)
        return {"job_id": job_id}
    except HTTPException:
        raise
    except Exception as e:
        raise internal_server_error(e) from e


@router.get("/jobs/{job_id}/video", dependencies=[Depends(require_studio_token)])
def get_video(job_id: str, store: JobStore = Depends(get_store)):
    job = _job_or_404(store, job_id)
    path = job.dir / "lecture.mp4"
    if job.status != "done" or not path.is_file():
        raise HTTPException(status_code=404, detail="영상이 아직 준비되지 않았습니다.")
    return FileResponse(path, media_type="video/mp4", filename="lecture.mp4")


@router.on_event("startup")
def _fail_interrupted_jobs() -> None:
    try:
        n = get_store().fail_interrupted()
        log.info("lecture: marked %d interrupted job(s) as failed", n)
    except Exception:
        log.exception("lecture: fail_interrupted failed")
