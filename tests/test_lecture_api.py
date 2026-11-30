from __future__ import annotations

import hashlib
import hmac
import io
import time
from pathlib import Path

import pytest
from pptx import Presentation

from api.lecture_routes import get_deps, get_store
from api.main import app
from core.lecture import health as lecture_health
from core.lecture.jobs import JobStore
from core.lecture.pipeline import LectureDeps
from core.lecture.slides import SlideText
from tests.asgi_client import AsgiClient

SECRET = "test-secret"
PNG = (b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00"
       b"\x1f\x15\xc4\x89\x00\x00\x00\rIDATx\x9cc\xf8\xcf\xc0\xf0\x1f\x00\x05\x00\x01\xff\x89"
       b"\x99=\x1d\x00\x00\x00\x00IEND\xaeB`\x82")


def make_token(secret=SECRET, ttl_ms=60_000):
    payload = "v1.%d" % (int(time.time() * 1000) + ttl_ms)
    sig = hmac.new(secret.encode(), payload.encode(), hashlib.sha256).hexdigest()
    return payload + "." + sig


def auth():
    return {"Authorization": "Bearer " + make_token()}


def make_pptx(n):
    prs = Presentation()
    for _ in range(n):
        prs.slides.add_slide(prs.slide_layouts[6])
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def make_deps(n=3):
    def render_pngs(src, out_dir):
        out_dir = Path(out_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        res = []
        for i in range(1, n + 1):
            p = out_dir / ("%02d.png" % i)
            p.write_bytes(PNG)
            res.append(p)
        return res

    def extract_texts(src):
        return [SlideText(i, "제목%d" % i, "본문", "") for i in range(1, n + 1)]

    class Synth:
        def synthesize(self, text):
            return b"RIFFfake"

    def assemble(segments, out, work_dir):
        Path(out).write_bytes(b"mp4data")
        return Path(out)

    return LectureDeps(render_pngs=render_pngs, extract_texts=extract_texts,
                       write_script=lambda png, st, p, nx: "대본%d" % st.index,
                       synthesizer=Synth(), assemble=assemble, pronunciation=[])


@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setenv("STUDIO_TOKEN_SECRET", SECRET)
    store = JobStore(tmp_path / "jobs")
    # startup (fail_interrupted) must never touch the real /tmp/lecture-jobs
    monkeypatch.setattr("api.lecture_routes._store", store)
    app.dependency_overrides[get_store] = lambda: store
    app.dependency_overrides[get_deps] = lambda: make_deps()
    with AsgiClient(app) as c:
        c.store = store
        yield c
    app.dependency_overrides.clear()


def upload(c, n=3, name="deck.pptx", data=None):
    return c.post("/lecture/jobs", files={"file": (name, data if data is not None else make_pptx(n),
                                                   "application/octet-stream")}, headers=auth())


def wait_status(c, job_id, status):
    for _ in range(20):
        body = c.get("/lecture/jobs/" + job_id, headers=auth()).json()
        if body["status"] == status:
            return body
        time.sleep(0.05)
    return body


def test_requires_token(client):
    assert client.post("/lecture/jobs").status_code == 401
    assert client.get("/lecture/jobs/" + "0" * 32, headers={"Authorization": "Bearer v1.1.bad"}).status_code == 401


def test_unconfigured_secret_is_503(client, monkeypatch):
    monkeypatch.delenv("STUDIO_TOKEN_SECRET")
    r = client.post("/lecture/jobs", headers=auth())
    assert r.status_code == 503 and "설정되지 않았습니다" in r.json()["detail"]


def test_create_poll_render_download_flow(client):
    r = upload(client)
    assert r.status_code == 202
    jid = r.json()["job_id"]
    body = wait_status(client, jid, "scripts_ready")
    assert body["status"] == "scripts_ready" and len(body["slides"]) == 3
    png = client.get("/lecture/jobs/%s/slides/1.png" % jid, headers=auth())
    assert png.status_code == 200 and png.headers["content-type"] == "image/png"
    assert client.get("/lecture/jobs/%s/video" % jid, headers=auth()).status_code == 404
    r = client.post("/lecture/jobs/%s/render" % jid, json={"scripts": ["a", "b", "c"]}, headers=auth())
    assert r.status_code == 202
    assert wait_status(client, jid, "done")["status"] == "done"
    v = client.get("/lecture/jobs/%s/video" % jid, headers=auth())
    assert v.status_code == 200 and v.headers["content-type"] == "video/mp4"
    assert 'filename="lecture.mp4"' in v.headers["content-disposition"]
    assert v.content == b"mp4data"


def test_rejects_non_pptx_and_too_many_slides(client, monkeypatch):
    assert upload(client, name="deck.pdf").status_code == 400
    assert upload(client, data=b"not a zip").status_code == 400
    monkeypatch.setenv("LECTURE_MAX_SLIDES", "2")
    r = upload(client, 3)
    assert r.status_code == 400 and "2" in r.json()["detail"]


def test_rejects_oversized_upload(client, monkeypatch):
    monkeypatch.setattr("api.lecture_routes.max_upload_bytes", lambda: 10)
    assert upload(client, data=b"x" * 11).status_code == 413


def test_render_conflicts(client):
    jid = upload(client).json()["job_id"]
    wait_status(client, jid, "scripts_ready")
    assert client.post("/lecture/jobs/%s/render" % jid, json={"scripts": ["a"]},
                       headers=auth()).status_code == 422
    # not ready / unknown
    client.store.save(_with_status(client.store, jid, "queued"))
    assert client.post("/lecture/jobs/%s/render" % jid, json={"scripts": ["a", "b", "c"]},
                       headers=auth()).status_code == 409
    assert client.post("/lecture/jobs/%s/render" % ("0" * 32), json={"scripts": []},
                       headers=auth()).status_code == 404


def test_second_render_gets_409(client):
    jid = upload(client).json()["job_id"]
    wait_status(client, jid, "scripts_ready")
    job = _with_status(client.store, jid, "rendering")
    client.store.save(job)
    assert client.post("/lecture/jobs/%s/render" % jid, json={"scripts": ["a", "b", "c"]},
                       headers=auth()).status_code == 409


def _with_status(store, jid, status):
    job = store.get(jid)
    job.status = status
    return job


def test_slide_png_out_of_range_404(client):
    jid = upload(client).json()["job_id"]
    wait_status(client, jid, "scripts_ready")
    for n in (0, 4, 99):
        assert client.get("/lecture/jobs/%s/slides/%d.png" % (jid, n), headers=auth()).status_code == 404
    assert client.get("/lecture/jobs/%s" % ("0" * 32), headers=auth()).status_code == 404


def test_health_has_lecture_configured_false_without_tools(client, monkeypatch):
    monkeypatch.setattr("shutil.which", lambda name: None)
    lecture_health.reset_cache()
    assert client.get("/health").json()["lecture_configured"] is False


def test_existing_health_keys_unchanged(client):
    body = client.get("/health").json()
    for key in ("ok", "template_configured", "llm_configured", "max_upload_mb", "supported_upload"):
        assert key in body
    assert "lecture_configured" in body


def test_lecture_configured_caches_network_part(monkeypatch):
    monkeypatch.setenv("STUDIO_TOKEN_SECRET", SECRET)
    monkeypatch.setattr("shutil.which", lambda name: "/bin/" + name)
    calls = []
    monkeypatch.setattr(lecture_health, "_network_ok", lambda: calls.append(1) or True)
    now = [100.0]
    lecture_health.reset_cache(clock=lambda: now[0])
    assert lecture_health.lecture_configured() is True
    now[0] = 120.0
    assert lecture_health.lecture_configured() is True and len(calls) == 1
    now[0] = 131.0
    lecture_health.lecture_configured()
    assert len(calls) == 2
    lecture_health.reset_cache()


def test_startup_fails_interrupted_jobs(tmp_path, monkeypatch):
    store = JobStore(tmp_path / "jobs")
    job = store.create(b"x")
    job.status = "preparing"
    store.save(job)
    monkeypatch.setattr("api.lecture_routes._store", store)
    with AsgiClient(app):
        pass
    assert store.get(job.id).status == "failed" and store.get(job.id).error_code == "interrupted"


class _FakeResp:
    def __init__(self, body, status=200):
        self._body, self.status = body, status

    def read(self):
        return self._body

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


def _tags(models):
    import json
    return _FakeResp(json.dumps({"models": [{"name": m} for m in models]}).encode())


def _network(monkeypatch, models):
    monkeypatch.setattr("core.lecture.health.urllib.request.urlopen", lambda *a, **k: _tags(models))
    monkeypatch.setattr("core.lecture.health.HttpSynthesizer",
                        lambda: type("S", (), {"healthy": lambda self: True})())


def test_network_ok_requires_script_model_listed(monkeypatch):
    monkeypatch.delenv("LECTURE_SCRIPT_MODEL", raising=False)
    _network(monkeypatch, ["gemma4:e4b"])
    assert lecture_health._network_ok() is True
    _network(monkeypatch, ["llama3:8b"])
    assert lecture_health._network_ok() is False
    _network(monkeypatch, [])
    assert lecture_health._network_ok() is False


def test_network_ok_model_name_normalisation_and_override(monkeypatch):
    monkeypatch.setenv("LECTURE_SCRIPT_MODEL", "mymodel")
    _network(monkeypatch, ["mymodel:latest"])
    assert lecture_health._network_ok() is True
    monkeypatch.setenv("LECTURE_SCRIPT_MODEL", "mymodel:latest")
    _network(monkeypatch, ["mymodel"])
    assert lecture_health._network_ok() is True


def test_secret_with_whitespace_still_verifies(client, monkeypatch):
    monkeypatch.setenv("STUDIO_TOKEN_SECRET", "  " + SECRET + "\n")
    assert client.get("/lecture/jobs/" + "0" * 32, headers=auth()).status_code == 404
    lecture_health.reset_cache()
    monkeypatch.setattr("shutil.which", lambda name: "/bin/" + name)
    monkeypatch.setattr(lecture_health, "_network_ok", lambda: True)
    assert lecture_health.lecture_configured() is True
    monkeypatch.setenv("STUDIO_TOKEN_SECRET", " \n")
    assert lecture_health.lecture_configured() is False
    lecture_health.reset_cache()


def test_blocking_store_calls_run_off_the_event_loop(client, monkeypatch):
    import asyncio
    offloaded = []
    real = asyncio.to_thread

    async def spy(func, *a, **k):
        offloaded.append(getattr(func, "__name__", str(func)))
        return await real(func, *a, **k)

    monkeypatch.setattr("api.lecture_routes.asyncio.to_thread", spy)
    jid = upload(client).json()["job_id"]
    wait_status(client, jid, "scripts_ready")
    client.post("/lecture/jobs/%s/render" % jid, json={"scripts": ["a", "b", "c"]}, headers=auth())
    for name in ("create", "purge_expired", "start_render"):
        assert name in offloaded


def test_render_rejection_codes_survive_threading(client):
    jid = upload(client).json()["job_id"]
    wait_status(client, jid, "scripts_ready")
    assert client.post("/lecture/jobs/%s/render" % jid, json={"scripts": ["a"]},
                       headers=auth()).status_code == 422
    assert client.post("/lecture/jobs/%s/render" % ("0" * 32), json={"scripts": []},
                       headers=auth()).status_code == 404
