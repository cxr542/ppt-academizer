from __future__ import annotations

from typing import Optional

from fastapi import FastAPI, File, Header, UploadFile
from pydantic import BaseModel

from tests.asgi_client import AsgiClient


class Item(BaseModel):
    name: str


def _app(state):
    app = FastAPI()

    @app.on_event("startup")
    def _up():
        state["up"] = True

    @app.get("/hello")
    def hello(q: str = "x", x_token: Optional[str] = Header(None)):
        return {"q": q, "token": x_token}

    @app.post("/item")
    def item(i: Item):
        return {"got": i.name}

    @app.post("/upload")
    async def upload(file: UploadFile = File(...)):
        data = await file.read()
        return {"name": file.filename, "size": len(data), "type": file.content_type}

    return app


def test_get_json_query_and_headers():
    c = AsgiClient(_app({}))
    r = c.get("/hello?q=abc", headers={"X-Token": "t1"})
    assert r.status_code == 200
    assert r.json() == {"q": "abc", "token": "t1"}
    assert r.headers["content-type"].startswith("application/json")
    assert isinstance(r.content, bytes)


def test_post_json():
    r = AsgiClient(_app({})).post("/item", json={"name": "한글"})
    assert r.status_code == 200 and r.json() == {"got": "한글"}


def test_multipart_upload():
    r = AsgiClient(_app({})).post(
        "/upload", files={"file": ("a.bin", b"\x00\x01\x02", "application/octet-stream")})
    assert r.json() == {"name": "a.bin", "size": 3, "type": "application/octet-stream"}


def test_startup_event_runs_in_context_manager():
    state = {}
    with AsgiClient(_app(state)) as c:
        assert state.get("up") is True
        assert c.get("/hello").status_code == 200
