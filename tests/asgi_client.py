"""Tiny synchronous ASGI test driver (no httpx needed)."""

from __future__ import annotations

import asyncio
import json as _json
import uuid
from typing import Any, Dict, Optional
from urllib.parse import urlsplit


class AsgiResponse:
    def __init__(self, status_code: int, headers: Dict[str, str], content: bytes):
        self.status_code = status_code
        self.headers = headers
        self.content = content

    @property
    def text(self) -> str:
        return self.content.decode("utf-8")

    def json(self) -> Any:
        return _json.loads(self.content.decode("utf-8"))


def _multipart(data: Optional[dict], files: Optional[dict]):
    boundary = "----asgiclient" + uuid.uuid4().hex
    out = b""
    for k, v in (data or {}).items():
        out += ("--%s\r\nContent-Disposition: form-data; name=\"%s\"\r\n\r\n%s\r\n"
                % (boundary, k, v)).encode("utf-8")
    for k, (fname, content, ctype) in (files or {}).items():
        out += ("--%s\r\nContent-Disposition: form-data; name=\"%s\"; filename=\"%s\"\r\n"
                "Content-Type: %s\r\n\r\n" % (boundary, k, fname, ctype)).encode("utf-8")
        out += content + b"\r\n"
    out += ("--%s--\r\n" % boundary).encode("utf-8")
    return out, "multipart/form-data; boundary=" + boundary


class AsgiClient:
    def __init__(self, app):
        self.app = app
        self._loop: Optional[asyncio.AbstractEventLoop] = None

    # --- lifespan -------------------------------------------------------
    def __enter__(self):
        self._loop = asyncio.new_event_loop()

        async def start():
            self._to_app = asyncio.Queue()
            self._from_app = asyncio.Queue()

            async def receive():
                return await self._to_app.get()

            async def send(msg):
                await self._from_app.put(msg)

            self._task = asyncio.ensure_future(
                self.app({"type": "lifespan", "asgi": {"version": "3.0"}}, receive, send))
            await self._to_app.put({"type": "lifespan.startup"})
            msg = await self._from_app.get()
            if msg["type"] == "lifespan.startup.failed":
                raise RuntimeError(msg.get("message", "startup failed"))

        self._loop.run_until_complete(start())
        return self

    def __exit__(self, *exc):
        async def stop():
            await self._to_app.put({"type": "lifespan.shutdown"})
            await self._from_app.get()
            await self._task

        try:
            self._loop.run_until_complete(stop())
        finally:
            self._loop.close()
            self._loop = None
        return False

    # --- requests -------------------------------------------------------
    def get(self, path, headers=None):
        return self._request("GET", path, b"", headers or {})

    def post(self, path, json=None, data=None, files=None, headers=None):
        hdrs = dict(headers or {})
        body = b""
        if files is not None:
            body, ctype = _multipart(data, files)
            hdrs["content-type"] = ctype
        elif json is not None:
            body = _json.dumps(json).encode("utf-8")
            hdrs["content-type"] = "application/json"
        elif data is not None:
            from urllib.parse import urlencode
            body = urlencode(data).encode("utf-8")
            hdrs["content-type"] = "application/x-www-form-urlencoded"
        return self._request("POST", path, body, hdrs)

    def _request(self, method, path, body, headers):
        parts = urlsplit(path)
        hdr_list = [(k.lower().encode("latin-1"), str(v).encode("latin-1"))
                    for k, v in headers.items()]
        hdr_list.append((b"host", b"testserver"))
        hdr_list.append((b"content-length", str(len(body)).encode()))
        scope = {
            "type": "http", "asgi": {"version": "3.0"}, "http_version": "1.1",
            "method": method, "scheme": "http", "path": parts.path,
            "raw_path": parts.path.encode("latin-1"),
            "query_string": parts.query.encode("latin-1"),
            "root_path": "", "headers": hdr_list,
            "client": ("testclient", 50000), "server": ("testserver", 80),
        }

        async def run():
            sent = False
            disconnect = asyncio.Event()

            async def receive():
                nonlocal sent
                if not sent:
                    sent = True
                    return {"type": "http.request", "body": body, "more_body": False}
                await disconnect.wait()
                return {"type": "http.disconnect"}

            status = {}
            chunks = []

            async def send(msg):
                if msg["type"] == "http.response.start":
                    status["code"] = msg["status"]
                    status["headers"] = {k.decode("latin-1").lower(): v.decode("latin-1")
                                         for k, v in msg.get("headers", [])}
                elif msg["type"] == "http.response.body":
                    chunks.append(msg.get("body", b""))

            await self.app(scope, receive, send)
            disconnect.set()
            return AsgiResponse(status["code"], status["headers"], b"".join(chunks))

        if self._loop is not None:
            return self._loop.run_until_complete(run())
        return asyncio.run(run())
