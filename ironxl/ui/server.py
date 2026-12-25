"""Local-first UI server (stdlib only). Binds to 127.0.0.1, rejects foreign Host/Origin headers,
and keeps every uploaded and generated file inside a private workspace directory."""
from __future__ import annotations

import json
import re
import tempfile
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from .. import errors as E
from ..ir.schema import to_jsonable
from ..runtime import api

HTML = Path(__file__).with_name("index.html")
MAX_UPLOAD = 128 * 1024 * 1024


class _State:
    workspace = Path(tempfile.mkdtemp(prefix="ironxl-ui-"))
    port = 8765


def _safe_name(name: str) -> str:
    name = Path(name).name
    name = re.sub(r"[^A-Za-z0-9._ -]", "_", name).strip() or "upload.bin"
    return name[:120]


def _ws_path(p: str) -> Path:
    full = (_State.workspace / Path(p).name).resolve()
    if full.parent != _State.workspace.resolve():
        raise E.InvalidInputError("path outside workspace")
    return full


class Handler(BaseHTTPRequestHandler):
    server_version = "IronXL-UI"

    def log_message(self, fmt, *args):  # quiet
        pass

    def _guard(self) -> bool:
        host = (self.headers.get("Host") or "").split(":")[0]
        origin = self.headers.get("Origin")
        if host not in ("127.0.0.1", "localhost"):
            self._send(403, {"error": "forbidden host"})
            return False
        if origin and urlparse(origin).hostname not in ("127.0.0.1", "localhost"):
            self._send(403, {"error": "forbidden origin"})
            return False
        return True

    def _send(self, code: int, payload, ctype="application/json"):
        body = payload if isinstance(payload, bytes) else json.dumps(payload, default=str).encode()
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Content-Security-Policy", "default-src 'self'; style-src 'self' 'unsafe-inline'; "
                                                    "script-src 'self' 'unsafe-inline'; img-src 'self' data:")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if not self._guard():
            return
        u = urlparse(self.path)
        if u.path in ("/", "/index.html"):
            return self._send(200, HTML.read_bytes(), "text/html; charset=utf-8")
        if u.path == "/api/download":
            name = parse_qs(u.query).get("name", [""])[0]
            try:
                p = _ws_path(name)
            except E.IronXLError:
                return self._send(400, {"error": "bad name"})
            if not p.exists():
                return self._send(404, {"error": "not found"})
            self.send_response(200)
            self.send_header("Content-Type", "application/octet-stream")
            self.send_header("Content-Disposition", f'attachment; filename="{p.name}"')
            data = p.read_bytes()
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
            return
        self._send(404, {"error": "not found"})

    def do_POST(self):
        if not self._guard():
            return
        u = urlparse(self.path)
        n = int(self.headers.get("Content-Length") or 0)
        if n > MAX_UPLOAD:
            return self._send(413, {"error": "too large"})
        body = self.rfile.read(n)
        try:
            if u.path == "/api/upload":
                name = _safe_name(parse_qs(u.query).get("name", ["upload.bin"])[0])
                (_State.workspace / name).write_bytes(body)
                return self._send(200, {"name": name})
            req = json.loads(body or b"{}")
            return self._send(200, self._api(u.path, req))
        except E.IronXLError as exc:
            return self._send(200, {"error": exc.to_dict()})
        except Exception as exc:  # surfaced to the UI, never a success state
            return self._send(500, {"error": {"error": "internal", "message": str(exc)}})

    def _api(self, path: str, req: dict):
        W = _ws_path
        if path == "/api/learn":
            out = W(Path(req["reference"]).stem + ".ixl")
            b = api.learn(W(req["reference"]), out=out, policy=req.get("policy", "strict"))
            return {"blueprint": out.name, "inspect": api.inspect(b)}
        if path == "/api/plan":
            out = W("plan.json")
            p = api.plan(W(req["blueprint"]), [W(d) for d in req["data"]], period=req.get("period") or None, out=out)
            return {"plan": out.name, "status": p.status, "plan_id": p.plan_id, "ledger": to_jsonable(p.ledger),
                    "operations": p.operations, "exceptions": to_jsonable(p.exceptions), "incomplete": p.incomplete}
        if path == "/api/amend":
            b = api.amend(W(req["blueprint"]), req["rules"])
            return {"blueprint": req["blueprint"], "version": b.blueprint.version, "inspect": api.inspect(b)}
        if path == "/api/recreate":
            out = W(req.get("out") or "recreated.xlsx")
            res = api.recreate(W(req["plan"]), out, allow_partial=bool(req.get("allow_partial")), overwrite=True)
            rep = api.verify(res, report_out=W(out.name + ".report.json"))
            return {"output": out.name, "report_file": out.name + ".report.json", "report": to_jsonable(rep),
                    "human": rep.human()}
        raise E.InvalidInputError(f"unknown endpoint {path}")


def serve(port: int = 8765, open_browser: bool = True, block: bool = True):
    _State.port = port
    httpd = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    url = f"http://127.0.0.1:{port}/"
    print(f"IronXL UI on {url}  (workspace: {_State.workspace})")
    if open_browser:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    if block:
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            pass
        finally:
            httpd.server_close()
    return httpd
