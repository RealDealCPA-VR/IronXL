"""Local-first UI server (stdlib only). Binds to 127.0.0.1, rejects foreign Host/Origin headers,
and keeps every uploaded and generated file inside a private workspace directory."""
from __future__ import annotations

import json
import re
import shutil
import tempfile
import threading
import uuid
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from .. import errors as E
from ..ir.schema import to_jsonable
from ..runtime import api
from ..writer.recreate import ReviewRequiredError

HTML = Path(__file__).with_name("index.html")
MAX_UPLOAD = 128 * 1024 * 1024


class _BadRequest(E.InvalidInputError):
    """The request itself is malformed (not JSON, a field missing or of the wrong type): HTTP 400."""


def _field(req: dict, key: str, kind: type = str, required: bool = True):
    """``req[key]`` checked to be a ``kind`` (a list: of names); None when absent and not required."""
    if key not in req and not required:
        return None
    v = req.get(key)
    if not isinstance(v, kind) or kind is list and not all(isinstance(x, str) for x in v):
        raise _BadRequest(f"'{key}' must be " + ("a list of names" if kind is list else f"a {kind.__name__}"))
    return v


class _State:
    workspace: Path | None = None       # created by serve(), removed when its server closes


def _safe_name(name: str) -> str:
    name = Path(name).name
    name = re.sub(r"[^A-Za-z0-9._ -]", "_", name).strip() or "upload.bin"
    return name[:120]


def _ws_path(p: str) -> Path:
    """Resolve a workspace-relative path (``name`` or ``jobs/<id>/name``); anything else is refused."""
    parts = Path(p).parts
    if not parts or any(x in ("..", "") or x != _safe_name(x) for x in parts) or Path(p).is_absolute():
        raise E.InvalidInputError("path outside workspace")
    in_job = len(parts) >= 3 and parts[0] == "jobs" and _JOB.fullmatch(parts[1]) and \
        (len(parts) == 3 or (len(parts) == 4 and parts[2] == ".ironxl-quarantine"))
    if len(parts) > 1 and not in_job:
        raise E.InvalidInputError("path outside workspace")
    root = _State.workspace.resolve()
    full = (root / Path(*parts)).resolve()
    if root not in full.parents:
        raise E.InvalidInputError("path outside workspace")
    return full


_JOB = re.compile(r"job-[0-9a-f]{12}")
_LOCK = threading.Lock()


def _unique(directory: Path, name: str) -> Path:
    """First free name: never overwrite a file a user or an earlier job owns."""
    stem, suf = Path(name).stem, Path(name).suffix
    cand, n = directory / name, 2
    while cand.exists():
        cand, n = directory / f"{stem}-{n}{suf}", n + 1
    return cand


def _rel(p: Path) -> str:
    return p.resolve().relative_to(_State.workspace.resolve()).as_posix()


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
        n = self.headers.get("Content-Length", "").strip()
        if not (n.isascii() and n.isdigit()):      # missing, negative or not a number: rfile.read would not stop
            return self._send(411, {"error": "a valid Content-Length is required"})
        n = int(n)
        if n > MAX_UPLOAD:
            return self._send(413, {"error": "too large"})
        body = self.rfile.read(n)
        try:
            if u.path == "/api/upload":
                name = _safe_name(parse_qs(u.query).get("name", ["upload.bin"])[0])
                with _LOCK:
                    dst = _State.workspace / name
                    if dst.exists() and dst.read_bytes() == body:
                        return self._send(200, {"name": name})          # identical re-upload
                    dst = _unique(_State.workspace, name)
                    dst.write_bytes(body)
                return self._send(200, {"name": dst.name})
            try:
                req = json.loads(body or b"{}")
            except ValueError as exc:
                raise _BadRequest(f"request body is not JSON: {exc}") from None
            if not isinstance(req, dict):
                raise _BadRequest("request body must be a JSON object")
            return self._send(200, self._api(u.path, req))
        except _BadRequest as exc:
            return self._send(400, {"error": exc.to_dict()})
        except E.IronXLError as exc:
            return self._send(200, {"error": exc.to_dict()})
        except Exception as exc:  # surfaced to the UI, never a success state
            return self._send(500, {"error": {"error": "internal", "message": str(exc)}})

    def _api(self, path: str, req: dict):
        W = _ws_path
        ws = _State.workspace
        if path == "/api/learn":
            with _LOCK:
                out = _unique(ws, Path(_field(req, "reference")).stem + ".ixl")
                out.touch()
            try:
                b = api.learn(W(req["reference"]), out=out, policy=req.get("policy", "strict"))
            except BaseException:
                out.unlink(missing_ok=True)          # no empty placeholder is left behind
                raise
            return {"blueprint": out.name, "inspect": api.inspect(b)}
        if path == "/api/plan":
            hist = _field(req, "history", dict, required=False) or {}         # {"2025": ["tb_2025.csv"]}
            bp, data = W(_field(req, "blueprint")), [W(d) for d in _field(req, "data", list)]
            history = {y: [W(f) for f in _field(hist, y, list)] for y in hist} or None
            job = "job-" + uuid.uuid4().hex[:12]          # every plan is its own job directory
            jd = ws / "jobs" / job
            jd.mkdir(parents=True)
            out = jd / "plan.json"
            p = api.plan(bp, data, period=req.get("period") or None, out=out, history=history)
            return {"job": job, "plan": _rel(out), "status": p.status, "plan_id": p.plan_id,
                    "ledger": to_jsonable(p.ledger), "operations": p.operations,
                    "exceptions": to_jsonable(p.exceptions), "incomplete": p.incomplete}
        if path == "/api/amend":
            rules = _field(req, "rules", dict)      # a string would be read as a path, unconfined
            b = api.amend(W(_field(req, "blueprint")), rules)
            return {"blueprint": req["blueprint"], "version": b.blueprint.version, "inspect": api.inspect(b)}
        if path == "/api/recreate":
            plan_path = W(_field(req, "plan"))
            jd = plan_path.parent
            if jd.parent.name != "jobs":
                raise E.InvalidInputError("plans are executed inside their own job directory")
            with _LOCK:
                out = _unique(jd, "recreated.xlsx")
                report = jd / (out.name + ".report.json")
            try:
                res = api.recreate(plan_path, out, allow_partial=bool(req.get("allow_partial")),
                                   overwrite=False, workspace=ws, report_out=report)
                rep, published, output = res.report, True, out
            except (E.VerificationError, ReviewRequiredError) as exc:
                if "report" not in (exc.details or {}):
                    raise                               # refused before anything was written
                # not published: the quarantined file is offered for inspection only, never as a result
                rep = exc.details["report"]
                output = Path(exc.details["quarantine"])
                report = output.parent / (output.stem + ".report.json")
                return {"job": jd.name, "published": False, "output": _rel(output), "report_file": _rel(report),
                        "report": rep, "human": exc.message if hasattr(exc, "message") else str(exc)}
            return {"job": jd.name, "published": published, "output": _rel(output), "report_file": _rel(report),
                    "report": to_jsonable(rep), "human": rep.human()}
        raise E.InvalidInputError(f"unknown endpoint {path}")


class _Server(ThreadingHTTPServer):
    workspace: Path | None = None       # the private workspace serve() created for this server, if any

    def server_close(self):
        super().server_close()
        if self.workspace is not None:
            shutil.rmtree(self.workspace, ignore_errors=True)
            if _State.workspace == self.workspace:
                _State.workspace = None


def serve(port: int = 8765, open_browser: bool = True, block: bool = True):
    """With ``block=False`` the caller runs the server and calls ``server_close()``, which removes the private
    workspace this call created (a workspace set beforehand belongs to the caller and is kept)."""
    httpd = _Server(("127.0.0.1", port), Handler)
    if _State.workspace is None:
        _State.workspace = httpd.workspace = Path(tempfile.mkdtemp(prefix="ironxl-ui-"))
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
