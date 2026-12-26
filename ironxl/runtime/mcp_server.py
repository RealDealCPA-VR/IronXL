"""Minimal, dependency-free MCP server (JSON-RPC 2.0 over stdio, newline-delimited).

Tools: ironxl_learn, ironxl_inspect, ironxl_plan, ironxl_recreate, ironxl_verify, ironxl_diff, ironxl_amend.
Same engine and policy layer as the CLI; results are JSON with run/plan/blueprint ids for orchestration.
File paths are resolved relative to IRONXL_WORKSPACE (default: current directory) and may not escape it.
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

from .. import errors as E
from ..ir.schema import to_jsonable
from ..version import __version__
from . import api

PROTOCOL = "2025-06-18"

TOOLS = {
    "ironxl_learn": {
        "description": "Compile a reference Excel workbook into a versioned IronXL blueprint (.ixl).",
        "inputSchema": {"type": "object", "required": ["reference", "out"], "properties": {
            "reference": {"type": "string"}, "out": {"type": "string"},
            "examples": {"type": "array", "items": {"type": "string"}},
            "policy": {"type": "string", "enum": ["strict", "lenient"]}}}},
    "ironxl_inspect": {
        "description": "Show regions, roles, capabilities, evidence and exceptions of a blueprint, or explain one cell.",
        "inputSchema": {"type": "object", "required": ["blueprint"], "properties": {
            "blueprint": {"type": "string"}, "cell": {"type": "string"}}}},
    "ironxl_plan": {
        "description": "Dry-run: map new data files onto a blueprint and write an edit plan (no workbook is written).",
        "inputSchema": {"type": "object", "required": ["blueprint", "data", "out"], "properties": {
            "blueprint": {"type": "string"}, "data": {"type": "array", "items": {"type": "string"}},
            "period": {"type": "string"}, "out": {"type": "string"},
            "history": {"type": "object", "description": "earlier-period data: {\"2025\": [\"tb_2025.csv\"]}",
                        "additionalProperties": {"type": "array", "items": {"type": "string"}}}}}},
    "ironxl_recreate": {
        "description": "Apply an approved plan to a fresh copy of the reference and verify the result.",
        "inputSchema": {"type": "object", "required": ["plan", "out"], "properties": {
            "plan": {"type": "string"}, "out": {"type": "string"}, "allow_partial": {"type": "boolean"}}}},
    "ironxl_verify": {
        "description": "Independently verify an output workbook against its plan.",
        "inputSchema": {"type": "object", "required": ["output", "plan"], "properties": {
            "output": {"type": "string"}, "plan": {"type": "string"}}}},
    "ironxl_diff": {
        "description": "Diff two workbooks (package parts and cells).",
        "inputSchema": {"type": "object", "required": ["a", "b"], "properties": {
            "a": {"type": "string"}, "b": {"type": "string"}}}},
    "ironxl_amend": {
        "description": "Fold approved rules (aliases, bindings, policies, invariants) into a new blueprint version.",
        "inputSchema": {"type": "object", "required": ["blueprint", "rules"], "properties": {
            "blueprint": {"type": "string"}, "rules": {"type": "object"}}}},
}


def _ws() -> Path:
    return Path(os.environ.get("IRONXL_WORKSPACE", os.getcwd())).resolve()


def _p(path: str) -> str:
    return str(api._contained(path, _ws(), "path"))


def _new(path: str) -> str:
    out = _p(path)
    api.new_file(out)
    return out


def call_tool(name: str, args: dict) -> dict:
    if name == "ironxl_learn":
        b = api.learn(_p(args["reference"]), examples=[_p(x) for x in args.get("examples", [])],
                      policy=args.get("policy", "strict"), out=_new(args["out"]))
        return api.inspect(b)
    if name == "ironxl_inspect":
        if args.get("cell"):
            return api.explain_cell(_p(args["blueprint"]), args["cell"])
        return api.inspect(_p(args["blueprint"]))
    if name == "ironxl_plan":
        hist = {str(y): [_p(f) for f in (fs if isinstance(fs, list) else [fs])]
                for y, fs in (args.get("history") or {}).items()}
        p = api.plan(_p(args["blueprint"]), [_p(d) for d in args["data"]], period=args.get("period"),
                     out=_new(args["out"]), history=hist or None)
        return {"plan_id": p.plan_id, "status": p.status, "operations": len(p.operations),
                "exceptions": to_jsonable(p.exceptions), "plan": args["out"]}
    if name == "ironxl_recreate":
        # the workspace also confines the paths *inside* the plan (blueprint, inputs)
        res = api.recreate(_p(args["plan"]), _p(args["out"]), allow_partial=bool(args.get("allow_partial")),
                           workspace=_ws())
        rep = res.report
        return {"run_id": res.run_id, "output": args["out"], "status": rep.status, "statuses": rep.statuses,
                "report": to_jsonable(rep)}
    if name == "ironxl_verify":
        rep = api.verify(_p(args["output"]), plan=_p(args["plan"]), workspace=_ws())
        return to_jsonable(rep)
    if name == "ironxl_diff":
        return api.diff(_p(args["a"]), _p(args["b"]))
    if name == "ironxl_amend":
        if not isinstance(args["rules"], dict):          # a string would be read as a path, unconfined
            raise E.InvalidInputError("rules must be a JSON object")
        b = api.amend(_p(args["blueprint"]), args["rules"])
        return {"blueprint_id": b.blueprint.blueprint_id, "version": b.blueprint.version}
    raise E.InvalidInputError(f"unknown tool {name}")


def handle(msg) -> dict | None:
    if not isinstance(msg, dict):
        return {"jsonrpc": "2.0", "id": None, "error": {"code": -32600, "message": "invalid request"}}
    mid = msg.get("id")
    method = msg.get("method")
    if method == "initialize":
        return _ok(mid, {"protocolVersion": PROTOCOL, "capabilities": {"tools": {}},
                         "serverInfo": {"name": "ironxl", "version": __version__}})
    if method in ("notifications/initialized", "notifications/cancelled"):
        return None
    if method == "ping":
        return _ok(mid, {})
    if method == "tools/list":
        return _ok(mid, {"tools": [{"name": k, **v} for k, v in TOOLS.items()]})
    if method == "tools/call":
        params = msg.get("params", {})
        try:
            result = call_tool(params.get("name"), params.get("arguments") or {})
            return _ok(mid, {"content": [{"type": "text", "text": json.dumps(result, default=str)}],
                             "structuredContent": json.loads(json.dumps(result, default=str)), "isError": False})
        except E.IronXLError as exc:
            return _ok(mid, {"content": [{"type": "text", "text": json.dumps(exc.to_dict(), default=str)}],
                             "isError": True})
        except Exception as exc:          # bad arguments never end the server
            return _ok(mid, {"content": [{"type": "text", "text": f"error: {type(exc).__name__}: {exc}"}],
                             "isError": True})
    if mid is None:
        return None
    return {"jsonrpc": "2.0", "id": mid, "error": {"code": -32601, "message": f"method not found: {method}"}}


def _ok(mid, result) -> dict:
    return {"jsonrpc": "2.0", "id": mid, "result": result}


def main() -> None:
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            msg = json.loads(line)
        except ValueError:
            sys.stdout.write(json.dumps({"jsonrpc": "2.0", "id": None,
                                         "error": {"code": -32700, "message": "parse error"}}) + "\n")
            sys.stdout.flush()
            continue
        resp = handle(msg)
        if resp is not None:
            sys.stdout.write(json.dumps(resp, default=str) + "\n")
            sys.stdout.flush()


if __name__ == "__main__":  # pragma: no cover
    main()
