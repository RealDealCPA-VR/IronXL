"""Plan sealing, schema validation and tamper detection.

A plan is an *approval artefact*: once a person reviews it, the exact operations they approved must be
the exact operations executed. Three layers enforce that:

1. ``seal`` stores a SHA-256 over the full canonical plan (everything except ``created`` and the seal
   fields). ``plan_id`` is derived from the same digest.
2. ``load_plan_json`` validates the serialised plan against a strict schema (known keys only, typed
   operation fields, whitelisted operation kinds) and recomputes the seal. Any edit is rejected.
3. Before execution, the runtime re-derives the plan from the bundle and the hashed inputs and requires
   the same seal (see ``ironxl.runtime.api``), so even a correctly re-sealed forgery cannot add operations
   the planner would not produce.
"""
from __future__ import annotations

import json
from datetime import datetime
import re
from pathlib import Path

from ..errors import IronXLError, EXIT_UNSAFE
from .schema import PLAN_SCHEMA, Plan, content_hash, from_dict


class PlanIntegrityError(IronXLError):
    """The plan was modified, is malformed, or no longer matches what the planner derives."""
    code = "plan_integrity"
    exit_code = EXIT_UNSAFE


_INT = (int,)
_OPT_INT = (int, type(None))
_STR = (str,)
_OPT_STR = (str, type(None))

_OP_FIELDS: dict[str, dict[str, tuple]] = {
    "insert_rows": {"sheet": _STR, "at": _INT, "count": _INT, "exemplar_row": _OPT_INT, "reason": _STR,
                    "region_id": _OPT_STR, "extensions": (list,), "occupancy": (dict,)},
    "delete_rows": {"sheet": _STR, "at": _INT, "count": _INT, "reason": _STR, "region_id": _OPT_STR,
                    "authorized_cells": (list,), "authorization": (dict,)},
    "set_value": {"sheet": _STR, "row": _INT, "col": _INT, "cell": _STR, "value": _OPT_STR, "type": _STR,
                  "reason": _STR, "lineage": (list,), "provenance": (dict,)},
    "fill_formula": {"sheet": _STR, "row": _INT, "col": _INT, "from_row": _INT, "from_reference_row": _INT,
                     "reason": _STR, "expected": _OPT_STR},
    "link_formula": {"sheet": _STR, "row": _INT, "col": _INT, "from_row": _INT, "target_row": _INT,
                     "reason": _STR, "expected": _OPT_STR, "target_key": _OPT_STR},
}
_OP_REQUIRED = {
    "insert_rows": {"sheet", "at", "count"},
    "delete_rows": {"sheet", "at", "count", "authorized_cells"},
    "set_value": {"sheet", "row", "col", "value", "type"},
    "fill_formula": {"sheet", "row", "col"},
    "link_formula": {"sheet", "row", "col", "from_row", "target_row"},
}
VALUE_TYPES = {"number", "text", "blank", "bool", "date"}
_ISO_DATE = re.compile(r"\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}:\d{2}(?:\.\d{1,6})?)?")    # a date op's value
_TOP: dict[str, tuple] = {
    "schema_version": _STR, "plan_id": _STR, "created": _STR, "engine": _STR, "policy": _STR, "status": _STR,
    "blueprint_path": _STR, "blueprint_id": _STR, "blueprint_version": _INT, "blueprint_sha256": _STR,
    "reference_sha256": _STR, "params": (dict,), "inputs": (list,), "bindings": (list,), "ledger": (list,),
    "operations": (list,), "exceptions": (list,), "incomplete": (list,), "expected": (dict,),
    "row_maps": (dict,), "content_sha256": _STR,
}
_EXCLUDE = Plan.VOLATILE_FIELDS


def plan_digest(plan: Plan) -> str:
    return content_hash(plan, exclude=_EXCLUDE)


def seal(plan: Plan) -> Plan:
    plan.content_sha256 = plan_digest(plan)
    plan.plan_id = "plan-" + plan.content_sha256[:16]
    return plan


def check_seal(plan: Plan) -> None:
    if not plan.content_sha256:
        raise PlanIntegrityError("plan is not sealed (no content_sha256); re-run `ironxl plan`")
    actual = plan_digest(plan)
    if actual != plan.content_sha256 or plan.plan_id != "plan-" + plan.content_sha256[:16]:
        raise PlanIntegrityError("plan content does not match its seal: the plan was modified after planning",
                                 details={"sealed": plan.content_sha256, "actual": actual})


def validate_plan_dict(d) -> list[str]:
    problems: list[str] = []
    if not isinstance(d, dict):
        return ["plan must be a JSON object"]
    for k in d:
        if k not in _TOP:
            problems.append(f"unknown top-level key {k!r}")
    for k, types_ in _TOP.items():
        if k not in d:
            problems.append(f"missing key {k!r}")
        elif not isinstance(d[k], types_) or isinstance(d[k], bool) and bool not in types_:
            problems.append(f"{k}: wrong type {type(d[k]).__name__}")
    if problems:
        return problems
    if d["schema_version"] != PLAN_SCHEMA:
        problems.append(f"schema_version {d['schema_version']!r} != {PLAN_SCHEMA!r}")
    if d["status"] not in ("ready", "review", "blocked"):
        problems.append(f"status {d['status']!r} invalid")
    for i, op in enumerate(d["operations"]):
        problems += [f"operations[{i}]: {p}" for p in _validate_op(op)]
    for i, inp in enumerate(d["inputs"]):
        if not isinstance(inp, dict) or not isinstance(inp.get("sha256"), str) or not inp.get("name"):
            problems.append(f"inputs[{i}]: needs name and sha256")
        elif not re.fullmatch(r"current|history:\d{4}", str(inp.get("role"))):
            problems.append(f"inputs[{i}].role {inp.get('role')!r}: not 'current' or 'history:YYYY'")
    return problems


def _validate_op(op) -> list[str]:
    if not isinstance(op, dict):
        return ["not an object"]
    kind = op.get("op")
    if kind not in _OP_FIELDS:
        return [f"unknown operation {kind!r}"]
    spec = _OP_FIELDS[kind]
    out = []
    for k, v in op.items():
        if k == "op":
            continue
        if k not in spec:
            out.append(f"{kind}: unknown field {k!r}")
        elif not isinstance(v, spec[k]) or (isinstance(v, bool) and bool not in spec[k]):
            out.append(f"{kind}.{k}: wrong type {type(v).__name__}")
    for k in _OP_REQUIRED[kind]:
        if k not in op:
            out.append(f"{kind}: missing {k!r}")
    if kind == "fill_formula" and ("from_row" in op) == ("from_reference_row" in op):
        out.append("fill_formula: needs exactly one of 'from_row' and 'from_reference_row'")
    for k in ("row", "col", "at", "count", "from_row", "from_reference_row", "target_row"):
        if isinstance(op.get(k), int) and not isinstance(op.get(k), bool) and op[k] < 1:
            out.append(f"{kind}.{k} must be >= 1")
    if kind == "set_value" and op.get("type") not in VALUE_TYPES:
        out.append(f"set_value.type {op.get('type')!r} not in {sorted(VALUE_TYPES)}")
    if kind == "set_value" and op.get("type") == "blank" and op.get("value") is not None:
        out.append("set_value: blank with a value")
    if kind == "set_value" and op.get("type") == "date" and not _valid_date(op.get("value")):
        out.append(f"set_value: date value {op.get('value')!r} is not an ISO date 'YYYY-MM-DD[THH:MM:SS]'")
    return out


def _valid_date(v) -> bool:
    try:
        return isinstance(v, str) and bool(_ISO_DATE.fullmatch(v)) and bool(datetime.fromisoformat(v))
    except ValueError:
        return False


def load_plan_json(path: str | Path) -> Plan:
    try:
        raw = Path(path).read_text(encoding="utf-8")
        d = json.loads(raw)
    except (OSError, ValueError) as exc:
        from ..errors import InvalidInputError
        raise InvalidInputError(f"cannot read plan {path}: {exc}") from exc
    problems = validate_plan_dict(d)
    if problems:
        raise PlanIntegrityError("malformed plan: " + "; ".join(problems[:10]), details={"problems": problems})
    plan = from_dict(Plan, d)
    check_seal(plan)
    return plan


__all__ = ["PlanIntegrityError", "seal", "check_seal", "plan_digest", "validate_plan_dict", "load_plan_json"]
