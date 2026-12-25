"""Public Python API. The CLI, MCP server and UI are thin layers over these functions.

    bundle = ironxl.learn("reference.xlsx", out="report.ixl")
    plan   = ironxl.plan(bundle, data=["tb_2026.csv"], period="2026")
    result = ironxl.recreate(plan, output="recreated.xlsx")
    report = ironxl.verify(result)
"""
from __future__ import annotations

import copy
import json
from collections import Counter
from pathlib import Path

from ..adapters.data import Table, load_tables
from ..errors import InvalidInputError
from ..infer.compile import apply_rules, compile_blueprint, now_iso
from ..ir.bundle import Bundle, load_bundle, save_bundle
from ..ir.schema import (Blueprint, Invariant, Plan, Report, Rules, VersionEntry, from_dict, pretty_json,
                         to_jsonable)
from ..limits import Limits
from ..planner.plan import build_plan
from ..verify.diff import diff_workbooks
from ..verify.verifier import verify as _verify
from ..writer.recreate import RecreateResult, execute
from .trace import emit

ALLOWED = {"expansion": {"none", "proposed", "authorized"}, "absence": {"flag", "zero", "remove", "carryforward"},
           "historical": {"rollforward", "retain", "clear"}, "null_policy": {"flag", "zero", "default"},
           "duplicates": {"conflict", "sum"}}


# --- learn ---------------------------------------------------------------------------------------
def learn(reference: str | Path, *, examples: list[str] | None = None, policy: str = "strict",
          rules: dict | Rules | None = None, out: str | Path | None = None, limits: Limits | None = None) -> Bundle:
    if policy not in ("strict", "lenient"):
        raise InvalidInputError("policy must be 'strict' or 'lenient'")
    r = _rules(rules) if rules is not None else None
    bp, raw = compile_blueprint(reference, policy=policy, examples=examples, rules=r, limits=limits)
    bundle = Bundle(bp, raw, Path(reference).name)
    if r is not None:
        validate_rules(bp, r)
    if out:
        save_bundle(bundle, out)
        bundle.path = str(out)  # type: ignore[attr-defined]
    emit("learn", {"blueprint_id": bp.blueprint_id, "regions": len(bp.regions), "cells": len(bp.cells)})
    return bundle


def _bundle(obj) -> tuple[Bundle, str]:
    if isinstance(obj, Bundle):
        return obj, getattr(obj, "path", "")
    if isinstance(obj, (str, Path)):
        b = load_bundle(obj)
        b.path = str(obj)  # type: ignore[attr-defined]
        return b, str(obj)
    raise InvalidInputError("expected a blueprint bundle or a path to a .ixl file")


def inspect(blueprint) -> dict:
    b, path = _bundle(blueprint)
    bp = b.blueprint
    return {
        "blueprint_id": bp.blueprint_id, "version": bp.version, "schema": bp.schema_version, "policy": bp.policy,
        "source": to_jsonable(bp.source), "exportable": bp.exportable, "sensitivity": bp.sensitivity,
        "period": to_jsonable(bp.period),
        "sheets": [{"name": s.name, "state": s.state, "cells": s.cell_count, "formulas": s.formula_count,
                    "protected": s.protected} for s in bp.sheets],
        "regions": [{"id": r.id, "sheet": r.sheet, "kind": r.kind, "rows": f"{r.first_row}-{r.last_row}",
                     "title": r.title, "records": len(r.rows), "expansion": r.expansion, "absence": r.absence,
                     "fields": [{"id": f.id, "role": f.role, "header": f.header, "col": f.col} for f in r.fields],
                     "group_field": r.group_field, "source_region": r.source_region, "filter": r.filter_values,
                     "summaries": [f"{s.row}:{s.col} ={s.formula}" for s in r.summaries],
                     "confidence": r.confidence, "evidence": [e.detail for e in r.evidence]} for r in bp.regions],
        "roles": dict(Counter(c.role for c in bp.cells)),
        "capabilities": to_jsonable(bp.capabilities),
        "invariants": to_jsonable(bp.invariants),
        "formula_stats": {k: v for k, v in bp.formula_stats.items() if k != "repeated_patterns"},
        "exceptions": bp.exceptions,
        "rules": to_jsonable(bp.rules),
        "history": to_jsonable(bp.history),
    }


def explain_cell(blueprint, ref: str) -> dict:
    """Advanced inspection: role, evidence, region, dependencies of one cell ("Sheet!A1")."""
    b, _ = _bundle(blueprint)
    sheet, a1 = ref.rsplit("!", 1)
    for c in b.blueprint.cells:
        if c.sheet == sheet and c.ref == a1.upper():
            return to_jsonable(c)
    raise InvalidInputError(f"{ref} is not a relevant cell in this blueprint")


# --- plan ------------------------------------------------------------------------------------------
def plan(blueprint, data, *, period: str | int | None = None, policy: str | None = None,
         out: str | Path | None = None, options: dict | None = None, limits: Limits | None = None) -> Plan:
    b, path = _bundle(blueprint)
    if isinstance(data, (str, Path, dict, Table)):
        data = [data]
    tables = load_tables([str(d) if isinstance(d, Path) else d for d in data], limits=limits)
    p = build_plan(b, tables, bundle_path=path, period=str(period) if period is not None else None,
                   policy=policy, options=options)
    p._bundle = b  # type: ignore[attr-defined]
    if out:
        Path(out).write_text(pretty_json(p), encoding="utf-8")
    emit("plan", {"plan_id": p.plan_id, "status": p.status, "ops": len(p.operations),
                  "exceptions": len(p.exceptions)})
    return p


def load_plan(path: str | Path) -> Plan:
    try:
        return from_dict(Plan, json.loads(Path(path).read_text(encoding="utf-8")))
    except (OSError, ValueError) as exc:
        raise InvalidInputError(f"cannot read plan {path}: {exc}") from exc


def _plan_and_bundle(p) -> tuple[Plan, Bundle, str]:
    if isinstance(p, (str, Path)):
        p = load_plan(p)
    b = getattr(p, "_bundle", None)
    path = p.blueprint_path
    if b is None:
        if not path:
            raise InvalidInputError("plan does not reference a saved blueprint bundle")
        b = load_bundle(path)
    return p, b, path


# --- recreate / verify -------------------------------------------------------------------------------
def recreate(plan_obj, output: str | Path, *, allow_partial: bool = False, overwrite: bool = False) -> RecreateResult:
    p, b, path = _plan_and_bundle(plan_obj)
    res = execute(p, b, output, bundle_path=path or None, allow_partial=allow_partial, overwrite=overwrite)
    res._plan, res._bundle = p, b  # type: ignore[attr-defined]
    emit("recreate", {"run_id": res.run_id, "plan_id": p.plan_id, "partial": res.partial})
    return res


def verify(result, *, blueprint=None, plan=None, report_out: str | Path | None = None) -> Report:
    if isinstance(result, RecreateResult):
        out = result.output_path
        p = plan or getattr(result, "_plan", None)
        b = getattr(result, "_bundle", None)
        run_id = result.run_id
    else:
        out, p, b, run_id = str(result), plan, None, None
    if p is None:
        raise InvalidInputError("verify needs the plan that produced the output")
    p, pb, _ = _plan_and_bundle(p)
    if blueprint is not None:
        b, _ = _bundle(blueprint)
    b = b or pb
    rep = _verify(out, p, b, run_id=run_id)
    if report_out:
        Path(report_out).write_text(pretty_json(rep), encoding="utf-8")
    emit("verify", {"run_id": rep.run_id, "status": rep.status,
                    "checks": {c.id: c.status for c in rep.checks}})
    return rep


def diff(a: str | Path, b: str | Path) -> dict:
    return diff_workbooks(a, b)


# --- rules / versions -----------------------------------------------------------------------------
def _rules(r) -> Rules:
    if isinstance(r, Rules):
        return r
    if isinstance(r, (str, Path)):
        r = json.loads(Path(r).read_text(encoding="utf-8"))
    if not isinstance(r, dict):
        raise InvalidInputError("rules must be a JSON object")
    return from_dict(Rules, r)


def validate_rules(bp: Blueprint, rules: Rules) -> None:
    ids = {r.id: r for r in bp.regions}
    problems = []
    for scope in rules.aliases:
        if scope != "*" and scope not in ids:
            problems.append(f"aliases: unknown region {scope}")
    for rid, pol in rules.region_policies.items():
        if rid not in ids:
            problems.append(f"region_policies: unknown region {rid}")
            continue
        for k, v in pol.items():
            if k in ALLOWED and v not in ALLOWED[k]:
                problems.append(f"region_policies.{rid}.{k}: {v!r} not in {sorted(ALLOWED[k])}")
            if k == "fields":
                fids = {f.id for f in ids[rid].fields}
                for fid in v:
                    if fid not in fids:
                        problems.append(f"region_policies.{rid}.fields: unknown field {fid}")
    for rid, fm in rules.field_bindings.items():
        if rid not in ids:
            problems.append(f"field_bindings: unknown region {rid}")
    for key, pol in rules.historical.items():
        rid = key.split(":", 1)[0]
        if rid not in ids:
            problems.append(f"historical: unknown region in {key}")
        if pol.get("policy") not in ALLOWED["historical"]:
            problems.append(f"historical.{key}: policy must be one of {sorted(ALLOWED['historical'])}")
    if problems:
        raise InvalidInputError("invalid rules: " + "; ".join(problems), details={"problems": problems})


def _merge_rules(base: Rules, new: Rules) -> Rules:
    out = copy.deepcopy(base)
    for scope, m in new.aliases.items():
        out.aliases.setdefault(scope, {}).update(m)
    for rid, m in new.field_bindings.items():
        out.field_bindings.setdefault(rid, {}).update(m)
    out.table_bindings.update(new.table_bindings)
    for rid, pol in new.region_policies.items():
        cur = out.region_policies.setdefault(rid, {})
        for k, v in pol.items():
            if k == "fields":
                for fid, fp in v.items():
                    cur.setdefault("fields", {}).setdefault(fid, {}).update(fp)
            else:
                cur[k] = v
    out.role_overrides.update(new.role_overrides)
    out.historical.update(new.historical)
    inv_ids = {i.id for i in out.invariants}
    for inv in new.invariants:
        inv.status = "confirmed"
        if inv.id in inv_ids:
            out.invariants = [i for i in out.invariants if i.id != inv.id]
        out.invariants.append(inv)
    out.ignore_keys = sorted(set(out.ignore_keys) | set(new.ignore_keys))
    return out


def amend(blueprint, rules, *, out: str | Path | None = None, note: str = "rules amended") -> Bundle:
    """Fold approved corrections into a *new* blueprint version (old versions kept for rollback)."""
    b, path = _bundle(blueprint)
    bp = b.blueprint
    new_rules = _rules(rules)
    validate_rules(bp, new_rules)
    history = dict(b.history)
    history[bp.version] = to_jsonable(bp)
    nb = copy.deepcopy(bp)
    nb.rules = _merge_rules(bp.rules, new_rules)
    apply_rules(nb)
    nb.parent_version, nb.version = bp.version, bp.version + 1
    nb.created = now_iso()
    nb.semantic_hash = nb.compute_semantic_hash()
    nb.history = list(bp.history) + [VersionEntry(nb.version, nb.semantic_hash, note, nb.created)]
    bundle = Bundle(nb, b.reference, b.reference_name, history)
    target = out or path
    if target:
        save_bundle(bundle, target)
        bundle.path = str(target)  # type: ignore[attr-defined]
    emit("amend", {"blueprint_id": nb.blueprint_id, "version": nb.version})
    return bundle


def rollback(blueprint, version: int, *, out: str | Path | None = None) -> Bundle:
    b, path = _bundle(blueprint)
    if version not in b.history:
        raise InvalidInputError(f"version {version} not in bundle history {sorted(b.history)}")
    old = from_dict(Blueprint, b.history[version])
    history = dict(b.history)
    history[b.blueprint.version] = to_jsonable(b.blueprint)
    old.parent_version, old.version = b.blueprint.version, b.blueprint.version + 1
    old.created = now_iso()
    old.history = list(b.blueprint.history) + [VersionEntry(old.version, old.semantic_hash,
                                                            f"rollback to v{version}", old.created)]
    bundle = Bundle(old, b.reference, b.reference_name, history)
    target = out or path
    if target:
        save_bundle(bundle, target)
        bundle.path = str(target)  # type: ignore[attr-defined]
    return bundle


def reference_data(blueprint) -> list[dict]:
    """The reference's own region data as record tables (for no-op round-trip and regression tests)."""
    b, _ = _bundle(blueprint)
    from ..adapters.package import SafePackage
    from ..inventory.cells import load_model
    model = load_model(SafePackage(b.reference, name=b.reference_name))
    out = []
    for reg in b.blueprint.regions:
        if reg.kind != "records":
            continue
        recs = []
        for rr in reg.rows:
            rec = {}
            for f in reg.fields:
                if f.role in ("key", "group", "input"):
                    ci = model.get(reg.sheet, rr.row, f.col)
                    rec[f.header or f.id] = None if ci is None else ci.value
            recs.append(rec)
        out.append({"name": reg.id, "records": recs})
    return out


__all__ = ["learn", "inspect", "explain_cell", "plan", "load_plan", "recreate", "verify", "diff", "amend",
           "rollback", "reference_data", "Invariant"]
