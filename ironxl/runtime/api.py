"""Public Python API. The CLI, MCP server and UI are thin layers over these functions.

    bundle = ironxl.learn("reference.xlsx", out="report.ixl")
    plan   = ironxl.plan(bundle, data=["tb_2026.csv"], period="2026")
    result = ironxl.recreate(plan, output="recreated.xlsx")
    report = ironxl.verify(result)
"""
from __future__ import annotations

import copy
import json
import os
import re
import uuid
from collections import Counter
from pathlib import Path

from ..adapters.data import Table, load_tables
from ..errors import InvalidInputError, OutputExistsError, PreconditionError, VerificationError
from ..infer.compile import apply_rules, compile_blueprint, now_iso
from .resources import bulk
from ..ir.bundle import Bundle, HistoryEntry, atomic_write, history_data, load_bundle, save_bundle
from ..ir.plan_integrity import PlanIntegrityError, check_seal, load_plan_json
from ..ir.schema import (Blueprint, Invariant, Plan, Report, Rules, VersionEntry, from_dict, pretty_json,
                         to_jsonable)
from ..limits import Limits
from ..mapping.normalize import norm_key
from ..planner.plan import build_plan
from ..verify.diff import diff_workbooks
from ..verify.verifier import verify as _verify
from ..writer.recreate import RecreateResult, ReviewRequiredError, execute
from .trace import emit

ALLOWED = {"expansion": {"none", "proposed", "authorized"}, "absence": {"flag", "zero", "remove", "carryforward"},
           "historical": {"rollforward", "retain", "clear"}, "null_policy": {"flag", "zero", "default"},
           "duplicates": {"conflict", "sum"}, "source": {"none"}, "empty": {"allowed"},
           "date_order": {"dmy", "mdy"}}


# --- learn ---------------------------------------------------------------------------------------
@bulk
def learn(reference: str | Path, *, examples: list[str] | None = None, policy: str = "strict",
          rules: dict | Rules | None = None, out: str | Path | None = None, limits: Limits | None = None) -> Bundle:
    if policy not in ("strict", "lenient"):
        raise InvalidInputError("policy must be 'strict' or 'lenient'")
    _not_an_input(out, [reference, *(examples or []), rules])
    r = _rules(rules) if rules is not None else None
    bp, raw = compile_blueprint(reference, policy=policy, examples=examples, rules=r, limits=limits)
    bundle = Bundle(bp, raw, Path(reference).name)
    if r is not None:
        validate_rules(bp, r)
    _save(bundle, out)
    emit("learn", {"blueprint_id": bp.blueprint_id, "regions": len(bp.regions), "cells": len(bp.cells)})
    return bundle


def _not_an_input(out, inputs) -> None:
    """Refuse an output path that names one of the call's own input files (it would be replaced)."""
    if not out:
        return
    target = Path(out).resolve()
    for i in inputs:
        if isinstance(i, (str, Path)) and Path(i).resolve() == target:
            raise OutputExistsError(f"refusing to write over the input {str(i)!r}")


def _bundle(obj) -> tuple[Bundle, str]:
    if isinstance(obj, Bundle):
        return obj, getattr(obj, "path", "")
    if isinstance(obj, (str, Path)):
        b = load_bundle(obj)
        b.path = str(obj)  # type: ignore[attr-defined]
        return b, str(obj)
    raise InvalidInputError("expected a blueprint bundle or a path to a .ixl file")


@bulk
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


@bulk
def explain_cell(blueprint, ref: str) -> dict:
    """Advanced inspection: role, evidence, region, dependencies of one cell ("Sheet!A1")."""
    if "!" not in ref:
        raise InvalidInputError(f"cell must be given with its sheet, e.g. 'TB!C5'; got {ref!r}")
    b, _ = _bundle(blueprint)
    sheet, a1 = ref.rsplit("!", 1)
    for c in b.blueprint.cells:
        if c.sheet == sheet and c.ref == a1.upper():
            return to_jsonable(c)
    raise InvalidInputError(f"{ref} is not a relevant cell in this blueprint")


# --- plan ------------------------------------------------------------------------------------------
def _as_list(data) -> list:
    if isinstance(data, (str, Path, dict, Table)):
        return [data]
    return list(data)


def _load_history(history, limits, period) -> dict[str, list[Table]]:
    out: dict[str, list[Table]] = {}
    current = re.fullmatch(r"(?:FY)?(\d{4})", str(period or "").strip(), re.I)
    for year, srcs in (history or {}).items():
        y = str(year)
        if not y.isdigit():
            raise InvalidInputError(f"history period {year!r} must be a year such as 2026")
        if current and int(y) >= int(current.group(1)):
            raise InvalidInputError(f"history period {y} is not earlier than the plan period {period}: history "
                                    "supplies earlier periods only")
        tabs = load_tables([str(d) if isinstance(d, Path) else d for d in _as_list(srcs)], limits=limits)
        for t in tabs:
            if "@FY" not in t.name:
                t.name = f"{t.name}@FY{y}"
        out[y] = tabs
    return out


@bulk
def plan(blueprint, data, *, period: str | int | None = None, policy: str | None = None,
         out: str | Path | None = None, options: dict | None = None, limits: Limits | None = None,
         history: dict | None = None) -> Plan:
    """``history`` supplies data for earlier periods, e.g. ``{"2026": ["tb_2026.csv"]}``. Comparative columns
    are filled only from data for the period they are labelled with."""
    _not_an_input(out, [blueprint, *_as_list(data),
                        *(f for srcs in (history or {}).values() for f in _as_list(srcs))])
    b, path = _bundle(blueprint)
    tables = load_tables([str(d) if isinstance(d, Path) else d for d in _as_list(data)], limits=limits)
    hist = _load_history(history, limits, period)
    p = build_plan(b, tables, bundle_path=path, period=str(period) if period is not None else None,
                   policy=policy, options=options, history=hist)
    p._bundle, p._tables, p._history = b, tables, hist  # type: ignore[attr-defined]
    if out:
        atomic_write(Path(out), pretty_json(p).encode("utf-8"))
    emit("plan", {"plan_id": p.plan_id, "status": p.status, "ops": len(p.operations),
                  "exceptions": len(p.exceptions)})
    return p


def load_plan(path: str | Path) -> Plan:
    """Load a serialised plan: strict schema validation plus seal check (any modification is rejected)."""
    return load_plan_json(path)


def new_file(path: str | Path) -> None:
    """The CLI and MCP never replace an existing file a caller names as an output."""
    if Path(path).exists():
        raise OutputExistsError(f"{path} already exists; choose a new name")


def _contained(path: str | Path, workspace: str | Path | None, what: str) -> Path:
    """``path`` resolved inside ``workspace`` (relative paths against it); refused when it lies outside."""
    p = Path(path)
    if workspace is None:
        return p
    root = Path(workspace).resolve()
    rp = (root / p).resolve() if not p.is_absolute() else p.resolve()
    if rp != root and root not in rp.parents:
        raise PlanIntegrityError(f"{what} {str(path)!r} is outside the workspace")
    return rp


def _plan_and_bundle(p, workspace=None) -> tuple[Plan, Bundle, str]:
    if isinstance(p, (str, Path)):
        p = load_plan(_contained(p, workspace, "plan"))
    elif isinstance(p, Plan):
        check_seal(p)
    else:
        raise InvalidInputError("expected a Plan or a path to a plan JSON file")
    b = getattr(p, "_bundle", None)
    path = p.blueprint_path
    # paths inside the plan are opened as written (relative to the current directory) by every later step,
    # so that is the file that must lie inside the workspace
    if path:
        _contained(Path(path).absolute(), workspace, "blueprint referenced by the plan")
    for inp in p.inputs:
        if inp.get("source") and inp["source"] != "<python>":
            _contained(Path(inp["source"]).absolute(), workspace, "data source referenced by the plan")
    if b is None:
        if not path:
            raise InvalidInputError("plan does not reference a saved blueprint bundle")
        b = load_bundle(path)
    return p, b, path


def _plan_files(plan_obj, p: Plan, b: Bundle, workspace) -> list:
    """Every file a plan run reads: the plan, its bundle and its data sources."""
    files = [p.blueprint_path, getattr(b, "path", None)] + [i.get("source") for i in p.inputs]
    if isinstance(plan_obj, (str, Path)):
        files.append(_contained(plan_obj, workspace, "plan"))
    return [f for f in files if f and f != "<python>"]


def _reload_inputs(p: Plan) -> tuple[list[Table], dict[str, list[Table]]]:
    """Re-read every input named by the plan from disk, in the original order, and check its hash."""
    cur_srcs, hist_srcs = [], {}
    for inp in p.inputs:
        src = inp.get("source")
        if not src or src == "<python>":
            raise PlanIntegrityError("this plan was built from in-memory records and cannot be re-derived from disk; "
                                     "execute the Plan object returned by ironxl.plan()")
        role = inp.get("role", "current")
        bucket = cur_srcs if role == "current" else hist_srcs.setdefault(role.split(":", 1)[1], [])
        if src not in bucket:
            bucket.append(src)
    tables = load_tables(cur_srcs)
    hist = _load_history(hist_srcs, None, (p.params or {}).get("period"))
    return tables, hist


def _revalidate(p: Plan, b: Bundle, path: str) -> None:
    """Re-derive the plan from the bundle and hashed inputs; execution requires the identical seal."""
    tables = getattr(p, "_tables", None)
    hist = getattr(p, "_history", None)
    if tables is None:
        tables, hist = _reload_inputs(p)
    by_name = {t.name: t for t in list(tables) + [t for ts in (hist or {}).values() for t in ts]}
    for inp in p.inputs:
        t = by_name.get(inp["name"])
        if t is None:
            raise PreconditionError(f"input table {inp['name']!r} named by the plan is no longer present")
        if t.sha256 != inp.get("sha256"):
            raise PreconditionError(f"input {inp.get('source')} changed since the plan was made")
    params = p.params or {}
    again = build_plan(b, list(tables), bundle_path=path, period=params.get("period"), policy=params.get("policy"),
                       options=params.get("options") or {}, history=hist or {},
                       refusals=[e.message.removeprefix("the writer refuses: ") for e in p.exceptions
                                 if e.kind == "writer_refusal"])
    if again.content_sha256 != p.content_sha256:
        raise PlanIntegrityError("the plan does not match what the planner derives now from the same blueprint, "
                                 "inputs and policies; re-run `ironxl plan`",
                                 details={"plan": p.plan_id, "derived": again.plan_id})


def _in_memory(p: Plan) -> dict:
    tabs = list(getattr(p, "_tables", None) or []) + [t for ts in (getattr(p, "_history", None) or {}).values()
                                                       for t in ts]
    return {t.name: t for t in tabs}


# --- recreate / verify -------------------------------------------------------------------------------
@bulk
def recreate(plan_obj, output: str | Path, *, allow_partial: bool = False, overwrite: bool = False,
             workspace: str | Path | None = None, report_out: str | Path | None = None,
             backends: list[str] | None = None) -> RecreateResult:
    """Execute a plan, verify the result, and only then publish it at ``output``.

    The workbook is written to a private staging file next to ``output`` and verified there. A verified
    result is atomically renamed into place. A review result is published only with ``allow_partial``
    (and is never certified). A failed result is moved to ``.ironxl-quarantine/`` and raises."""
    p, b, path = _plan_and_bundle(plan_obj, workspace)
    out = _contained(output, workspace, "output")
    report_path = _contained(report_out, workspace, "report") if report_out else Path(str(out) + ".report.json")
    if not overwrite:                   # with overwrite, this run's report replaces the earlier run's
        new_file(report_path)
    if out.exists() and not overwrite:
        raise OutputExistsError(f"{out} already exists (pass overwrite to replace it)")
    inputs = _plan_files(plan_obj, p, b, workspace)
    _not_an_input(out, inputs)
    _not_an_input(report_path, inputs + [out])
    _revalidate(p, b, path)
    run_id = "run-" + uuid.uuid4().hex[:12]
    staging = out.parent / f".{out.name}.{run_id}.staging.xlsx"
    try:
        from ..verify import backends as B
        excel = B.excel_enabled() if backends is None else "excel" in backends
        res = execute(p, b, staging, bundle_path=path or None, allow_partial=allow_partial, overwrite=True,
                      excel=excel)
        res.run_id = run_id
        rep = _verify(staging, p, b, run_id=run_id, backends=backends, in_memory=_in_memory(p))
    except BaseException:
        staging.unlink(missing_ok=True)
        raise
    rep.output_path = str(out)
    if rep.status == "verified" or (rep.status == "review_required" and allow_partial):
        os.replace(staging, out)
        res.output_path = str(out)
        atomic_write(report_path, pretty_json(rep).encode("utf-8"))
    else:
        qdir = out.parent / ".ironxl-quarantine"
        qdir.mkdir(exist_ok=True)
        qpath = qdir / f"{out.stem}.{run_id}{out.suffix or '.xlsx'}"
        os.replace(staging, qpath)
        rep.output_path = str(qpath)
        atomic_write(qdir / f"{out.stem}.{run_id}.report.json", pretty_json(rep).encode("utf-8"))
        emit("recreate", {"run_id": run_id, "plan_id": p.plan_id, "status": rep.status, "promoted": False})
        err = VerificationError if rep.status == "failed" else ReviewRequiredError
        raise err(f"output not published: verification {rep.status}; quarantined at {qpath}",
                  details={"report": to_jsonable(rep), "quarantine": str(qpath)})
    res._plan, res._bundle, res.report = p, b, rep  # type: ignore[attr-defined]
    emit("recreate", {"run_id": run_id, "plan_id": p.plan_id, "partial": res.partial, "status": rep.status})
    return res


@bulk
def verify(result, *, blueprint=None, plan=None, report_out: str | Path | None = None,
           workspace: str | Path | None = None, backends: list[str] | None = None) -> Report:
    if isinstance(result, RecreateResult):
        out = result.output_path
        p = plan or getattr(result, "_plan", None)
        b = getattr(result, "_bundle", None)
        run_id = result.run_id
    else:
        out, p, b, run_id = str(_contained(result, workspace, "output")), plan, None, None
    if p is None:
        raise InvalidInputError("verify needs the plan that produced the output")
    plan_obj = p
    p, pb, path = _plan_and_bundle(p, workspace)
    if getattr(p, "_tables", None) is None:     # the seal is an unkeyed hash: re-derive the plan, as recreate does
        _revalidate(p, pb, path)
    report_path = _contained(report_out, workspace, "report") if report_out else None
    if report_path:
        new_file(report_path)
    _not_an_input(report_path, _plan_files(plan_obj, p, pb, workspace) + [out] +
                  ([blueprint] if isinstance(blueprint, (str, Path)) else []))
    if blueprint is not None:
        b, _ = _bundle(blueprint)
    b = b or pb
    rep = _verify(out, p, b, run_id=run_id, backends=backends, in_memory=_in_memory(p))
    if report_path:
        atomic_write(report_path, pretty_json(rep).encode("utf-8"))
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

    def bad(where, kind, v):
        if not (isinstance(v, str) and v in ALLOWED[kind]):
            problems.append(f"{where}: {v!r} not in {sorted(ALLOWED[kind])}")

    ignored_keys = {norm_key(k) for k in rules.ignore_keys if isinstance(k, str)} - {None}
    for scope, m in rules.aliases.items():
        if scope != "*" and scope not in ids:
            problems.append(f"aliases: unknown region {scope}")
        both = sorted(k for pair in (m.items() if isinstance(m, dict) else ()) for k in pair
                      if isinstance(k, str) and norm_key(k) in ignored_keys)
        if both:
            problems.append(f"aliases.{scope}: {both} also in ignore_keys (a key is either matched or ignored)")
    for rid, pol in rules.region_policies.items():
        if rid not in ids or not isinstance(pol, dict):
            problems.append(f"region_policies: unknown region {rid}" if rid not in ids else
                            f"region_policies.{rid}: expected an object")
            continue
        for k, v in pol.items():
            if k in ALLOWED:
                bad(f"region_policies.{rid}.{k}", k, v)
            elif k == "reclassify":
                if not (isinstance(v, dict) and all(isinstance(g, str) and g.strip() for g in v.values())):
                    problems.append(f"region_policies.{rid}.reclassify: expected {{record key: new category}}")
            elif k == "sections":
                if not (isinstance(v, dict) and all(isinstance(g, str) and g in ids for g in v.values())):
                    problems.append(f"region_policies.{rid}.sections: expected {{record key: section region id}}")
            elif k == "fields" and isinstance(v, dict):
                fids = {f.id for f in ids[rid].fields}
                for fid, fp in v.items():
                    if fid not in fids or not isinstance(fp, dict):
                        problems.append(f"region_policies.{rid}.fields: unknown field or not an object: {fid}")
                    elif "null_policy" in fp:
                        bad(f"region_policies.{rid}.fields.{fid}.null_policy", "null_policy", fp["null_policy"])
            else:
                problems.append(f"region_policies.{rid}: unknown policy {k!r}")
    def fields_of(rid):
        reg = ids[rid]
        return {f.id for f in reg.fields} | {"key"} | ({reg.group_field} if reg.group_field else set())

    for rid, t in rules.table_bindings.items():
        if rid not in ids or not isinstance(t, str):
            problems.append(f"table_bindings: unknown region {rid}" if rid not in ids else
                            f"table_bindings.{rid}: expected a table name")
    for rid, fl in rules.key_fields.items():
        if rid not in ids or not isinstance(fl, list) or not all(isinstance(f, str) for f in fl) \
                or set(fl) - fields_of(rid):
            problems.append(f"key_fields: unknown region {rid}" if rid not in ids else
                            f"key_fields.{rid}: expected a list of the region's field ids")
    cells = {f"{c.sheet}!{c.ref}" for c in bp.cells} if rules.role_overrides else set()
    for cell, role in rules.role_overrides.items():
        if cell not in cells:
            problems.append(f"role_overrides: {cell} is not a cell of this blueprint (write it as Sheet!A1)")
        elif role not in ("assumption", "period_date"):
            problems.append(f"role_overrides.{cell}: {role!r} not in ['assumption', 'period_date']")
    for rid, fb in rules.field_bindings.items():
        if rid not in ids or not isinstance(fb, dict):
            problems.append(f"field_bindings: unknown region {rid}" if rid not in ids else
                            f"field_bindings.{rid}: expected {{field id: source column}}")
            continue
        for fid in set(fb) - fields_of(rid):
            problems.append(f"field_bindings.{rid}: unknown field {fid}")
        ign = rules.ignore_columns            # the region's own table when it is bound to one, else any table
        tables = ["*", rules.table_bindings[rid]] if rid in rules.table_bindings else list(ign)
        ignored = {c for t in tables if isinstance(t, str) and isinstance(ign.get(t), list) for c in ign[t]}
        seen: dict = {}
        for fid, col in fb.items():
            if not isinstance(col, str):
                problems.append(f"field_bindings.{rid}.{fid}: expected a source column name")
            elif col in seen:
                problems.append(f"field_bindings.{rid}: column {col!r} bound to both {seen[col]} and {fid} "
                                "(a source column feeds one field)")
            elif col in ignored:
                problems.append(f"field_bindings.{rid}.{fid}: column {col!r} is also in ignore_columns (if that "
                                "is another table's column, name the region's table in table_bindings)")
            else:
                seen[col] = fid
    for t, cols in rules.ignore_columns.items():
        if not (isinstance(cols, list) and all(isinstance(c, str) for c in cols)):
            problems.append(f"ignore_columns.{t}: expected a list of column names")
    for key, pol in rules.historical.items():
        rid, _, fid = key.partition(":")
        if rid not in ids or fid not in {f.id for f in ids[rid].fields if f.role == "historical"}:
            problems.append(f"historical: {key} is not <region id>:<historical field id>" if rid in ids else
                            f"historical: unknown region in {key}")
        bad(f"historical.{key}.policy", "historical", pol.get("policy") if isinstance(pol, dict) else None)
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
    for table, cols in new.ignore_columns.items():
        out.ignore_columns[table] = sorted(set(out.ignore_columns.get(table, [])) | set(cols))
    out.key_fields.update(new.key_fields)
    return out


def _save(bundle: Bundle, target) -> None:
    """Write the bundle to ``target`` (if any) and remember where it lives."""
    if target:
        save_bundle(bundle, target)
        bundle.path = str(target)  # type: ignore[attr-defined]


@bulk
def amend(blueprint, rules, *, out: str | Path | None = None, note: str = "rules amended") -> Bundle:
    """Fold approved corrections into a *new* blueprint version (old versions kept for rollback)."""
    b, path = _bundle(blueprint)
    bp = b.blueprint
    new_rules = _rules(rules)
    validate_rules(bp, new_rules)
    merged = _merge_rules(bp.rules, new_rules)
    validate_rules(bp, merged)          # as merged: a contradiction with a rule approved earlier is refused too
    history = dict(b.history)
    # snapshot of the version being replaced: a bundle this call loaded is unmodified, so its stored document
    # is exactly that version; a caller's Bundle object may have been changed in memory, so it is serialised
    owned = not isinstance(blueprint, Bundle)
    history[bp.version] = b.stored if owned and b.stored is not None else HistoryEntry.of(bp)
    # a blueprint this call loaded itself is not shared with anyone: amend it in place instead of holding two
    # full copies (a million-cell blueprint is gigabytes); a caller's Bundle object is never modified
    nb = bp if owned else copy.deepcopy(bp)
    nb.rules = merged
    apply_rules(nb)
    nb.parent_version, nb.version = bp.version, bp.version + 1
    nb.created = now_iso()
    nb.semantic_hash = nb.compute_semantic_hash()
    nb.history = list(bp.history) + [VersionEntry(nb.version, nb.semantic_hash, note, nb.created)]
    bundle = Bundle(nb, b.reference, b.reference_name, history)
    _save(bundle, out or path)
    emit("amend", {"blueprint_id": nb.blueprint_id, "version": nb.version})
    return bundle


@bulk
def rollback(blueprint, version: int, *, out: str | Path | None = None) -> Bundle:
    b, path = _bundle(blueprint)
    if version not in b.history:
        raise InvalidInputError(f"version {version} not in bundle history {sorted(b.history)}")
    old = from_dict(Blueprint, history_data(b.history[version]))
    history = dict(b.history)
    history[b.blueprint.version] = (b.stored if not isinstance(blueprint, Bundle) and b.stored is not None
                                    else HistoryEntry.of(b.blueprint))
    old.parent_version, old.version = b.blueprint.version, b.blueprint.version + 1
    old.created = now_iso()
    old.history = list(b.blueprint.history) + [VersionEntry(old.version, old.semantic_hash,
                                                            f"rollback to v{version}", old.created)]
    bundle = Bundle(old, b.reference, b.reference_name, history)
    _save(bundle, out or path)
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
