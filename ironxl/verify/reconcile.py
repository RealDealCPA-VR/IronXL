"""Independent source-to-output reconciliation.

For every bound records region the verifier re-reads the source files itself (``verify.sources``), locates
each source record's row in the *output workbook* by reading its identity cells (not by trusting the plan's
row numbers), and checks every bound field value. In the other direction, every input cell of the region in
the output must be explained by a source record or by an approved policy: a value that matches no source
record is stale prior-period data and fails verification.

Outcome per value: consumed (landed exactly), excluded (approved ignore rule / empty column), or unresolved
(quarantined, conflicting, unbound) - unresolved values make the run ``review_required``; a value the plan
claims was consumed but that is not in the output makes it ``failed``.
"""
from __future__ import annotations

import json
import re
from collections import defaultdict
from decimal import Decimal

from ..ir.schema import Check
from .sources import file_sha256, key_text, read_source, to_decimal


def _cell_decimal(ci) -> Decimal | None:
    if ci is None or ci.kind != "n" or ci.value is None or isinstance(ci.value, bool):
        return None
    return Decimal(repr(ci.value)) if isinstance(ci.value, float) else Decimal(ci.value)


def _blank(ci) -> bool:
    return ci is None or ci.kind == "blank" or (ci.kind == "s" and str(ci.value or "").strip() == "")


def load_inputs(plan, in_memory: dict | None) -> tuple[dict, list[str], list[str]]:
    """plan table name -> [(line, record)], problems, unresolved."""
    tables, problems, unresolved = {}, [], []
    cache = {}
    for inp in plan.inputs:
        name, src = inp["name"], inp.get("source")
        if not src or src == "<python>":
            t = (in_memory or {}).get(name)
            if t is None:
                unresolved.append(f"{name}: in-memory records cannot be re-read independently")
                continue
            data = json.dumps([r for r in t.rows], sort_keys=True, default=str).encode()
            import hashlib
            if hashlib.sha256(data).hexdigest() != inp["sha256"]:
                problems.append(f"{name}: in-memory records differ from those planned")
            tables[name] = list(zip(t.lines, t.rows))
            continue
        try:
            if src not in cache:
                if file_sha256(src) != inp["sha256"]:
                    problems.append(f"{name}: source file {src} changed after planning")
                cache[src] = read_source(src)
        except (OSError, ValueError, KeyError) as exc:
            problems.append(f"{name}: cannot re-read {src}: {exc}")
            continue
        base = re.sub(r"#\d+$", "", name.split("@FY")[0])
        recs = cache[src].get(base)
        if recs is None:
            problems.append(f"{name}: table not found when re-reading {src}")
            continue
        if len(recs) != inp.get("rows"):
            problems.append(f"{name}: {len(recs)} records re-read, plan says {inp.get('rows')}")
        tables[name] = recs
    return tables, problems, unresolved


def reconcile(plan, bundle, out_model, ref_model, final_rows, in_memory=None) -> tuple[Check, dict]:
    """``final_rows(region) -> list[int]``: output rows of a region (mapped reference rows + inserted rows)."""
    bp = bundle.blueprint
    regs = {r.id: r for r in bp.regions}
    tables, problems, unresolved = load_inputs(plan, in_memory)
    ledger = {(e.table, e.line): e for e in plan.ledger}
    roles = {i["name"]: i.get("role", "current") for i in plan.inputs}
    stats = defaultdict(int)
    for name, recs in tables.items():
        for line, _rec in recs:
            if (name, line) not in ledger:
                problems.append(f"{name}:{line} is not accounted for in the plan ledger")
    ignore_keys = {key_text(k) for k in bp.rules.ignore_keys}
    bound_regions = set()
    for b in plan.bindings:
        if roles.get(b.table, "current") != "current" or b.table not in tables:
            continue
        reg = regs.get(b.region_id)
        if reg is None:
            problems.append(f"binding to unknown region {b.region_id}")
            continue
        bound_regions.add(reg.id)
        _reconcile_region(bp, reg, b, tables[b.table], ledger, out_model, ref_model, final_rows(reg),
                          ignore_keys, problems, unresolved, stats)
    # bindable regions with no source: every input cell must be blank or an approved policy value
    for reg in bp.regions:
        if reg.kind != "records" or reg.id in bound_regions or not any(f.role == "input" for f in reg.fields):
            continue
        for row in final_rows(reg):
            for f in reg.fields:
                if f.role == "input":
                    _explain_unsourced(reg, f, row, out_model, ref_model, problems, stats, final_rows)
    # columns: every non-empty source column is used, or excluded by an approved rule
    used = defaultdict(set)
    for b in plan.bindings:
        used[b.table] |= {b.key_column, b.group_column, *b.key_columns.values(), *b.field_map.values()}
    for name, recs in tables.items():
        base = name.split("@FY")[0]
        excluded = set(bp.rules.ignore_columns.get("*", [])) | set(bp.rules.ignore_columns.get(base, [])) | \
            set(bp.rules.ignore_columns.get(name, []))
        cols = []
        for _l, rec in recs:
            for c in rec:
                if c not in cols:
                    cols.append(c)
        for c in cols:
            n = sum(1 for _l, rec in recs if rec.get(c) not in (None, ""))
            if not n or c in used[name] or c in excluded:
                stats["excluded_values" if c in excluded else "values_in_used_columns"] += n
                continue
            if name in {b.table for b in plan.bindings}:
                unresolved.append(f"{name}: column '{c}' ({n} values) was not consumed")
            stats["unresolved_values"] += n
    if plan.status == "ready" and unresolved:
        problems.append(f"plan is marked ready but {len(unresolved)} source items are unresolved")
    status = "fail" if problems else ("warn" if unresolved else "pass")
    detail = (f"{stats['records']} source records re-read independently; {stats['values_ok']} values landed "
              f"exactly; {stats['policy_cells']} cells explained by approved policies; "
              f"{stats['blank_unknown']} unknown cells left blank")
    if unresolved:
        detail += f"; {len(unresolved)} unresolved"
    if problems:
        detail += f"; {len(problems)} PROBLEMS"
    return Check("source_reconciliation", "Independent source-to-output reconciliation", status, detail,
                 (problems + unresolved)[:60]), dict(stats)


def _aliases(bp, reg) -> dict:
    out = {}
    for scope in ("*", reg.id):
        for k, v in bp.rules.aliases.get(scope, {}).items():
            out[key_text(k)] = key_text(v)
    return out


def _out_identity(reg, ident, row, out_model) -> str | None:
    parts = []
    for fid in ident:
        f = next((x for x in reg.fields if x.id == fid), None)
        col = reg.key_col if fid == "key" else (f.col if f else None)
        ci = out_model.get(reg.sheet, row, col) if col else None
        parts.append(key_text(None if ci is None else ci.value))
    return None if any(p is None for p in parts) else " | ".join(parts)


def _reconcile_region(bp, reg, b, recs, ledger, out_model, ref_model, rows, ignore_keys, problems, unresolved,
                      stats) -> None:
    ident = b.identity or ["key"]
    kcols = dict(b.key_columns) or {"key": b.key_column}
    aliases = _aliases(bp, reg)
    index: dict[str, list[int]] = defaultdict(list)
    for row in rows:
        k = _out_identity(reg, ident, row, out_model)
        if k is not None:
            index[k].append(row)
    fields = {f.id: f for f in reg.fields}
    consumed_rows: dict[int, list] = defaultdict(list)
    for line, rec in recs:
        stats["records"] += 1
        le = ledger.get((b.table, line))
        parts = [key_text(rec.get(kcols.get(fid))) if kcols.get(fid) else None for fid in ident]
        k = None if any(p is None for p in parts) else " | ".join(parts)
        if k is not None and k not in index and "key" in ident:
            i = ident.index("key")
            if aliases.get(parts[i]):
                alt = list(parts)
                alt[i] = aliases[parts[i]]
                if " | ".join(alt) in index:
                    k = " | ".join(alt)
        status = le.status if le else "missing"
        where = f"{b.table}:{line}"
        if status in ("mapped", "aggregated", "new"):
            hits = index.get(k or "", [])
            if len(hits) != 1:
                problems.append(f"{where} ({rec.get(b.key_column)!r}) is recorded as {status} but "
                                f"{'no' if not hits else len(hits)} output row(s) carry its identity")
                continue
            consumed_rows[hits[0]].append((line, rec, status))
        elif status == "ignored":
            if key_text(rec.get(b.key_column)) not in ignore_keys:
                problems.append(f"{where} ignored without an approved ignore rule")
        else:
            unresolved.append(f"{where} ({rec.get(b.key_column)!r}) {status}: {le.note if le else 'not in ledger'}")
    pol = bp.rules.region_policies.get(reg.id, {})
    for row, items in consumed_rows.items():
        if len(items) > 1 and not all(st == "aggregated" for _l, _r, st in items):
            problems.append(f"{reg.sheet} row {row}: {len(items)} records land on one row without an approved "
                            "aggregation rule")
            continue
        for fid, col in b.field_map.items():
            f = fields.get(fid)
            if f is None:
                problems.append(f"binding field {fid} not in region {reg.id}")
                continue
            vals = []
            bad = False
            for _l, rec, _st in items:
                v, ok = to_decimal(rec.get(col))
                if not ok:
                    bad = True
                vals.append(v)
            ci = out_model.get(reg.sheet, row, f.col)
            loc = f"{reg.sheet}!{_a1(row, f.col)}"
            if bad or (len(vals) > 1 and any(v is None for v in vals)):
                if not _blank(ci):
                    problems.append(f"{loc}: holds {ci.value!r} although its source value is invalid/incomplete")
                else:
                    stats["blank_unknown"] += 1
                continue
            if all(v is None for v in vals):
                npol = (pol.get("fields", {}).get(fid, {}) or {}).get("null_policy") or f.null_policy
                if npol == "zero":
                    want = Decimal(0)
                elif npol == "default" and f.default is not None:
                    want = Decimal(str(f.default))
                else:
                    if not _blank(ci):
                        problems.append(f"{loc}: source value is null but the cell holds {ci.value!r}")
                    else:
                        stats["blank_unknown"] += 1
                    continue
            else:
                want = sum(vals, Decimal(0))
            got = _cell_decimal(ci)
            if got is None or got != want:
                problems.append(f"{loc}: output {None if ci is None else ci.value!r} != source {want}")
            else:
                stats["values_ok"] += len(items)
    for row in rows:
        for f in reg.fields:
            if f.role == "input" and (row not in consumed_rows or f.id not in b.field_map):
                _explain_unsourced(reg, f, row, out_model, ref_model, problems, stats, None,
                                   policy_ok=f.id in b.field_map)


def _explain_unsourced(reg, f, row, out_model, ref_model, problems, stats, _final_rows, policy_ok=False) -> None:
    """A region input cell with no source record must be blank, or an approved zero / carried-forward value.
    Absence policies apply only where a bound source genuinely lacks the record (``policy_ok``)."""
    ci = out_model.get(reg.sheet, row, f.col)
    loc = f"{reg.sheet}!{_a1(row, f.col)}"
    if _blank(ci):
        stats["blank_unknown"] += 1
        return
    got = _cell_decimal(ci)
    if not policy_ok:
        problems.append(f"{loc}: holds {ci.value!r} but no bound source column supplies it")
        return
    if reg.absence == "zero" and got == 0:
        stats["policy_cells"] += 1
        return
    if reg.absence == "carryforward" and got is not None:
        stats["policy_cells"] += 1      # value equality with the reference is checked by cell parity
        return
    problems.append(f"{loc}: holds {ci.value!r} but no source record supplies it (stale prior-period data?)")


def _a1(row: int, col: int) -> str:
    s, n = "", col
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return f"{s}{row}"


__all__ = ["reconcile", "load_inputs"]
