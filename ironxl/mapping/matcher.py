"""Deterministic, constrained mapping of new data onto blueprint regions.

Evidence precedence: approved rule (binding/alias) > exact normalised key > corroborated structure >
fuzzy candidate. Fuzzy candidates are *never* auto-accepted: they become review proposals.

Binding is a *global* constrained assignment, not a greedy walk:

* tables -> regions: score matrix by key-value overlap, solved as an optimal assignment; a region whose
  runner-up table scores within ``margin`` of the winner is **ambiguous** and is not bound automatically.
* source columns -> fields: candidates must be semantically compatible (data type, currency, scale, period);
  header evidence is scored, the assignment is solved optimally, and competing equally plausible columns
  make the binding ambiguous (review). There is no "last remaining numeric column" fallback: a column is
  never bound merely because it is the only one left.
* identity: records are matched on a (possibly composite) key. Region rows whose identity collides are
  never silently overwritten; they are reported and cannot receive values until resolved.
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from decimal import Decimal
from difflib import SequenceMatcher
from functools import lru_cache
from pathlib import Path

from ..adapters.data import Table
from ..ir.schema import Binding, Blueprint, LedgerEntry, PlanException, Region, RegionRow
from .normalize import header_similarity, is_numeric_column, norm_key, parse_number

FUZZY_PROPOSAL = 0.78
MIN_TABLE_OVERLAP = 0.25


@lru_cache(maxsize=1)
def calibration() -> dict:
    """Auto-accept threshold and ambiguity margin, calibrated on held-out benchmark data
    (``benchmarks/calibrate.py`` writes ``calibration.json``; defaults are conservative)."""
    p = Path(__file__).with_name("calibration.json")
    # compiled-in values = the last calibration, so a missing file can never make matching less safe
    base = {"auto_accept": 0.85, "margin": 0.2, "table_margin": 0.15, "source": "compiled-in (calibrated)"}
    if p.exists():
        try:
            loaded = json.loads(p.read_text(encoding="utf-8"))
            # a calibration file may only tighten the compiled-in safety floor, never loosen it
            base["auto_accept"] = max(base["auto_accept"], float(loaded.get("auto_accept", 0)))
            base["margin"] = max(base["margin"], float(loaded.get("margin", 0)))
            base["table_margin"] = max(base["table_margin"], float(loaded.get("table_margin", 0)))
            base["source"] = loaded.get("source", base["source"])
        except (OSError, ValueError):
            pass
    return base


@dataclass
class RecordMatch:
    table: str
    line: int
    raw_key: object
    key: str | None                  # normalised identity (composite keys joined with " | ")
    status: str = "unmatched"       # mapped | new | quarantined | conflict | aggregated | ignored
    target: RegionRow | None = None
    via: str | None = None
    group: str | None = None
    values: dict[str, Decimal | None] = field(default_factory=dict)
    value_status: dict[str, str] = field(default_factory=dict)
    raw_values: dict[str, object] = field(default_factory=dict)
    note: str = ""


@dataclass
class RegionMapping:
    region: Region
    binding: Binding | None
    matches: list[RecordMatch] = field(default_factory=list)
    absent: list[RegionRow] = field(default_factory=list)
    conflicted: list[RegionRow] = field(default_factory=list)
    unbound_fields: list[str] = field(default_factory=list)
    unaddressable: list[RegionRow] = field(default_factory=list)


def _bindable_regions(bp: Blueprint) -> list[Region]:
    return [r for r in bp.regions if r.kind == "records" and any(f.role == "input" for f in r.fields)]


def _aliases(bp: Blueprint, region: Region) -> dict[str, str]:
    out = {}
    for scope in ("*", region.id):
        for src, dst in bp.rules.aliases.get(scope, {}).items():
            out[norm_key(src)] = norm_key(dst)
    return out


# --- optimal assignment (Hungarian / Kuhn-Munkres, maximising) -------------------------------------
def assign(scores: list[list[float]]) -> list[int | None]:
    """Row -> column maximising total score; ``-inf`` marks forbidden pairs. Returns None for unassigned rows."""
    n = len(scores)
    if n == 0:
        return []
    m = len(scores[0]) if scores[0] else 0
    if m == 0:
        return [None] * n
    # columns m..m+n-1 are "unassigned" dummies (score 0): leaving a row unbound is always allowed, so
    # forbidden pairs are never forced and the optimum maximises total score, not cardinality
    size = n + m
    big = 1e12
    cost = [[0.0] * size for _ in range(size)]
    for i in range(n):
        for j in range(m):
            s = scores[i][j]
            cost[i][j] = big if s is None or s == float("-inf") else -s
    u = [0.0] * (size + 1)
    v = [0.0] * (size + 1)
    p = [0] * (size + 1)
    way = [0] * (size + 1)
    for i in range(1, size + 1):
        p[0] = i
        j0 = 0
        minv = [float("inf")] * (size + 1)
        used = [False] * (size + 1)
        while True:
            used[j0] = True
            i0, delta, j1 = p[j0], float("inf"), 0
            for j in range(1, size + 1):
                if not used[j]:
                    cur = cost[i0 - 1][j - 1] - u[i0] - v[j]
                    if cur < minv[j]:
                        minv[j], way[j] = cur, j0
                    if minv[j] < delta:
                        delta, j1 = minv[j], j
            for j in range(size + 1):
                if used[j]:
                    u[p[j]] += delta
                    v[j] -= delta
                else:
                    minv[j] -= delta
            j0 = j1
            if p[j0] == 0:
                break
        while True:
            j1 = way[j0]
            p[j0] = p[j1]
            j0 = j1
            if j0 == 0:
                break
    out: list[int | None] = [None] * n
    for j in range(1, size + 1):
        i = p[j] - 1
        if 0 <= i < n and j - 1 < m and cost[i][j - 1] < big:
            out[i] = j - 1
    return out


# --- semantic compatibility --------------------------------------------------------------------------
_CUR = {"usd": "USD", "$": "USD", "us$": "USD", "eur": "EUR", "€": "EUR", "gbp": "GBP", "£": "GBP",
        "jpy": "JPY", "¥": "JPY", "cad": "CAD", "aud": "AUD", "chf": "CHF", "inr": "INR", "mxn": "MXN"}
_YEAR = re.compile(r"(?<!\d)(19\d{2}|20\d{2})(?!\d)")


def _currency(text: str | None) -> str | None:
    if not text:
        return None
    t = str(text).lower()
    for sym in ("€", "£", "¥", "$"):
        if sym in t:
            return _CUR[sym]
    for tok in re.findall(r"[a-z]{3}", t):
        if tok in _CUR:
            return _CUR[tok]
    return None


def _scale(text: str | None) -> int:
    t = (text or "").lower()
    if re.search(r"\b(millions?|mm|\$m|in m)\b", t):
        return 1_000_000
    if re.search(r"\b(thousands?|000s?|'000|\(000\)|\$k|in k)\b", t) or "(000" in t or "000s" in t:
        return 1000
    return 1


def column_dtype(values: list) -> str:
    vals = [v for v in values if v not in (None, "")]
    if not vals:
        return "empty"
    if all(isinstance(v, bool) or str(v).strip().lower() in ("true", "false", "yes", "no") for v in vals):
        return "bool"
    import datetime as dt
    if all(isinstance(v, (dt.date, dt.datetime)) for v in vals):
        return "date"
    if is_numeric_column(vals):
        return "number"
    return "text"


def region_context(reg: Region) -> dict:
    cur = None
    for f in reg.fields:
        if f.unit and f.unit not in ("number", "percent", "date"):
            cur = f.unit
    cur = cur or _currency(reg.title)
    return {"currency": cur, "scale": _scale(reg.title)}


def compatible(f, col: str, dtype: str, ctx: dict, period: str | None) -> tuple[bool, str]:
    want = {"number": "number", "text": "text", "date": "date", "bool": "bool"}.get(f.dtype, "number")
    if dtype == "empty":
        return False, "column is empty"
    if want == "number" and dtype != "number":
        return False, f"field is numeric, column is {dtype}"
    if want in ("text",) and dtype not in ("text", "number"):
        return False, f"field is text, column is {dtype}"
    cc = _currency(col)
    if cc and ctx.get("currency") and cc != ctx["currency"]:
        return False, f"currency {cc} != {ctx['currency']}"
    if _scale(col) != ctx.get("scale", 1):
        return False, f"scale x{_scale(col)} != x{ctx.get('scale', 1)}"
    years = _YEAR.findall(col)
    if years and period and period not in years:
        return False, f"column is labelled {'/'.join(years)}, not the target period {period}"
    if years and not period and f.period and f.period not in years:
        return False, f"column is labelled {'/'.join(years)}, field is FY{f.period}"
    return True, ""


# --- table <-> region binding ------------------------------------------------------------------------
def _key_overlap(table: Table, col: str, keys: set[str], aliases: dict[str, str]) -> float:
    vals = {norm_key(r.get(col)) for r in table.rows if r.get(col) not in (None, "")}
    vals.discard(None)
    if not vals or not keys:
        return 0.0
    hits = sum(1 for v in vals if v in keys or aliases.get(v) in keys)
    return hits / max(len(keys), 1) * min(1.0, hits / max(len(vals), 1) + 0.5)


def bind(bp: Blueprint, tables: list[Table], period: str | None) -> tuple[list[Binding], list[PlanException]]:
    cal = calibration()
    excs: list[PlanException] = []
    regs = _bindable_regions(bp)
    best_col: dict[tuple[str, str], tuple[str | None, float]] = {}
    forced_of = {}
    for reg in regs:
        keys = {norm_key(r.key) for r in reg.rows}
        aliases = _aliases(bp, reg)
        forced = bp.rules.table_bindings.get(reg.id)
        forced_of[reg.id] = forced
        for t in tables:
            bc, best = None, 0.0
            for col in t.columns:
                if is_numeric_column([r.get(col) for r in t.rows]):
                    continue
                sc = _key_overlap(t, col, keys, aliases)
                if sc > best:
                    bc, best = col, sc
            if forced:
                best = 1.0 if t.name == forced and bc else 0.0
            best_col[(reg.id, t.name)] = (bc, best)
    scores = [[(best_col[(r.id, t.name)][1] if best_col[(r.id, t.name)][1] >= MIN_TABLE_OVERLAP
                else float("-inf")) for t in tables] for r in regs]
    choice = assign(scores)
    bindings: list[Binding] = []
    used_t = set()
    for i, reg in enumerate(regs):
        j = choice[i]
        if j is None:
            excs.append(PlanException(f"unbound-{reg.id}", "review", "unbound_region",
                                      f"no data source matches region {reg.id} ({reg.sheet}); its inputs are "
                                      f"missing", [f"{reg.sheet}!R{reg.first_row}:R{reg.last_row}"], region_id=reg.id))
            continue
        t = tables[j]
        sc = scores[i][j]
        if not forced_of[reg.id]:
            rivals = [tables[k].name for k in range(len(tables)) if k != j and scores[i][k] != float("-inf")
                      and scores[i][k] >= sc - cal["table_margin"]]
            rivals += [regs[k].id for k in range(len(regs)) if k != i and scores[k][j] != float("-inf")
                       and scores[k][j] >= sc - cal["table_margin"] and not forced_of[regs[k].id]]
            if rivals:
                excs.append(PlanException(f"ambiguous-table-{reg.id}", "review", "ambiguous_binding",
                                          f"region {reg.id} ({reg.sheet}) matches table '{t.name}' "
                                          f"({sc:.0%}) but also {rivals} almost as well; not bound until a table "
                                          f"binding is approved", region_id=reg.id,
                                          proposal={"rule": "table_bindings", "region": reg.id,
                                                    "candidates": [t.name] + [x for x in rivals if x != reg.id]}))
                continue
        used_t.add(t.name)
        key_col = best_col[(reg.id, t.name)][0]
        b = Binding(reg.id, t.name, key_col, confidence=round(min(0.99, sc), 3), period=period,
                    evidence=[f"key column '{key_col}' overlaps {sc:.0%} of region keys"
                              if not forced_of[reg.id] else "approved table binding"])
        _bind_fields(bp, reg, t, b, period, excs)
        bindings.append(b)
    for t in tables:
        if t.name not in used_t:
            excs.append(PlanException(f"unused-table-{t.name}", "review", "unbound_table",
                                      f"data table '{t.name}' ({len(t.rows)} records) is not bound to any region; "
                                      f"records quarantined", [t.source]))
    return bindings, excs


def _bind_fields(bp: Blueprint, reg: Region, t: Table, b: Binding, period: str | None, excs) -> None:
    cal = calibration()
    rules = bp.rules.field_bindings.get(reg.id, {})
    ctx = region_context(reg)
    dtypes = {c: column_dtype([r.get(c) for r in t.rows]) for c in t.columns}
    taken: set[str] = {b.key_column}
    # group column: text column whose values overlap the region's categories
    if reg.group_field:
        groups = {norm_key(r.group) for r in reg.rows if r.group}
        cands = []
        for c in t.columns:
            if c in taken or dtypes[c] != "text":
                continue
            vals = {norm_key(r.get(c)) for r in t.rows if r.get(c)}
            vals.discard(None)
            if vals:
                cands.append((len(vals & groups) / len(vals), c))
        cands.sort(key=lambda x: (-x[0], x[1]))
        if rules.get(reg.group_field):
            b.group_column = rules[reg.group_field]
            b.evidence.append(f"group '{reg.group_field}' <- '{b.group_column}' (approved binding)")
        elif cands and cands[0][0] >= 0.5:
            if len(cands) > 1 and cands[1][0] >= cands[0][0] - cal["margin"]:
                excs.append(PlanException(f"ambiguous-group-{reg.id}", "review", "ambiguous_binding",
                                          f"category field '{reg.group_field}' of {reg.id} could come from "
                                          f"'{cands[0][1]}' or '{cands[1][1]}'", region_id=reg.id,
                                          proposal={"rule": "field_bindings", "field": reg.group_field,
                                                    "candidates": [cands[0][1], cands[1][1]]}))
            else:
                b.group_column = cands[0][1]
                b.evidence.append(f"group '{reg.group_field}' <- '{b.group_column}' "
                                  f"({cands[0][0]:.0%} category overlap)")
        if b.group_column:
            taken.add(b.group_column)
    inputs = [f for f in reg.fields if f.role == "input"]
    for f in inputs:
        if f.id in rules:
            if rules[f.id] not in t.columns:
                excs.append(PlanException(f"binding-missing-{reg.id}-{f.id}", "review", "missing_field",
                                          f"approved binding {f.id} <- '{rules[f.id]}' but the column is absent",
                                          region_id=reg.id))
                continue
            b.field_map[f.id] = rules[f.id]
            taken.add(rules[f.id])
            b.evidence.append(f"{f.id} <- '{rules[f.id]}' (approved binding)")
    free_f = [f for f in inputs if f.id not in b.field_map]
    free_c = [c for c in t.columns if c not in taken]
    score: list[list[float]] = []
    raw: list[list[float]] = []          # compatible similarity, NOT threshold-filtered (rivals come from here)
    why: dict[tuple[str, str], str] = {}
    eps = 1e-9
    for f in free_f:
        row, rrow = [], []
        for c in free_c:
            ok, reason = compatible(f, c, dtypes[c], ctx, period)
            if not ok:
                why[(f.id, c)] = reason
                row.append(float("-inf"))
                rrow.append(float("-inf"))
                continue
            sc = max(header_similarity(f.header, c), header_similarity(f.id, c))
            rrow.append(sc)
            row.append(sc if sc >= cal["auto_accept"] else float("-inf"))
            if sc < cal["auto_accept"]:
                why[(f.id, c)] = f"header evidence {sc:.2f} below auto-accept {cal['auto_accept']:.2f}"
        score.append(row)
        raw.append(rrow)
    choice = assign(score)
    proposals = {}
    for i, f in enumerate(free_f):
        j = choice[i]
        compat = [c for k, c in enumerate(free_c) if not why.get((f.id, c), "").startswith(("field is", "currency",
                                                                                           "scale", "column is"))]
        if j is None:
            proposals[f.id] = compat
            continue
        c, sc = free_c[j], score[i][j]
        rivals = []
        for k, c2 in enumerate(free_c):
            if k == j or raw[i][k] == float("-inf") or raw[i][k] < sc - cal["margin"] - eps:
                continue
            owner = next((ii for ii, jj in enumerate(choice) if jj == k), None)
            if owner is not None and raw[owner][k] >= raw[i][k] + cal["margin"] - eps:
                continue        # c2 clearly belongs to another field
            rivals.append(c2)
        for ii, f2 in enumerate(free_f):
            if ii != i and raw[ii][j] != float("-inf") and raw[ii][j] >= sc - cal["margin"] - eps:
                if choice[ii] is None or raw[ii][choice[ii]] < raw[ii][j] + cal["margin"] - eps:
                    rivals.append(f"field {f2.id}")
        if rivals:
            excs.append(PlanException(f"ambiguous-field-{reg.id}-{f.id}", "review", "ambiguous_binding",
                                      f"field '{f.header or f.id}' of {reg.id}: '{c}' and {rivals} are equally "
                                      "plausible; not bound until a field binding is approved", region_id=reg.id,
                                      proposal={"rule": "field_bindings", "field": f.id,
                                                "candidates": [c] + [r for r in rivals if not r.startswith("field ")]}))
            proposals[f.id] = None
            continue
        b.field_map[f.id] = c
        b.evidence.append(f"{f.id} <- '{c}' (header similarity {sc:.2f}; type/currency/scale/period compatible)")
    for f in inputs:
        if f.id in b.field_map or proposals.get(f.id, []) is None:
            continue
        cands = proposals.get(f.id, [])
        reasons = {c: why[(f.id, c)] for c in free_c if (f.id, c) in why}
        excs.append(PlanException(f"unbound-field-{reg.id}-{f.id}", "review", "missing_field",
                                  f"no source column has enough evidence for field '{f.header or f.id}' in region "
                                  f"{reg.id}; values unknown" + (f" (candidates: {cands})" if cands else ""),
                                  region_id=reg.id, proposal={"rule": "field_bindings", "field": f.id,
                                                              "candidates": cands, "rejected": reasons}))
    # identity (composite keys)
    ident = identity_fields(bp, reg)
    b.identity = ident
    for fid in ident:
        if fid == "key":
            b.key_columns["key"] = b.key_column
        elif fid == reg.group_field:
            if b.group_column:
                b.key_columns[fid] = b.group_column
        elif fid in rules and rules[fid] in t.columns:
            b.key_columns[fid] = rules[fid]
        else:
            fs = next((x for x in reg.fields if x.id == fid), None)
            cands = sorted(((header_similarity(fs.header if fs else fid, c), c) for c in t.columns
                            if c not in taken and dtypes[c] in ("text", "number")), reverse=True)
            if cands and cands[0][0] >= cal["auto_accept"] and (len(cands) < 2 or
                                                                 cands[1][0] < cands[0][0] - cal["margin"]):
                b.key_columns[fid] = cands[0][1]
    missing_ident = [fid for fid in ident if fid not in b.key_columns]
    if missing_ident:
        excs.append(PlanException(f"identity-{reg.id}", "review", "missing_field",
                                  f"records of {reg.id} are identified by {ident}, but the data has no column for "
                                  f"{missing_ident}; records cannot be matched safely", region_id=reg.id,
                                  proposal={"rule": "field_bindings", "fields": missing_ident}))


def identity_fields(bp: Blueprint, reg: Region) -> list[str]:
    """Fields that identify a record: an approved rule, else the key, else (group, key) if keys repeat."""
    rule = bp.rules.key_fields.get(reg.id)
    if rule:
        return list(rule)
    keys = [norm_key(r.key) for r in reg.rows]
    if len(set(keys)) == len(keys) or not reg.group_field:
        return ["key"]
    return [reg.group_field, "key"]


def _row_identity(reg: Region, rr: RegionRow, ident: list[str], model_values: dict | None = None) -> str | None:
    parts = []
    for fid in ident:
        if fid == "key":
            parts.append(norm_key(rr.key))
        elif fid == reg.group_field:
            parts.append(norm_key(rr.group))
        else:
            parts.append(norm_key((model_values or {}).get((rr.row, fid))))
    return None if any(p is None for p in parts) else " | ".join(parts)


def match_records(bp: Blueprint, tables: list[Table], bindings: list[Binding], policy: str,
                  model=None) -> tuple[list[RegionMapping], list[LedgerEntry], list[PlanException]]:
    excs: list[PlanException] = []
    ledger: list[LedgerEntry] = []
    tmap = {t.name: t for t in tables}
    bmap = {b.region_id: b for b in bindings}
    ignore = {norm_key(k) for k in bp.rules.ignore_keys}
    out: list[RegionMapping] = []
    for reg in _bindable_regions(bp):
        b = bmap.get(reg.id)
        rm = RegionMapping(reg, b)
        out.append(rm)
        if b is None:
            rm.absent = list(reg.rows)
            continue
        t = tmap[b.table]
        rm.unbound_fields = [f.id for f in reg.fields if f.role == "input" and f.id not in b.field_map]
        ident = b.identity or ["key"]
        extra_vals = {}
        if model is not None:
            for fid in ident:
                fs = next((x for x in reg.fields if x.id == fid), None)
                if fs is not None and fid not in ("key", reg.group_field):
                    for rr in reg.rows:
                        ci = model.get(reg.sheet, rr.row, fs.col)
                        extra_vals[(rr.row, fid)] = None if ci is None else ci.value
        by_key: dict[str, RegionRow] = {}
        dup_rows: dict[str, list[RegionRow]] = {}
        for rr in reg.rows:
            k = _row_identity(reg, rr, ident, extra_vals)
            if k is None:
                rm.unaddressable.append(rr)
                continue
            if k in by_key or k in dup_rows:
                dup_rows.setdefault(k, [by_key.pop(k)] if k in by_key else []).append(rr)
            else:
                by_key[k] = rr
        for k, rows in dup_rows.items():
            rm.unaddressable += rows
            excs.append(PlanException(f"dup-target-{reg.id}-{k}", "review", "ambiguous_target",
                                      f"{len(rows)} rows of {reg.sheet} share the identity '{k}' "
                                      f"(rows {[r.row for r in rows]}); they are never filled by key until a "
                                      f"composite key rule (key_fields) distinguishes them",
                                      [f"{reg.sheet}!R{r.row}" for r in rows], region_id=reg.id,
                                      proposal={"rule": "key_fields", "region": reg.id}))
        aliases = _aliases(bp, reg)
        group_by_norm = {norm_key(r.group): r.group for r in reg.rows if r.group}
        pol = bp.rules.region_policies.get(reg.id, {})
        key_pos = ident.index("key") if "key" in ident else None
        for row, line in zip(t.rows, t.lines):
            raw_key = row.get(b.key_column)
            parts = [norm_key(row.get(b.key_columns.get(fid))) if b.key_columns.get(fid) else None for fid in ident]
            ident_key = None if any(p is None for p in parts) else " | ".join(parts)
            m = RecordMatch(t.name, line, raw_key, ident_key)
            for fid, col in b.field_map.items():
                v, st = parse_number(row.get(col))
                m.values[fid], m.value_status[fid] = v, st
                m.raw_values[fid] = row.get(col)
            if b.group_column:
                g = row.get(b.group_column)
                m.group = group_by_norm.get(norm_key(g), str(g) if g is not None else None)
            rm.matches.append(m)
            if line in t.malformed:
                m.status, m.note = "quarantined", f"malformed record: {t.malformed[line]}"
                excs.append(PlanException(f"malformed-{t.name}-{line}", "review", "malformed_record",
                                          f"{t.name} line {line}: {t.malformed[line]}; record quarantined",
                                          [f"{t.name}:{line}"], region_id=reg.id))
                continue
            if m.key is None:
                m.status, m.note = "quarantined", "record has no (complete) key value"
                continue
            if norm_key(raw_key) in ignore:
                m.status, m.note = "ignored", "key listed in approved ignore rules"
                continue
            if m.key in by_key:
                m.status, m.target, m.via = "mapped", by_key[m.key], "exact"
            elif key_pos is not None and aliases.get(parts[key_pos]):
                alt = list(parts)
                alt[key_pos] = aliases[parts[key_pos]]
                ak = " | ".join(alt)
                if ak in by_key:
                    m.status, m.target, m.via = "mapped", by_key[ak], "alias"
            if m.status == "unmatched" and m.key in dup_rows:
                m.status, m.note = "conflict", "identity matches several workbook rows"
        # duplicates / many-to-one
        targets: dict[int, list[RecordMatch]] = {}
        for m in rm.matches:
            if m.status == "mapped":
                targets.setdefault(m.target.row, []).append(m)
        for row, ms in targets.items():
            if len(ms) < 2:
                continue
            if pol.get("duplicates") == "sum":
                for m in ms:
                    m.status, m.note = "aggregated", f"{len(ms)} records summed into '{m.target.key}' (approved)"
            else:
                for m in ms:
                    m.status, m.note = "conflict", f"{len(ms)} records map to '{m.target.key}'"
                rm.conflicted.append(ms[0].target)
                excs.append(PlanException(f"conflict-{reg.id}-{row}", "review", "conflict",
                                          f"{len(ms)} source records ({', '.join(str(x.raw_key) for x in ms)}) map to "
                                          f"'{ms[0].target.key}' in {reg.sheet}; not written until resolved",
                                          [f"{reg.sheet}!R{row}"], region_id=reg.id,
                                          proposal={"rule": "region_policies.duplicates = 'sum'"}))
        matched_rows = {m.target.row for m in rm.matches if m.status in ("mapped", "aggregated", "conflict")
                        and m.target is not None}
        unmatched_keys = {norm_key(r.key): r for r in reg.rows if r.row not in matched_rows}
        # new / unknown records
        new_keys = set()
        for m in rm.matches:
            if m.status != "unmatched":
                continue
            plain = norm_key(m.raw_key) or m.key
            fuzzy = sorted(((SequenceMatcher(None, plain, k).ratio(), k) for k in unmatched_keys if k), reverse=True)
            fuzzy = [(round(s, 3), unmatched_keys[k].key) for s, k in fuzzy if s >= FUZZY_PROPOSAL]
            token = _token_overlap(plain, unmatched_keys)
            if fuzzy or token:
                cand = fuzzy[0][1] if fuzzy else token
                m.status, m.note = "quarantined", f"possible rename of '{cand}'"
                excs.append(PlanException(f"rename-{reg.id}-{m.key}", "review", "ambiguous",
                                          f"'{m.raw_key}' is not a known key of {reg.sheet}; it resembles '{cand}'. "
                                          f"Approve an alias to map it.", [f"{t.name}:{m.line}"], region_id=reg.id,
                                          proposal={"rule": "aliases", "scope": reg.id, "alias": {str(m.raw_key): cand}}))
                continue
            if m.key in new_keys:
                m.status, m.note = "conflict", "duplicate new key in source"
                excs.append(PlanException(f"dup-new-{reg.id}-{m.key}", "review", "conflict",
                                          f"new key '{m.raw_key}' appears more than once", [f"{t.name}:{m.line}"],
                                          region_id=reg.id))
                for other in rm.matches:
                    if other is not m and other.status == "new" and other.key == m.key:
                        other.status, other.note = "conflict", "duplicate new key in source"
                continue
            if reg.group_field and (m.group is None or norm_key(m.group) not in group_by_norm):
                m.status, m.note = "quarantined", "new record without a known category; placement unknown"
                excs.append(PlanException(f"new-unplaced-{reg.id}-{m.key}", "review", "new_unmapped",
                                          f"new record '{m.raw_key}' has category '{m.group}' which does not exist in "
                                          f"{reg.sheet}; quarantined", [f"{t.name}:{m.line}"], region_id=reg.id,
                                          proposal={"action": "insert", "region": reg.id, "position": "end"}))
                continue
            authorized = reg.expansion == "authorized" or (policy == "lenient" and reg.expansion == "proposed")
            if not authorized:
                m.status, m.note = "quarantined", "new record; region expansion not authorized"
                excs.append(PlanException(f"new-{reg.id}-{m.key}", "review", "new_unmapped",
                                          f"new record '{m.raw_key}'{f' ({m.group})' if m.group else ''} for "
                                          f"{reg.sheet}: region expansion is not authorized; quarantined",
                                          [f"{t.name}:{m.line}"], region_id=reg.id,
                                          proposal={"rule": "region_policies.expansion = 'authorized'",
                                                    "region": reg.id}))
                continue
            m.status, m.via = "new", "group" if m.group else "append"
            new_keys.add(m.key)
        rm.absent = [r for r in reg.rows if r.row not in matched_rows and r not in rm.unaddressable]
    # ledger
    for rm in out:
        for m in rm.matches:
            ledger.append(LedgerEntry(m.table, m.line, None if m.raw_key is None else str(m.raw_key), m.status,
                                      rm.region.id, m.target.key if m.target else None, m.via,
                                      {k: (None if v is None else str(v)) for k, v in m.values.items()}, m.note))
    bound_tables = {b.table for b in bindings}
    for t in tables:
        if t.name in bound_tables:
            continue
        for row, line in zip(t.rows, t.lines):
            ledger.append(LedgerEntry(t.name, line, None, "quarantined", None, None, None, {},
                                      "table not bound to any region"))
    return out, ledger, excs


def _token_overlap(key: str, unmatched: dict[str, RegionRow]) -> str | None:
    """'office rent' vs 'rent': all tokens of an unmatched key contained in the new key -> candidate."""
    toks = set(key.split())
    hits = [r.key for k, r in unmatched.items() if k and set(k.split()) <= toks and not k.startswith("month:")]
    return hits[0] if len(hits) == 1 else None


__all__ = ["bind", "match_records", "RegionMapping", "RecordMatch", "assign", "compatible", "identity_fields",
           "calibration"]
