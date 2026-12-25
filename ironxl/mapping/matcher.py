"""Deterministic, constrained mapping of new data onto blueprint regions.

Evidence precedence: approved rule (binding/alias) > exact normalised key > corroborated
structure (value overlap, type compatibility) > fuzzy candidate. Fuzzy candidates are *never*
auto-accepted: they become review proposals (precision over apparent automation).
"""
from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from difflib import SequenceMatcher

from ..adapters.data import Table
from ..ir.schema import Binding, Blueprint, LedgerEntry, PlanException, Region, RegionRow
from .normalize import header_similarity, is_numeric_column, norm_key, parse_number

FUZZY_PROPOSAL = 0.78
MIN_TABLE_OVERLAP = 0.25


@dataclass
class RecordMatch:
    table: str
    line: int
    raw_key: object
    key: str | None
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


def _bindable_regions(bp: Blueprint) -> list[Region]:
    return [r for r in bp.regions if r.kind == "records" and any(f.role == "input" for f in r.fields)]


def _aliases(bp: Blueprint, region: Region) -> dict[str, str]:
    out = {}
    for scope in ("*", region.id):
        for src, dst in bp.rules.aliases.get(scope, {}).items():
            out[norm_key(src)] = norm_key(dst)
    return out


def _key_overlap(table: Table, col: str, keys: set[str], aliases: dict[str, str]) -> float:
    vals = {norm_key(r.get(col)) for r in table.rows if r.get(col) not in (None, "")}
    vals.discard(None)
    if not vals or not keys:
        return 0.0
    hits = sum(1 for v in vals if v in keys or aliases.get(v) in keys)
    return hits / max(len(keys), 1) * min(1.0, hits / max(len(vals), 1) + 0.5)


def bind(bp: Blueprint, tables: list[Table], period: str | None) -> tuple[list[Binding], list[PlanException]]:
    excs: list[PlanException] = []
    cands = []
    for reg in _bindable_regions(bp):
        keys = {norm_key(r.key) for r in reg.rows}
        aliases = _aliases(bp, reg)
        forced = bp.rules.table_bindings.get(reg.id)
        for t in tables:
            if forced and t.name != forced:
                continue
            best_col, best = None, 0.0
            for col in t.columns:
                vals = [r.get(col) for r in t.rows]
                if is_numeric_column(vals):
                    continue
                sc = _key_overlap(t, col, keys, aliases)
                if sc > best:
                    best_col, best = col, sc
            if best_col is not None and (best >= MIN_TABLE_OVERLAP or forced):
                cands.append((1.0 if forced else best, reg, t, best_col))
    cands.sort(key=lambda x: (-x[0], x[1].id, x[2].name))
    used_t, used_r = set(), set()
    bindings: list[Binding] = []
    for score, reg, t, key_col in cands:
        if reg.id in used_r or t.name in used_t:
            continue
        used_r.add(reg.id)
        used_t.add(t.name)
        b = Binding(reg.id, t.name, key_col, confidence=round(min(0.99, score), 3),
                    evidence=[f"key column '{key_col}' overlaps {score:.0%} of region keys"
                              if reg.id not in bp.rules.table_bindings else "approved table binding"])
        _bind_fields(bp, reg, t, b, period, excs)
        bindings.append(b)
    for reg in _bindable_regions(bp):
        if reg.id not in used_r:
            excs.append(PlanException(f"unbound-{reg.id}", "review", "unbound_region",
                                      f"no data source matches region {reg.id} ({reg.sheet}); its inputs are "
                                      f"missing", [f"{reg.sheet}!R{reg.first_row}:R{reg.last_row}"], region_id=reg.id))
    for t in tables:
        if t.name not in used_t:
            excs.append(PlanException(f"unused-table-{t.name}", "review", "unbound_table",
                                      f"data table '{t.name}' ({len(t.rows)} records) matches no region; records "
                                      f"quarantined", [t.source]))
    return bindings, excs


def _bind_fields(bp: Blueprint, reg: Region, t: Table, b: Binding, period: str | None, excs) -> None:
    rules = bp.rules.field_bindings.get(reg.id, {})
    numeric = [c for c in t.columns if c != b.key_column and is_numeric_column([r.get(c) for r in t.rows])]
    texts = [c for c in t.columns if c != b.key_column and c not in numeric]
    # group column: text column whose values overlap the region's categories
    if reg.group_field:
        groups = {norm_key(r.group) for r in reg.rows if r.group}
        best, best_sc = None, 0.0
        for c in texts:
            vals = {norm_key(r.get(c)) for r in t.rows if r.get(c)}
            vals.discard(None)
            if vals:
                sc = len(vals & groups) / len(vals)
                if sc > best_sc:
                    best, best_sc = c, sc
        if rules.get(reg.group_field):
            best, best_sc = rules[reg.group_field], 1.0
        if best and best_sc >= 0.5:
            b.group_column = best
            b.evidence.append(f"group '{reg.group_field}' <- '{best}' ({best_sc:.0%} category overlap)")
    inputs = [f for f in reg.fields if f.role == "input"]
    taken: set[str] = set()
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
    scored = []
    for f in inputs:
        if f.id in b.field_map:
            continue
        for c in numeric:
            if c in taken:
                continue
            sc = max(header_similarity(f.header, c), header_similarity(f.id, c))
            if period and period in c:
                sc += 0.25
            if f.period and f.period in c and period and f.period != period:
                sc -= 0.5      # a column labelled with the *old* period is not this period's input
            scored.append((sc, f.id, c))
    scored.sort(key=lambda x: (-x[0], x[1], x[2]))
    for sc, fid, c in scored:
        if fid in b.field_map or c in taken or sc < 0.5:
            continue
        b.field_map[fid] = c
        taken.add(c)
        b.evidence.append(f"{fid} <- '{c}' (header similarity {sc:.2f})")
    left_f = [f for f in inputs if f.id not in b.field_map]
    left_c = [c for c in numeric if c not in taken]
    if len(left_f) == 1 and len(left_c) == 1:
        b.field_map[left_f[0].id] = left_c[0]
        b.evidence.append(f"{left_f[0].id} <- '{left_c[0]}' (only remaining numeric column; type-compatible)")
        b.confidence = round(min(b.confidence, 0.9), 3)
        left_f = []
    for f in left_f:
        excs.append(PlanException(f"unbound-field-{reg.id}-{f.id}", "review", "missing_field",
                                  f"no source column for field '{f.header or f.id}' in region {reg.id}; values "
                                  f"unknown", region_id=reg.id,
                                  proposal={"candidates": left_c}))


def match_records(bp: Blueprint, tables: list[Table], bindings: list[Binding], policy: str) \
        -> tuple[list[RegionMapping], list[LedgerEntry], list[PlanException]]:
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
        by_key = {norm_key(r.key): r for r in reg.rows}
        aliases = _aliases(bp, reg)
        group_by_norm = {norm_key(r.group): r.group for r in reg.rows if r.group}
        pol = bp.rules.region_policies.get(reg.id, {})
        for row, line in zip(t.rows, t.lines):
            raw_key = row.get(b.key_column)
            m = RecordMatch(t.name, line, raw_key, norm_key(raw_key))
            for fid, col in b.field_map.items():
                v, st = parse_number(row.get(col))
                m.values[fid], m.value_status[fid] = v, st
                m.raw_values[fid] = row.get(col)
            if b.group_column:
                g = row.get(b.group_column)
                m.group = group_by_norm.get(norm_key(g), str(g) if g is not None else None)
            rm.matches.append(m)
            if m.key is None:
                m.status, m.note = "quarantined", "record has no key value"
                continue
            if m.key in ignore:
                m.status, m.note = "ignored", "key listed in approved ignore rules"
                continue
            if m.key in by_key:
                m.status, m.target, m.via = "mapped", by_key[m.key], "exact"
            elif aliases.get(m.key) in by_key:
                m.status, m.target, m.via = "mapped", by_key[aliases[m.key]], "alias"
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
        matched_rows = {m.target.row for m in rm.matches if m.status in ("mapped", "aggregated", "conflict")}
        unmatched_keys = {norm_key(r.key): r for r in reg.rows if r.row not in matched_rows}
        # new / unknown records
        new_keys = set()
        for m in rm.matches:
            if m.status != "unmatched":
                continue
            fuzzy = sorted(((SequenceMatcher(None, m.key, k).ratio(), k) for k in unmatched_keys), reverse=True)
            fuzzy = [(round(s, 3), unmatched_keys[k].key) for s, k in fuzzy if s >= FUZZY_PROPOSAL]
            token = _token_overlap(m.key, unmatched_keys)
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
        rm.absent = [r for r in reg.rows if r.row not in matched_rows]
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


__all__ = ["bind", "match_records", "RegionMapping", "RecordMatch"]
