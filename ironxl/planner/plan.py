"""Side-effect-free planner: blueprint + new data -> immutable, reproducible edit plan.

Coordinates: structural operations are emitted bottom-up per sheet in *reference* coordinates, so
each one is valid at the moment the writer applies it. Every later operation (values, formulas,
relabels) is expressed in *final* coordinates, computed by replaying the structural ops.
"""
from __future__ import annotations

import bisect
import datetime as dt
import hashlib
import json
import re
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path

from ..adapters.data import Table
from ..adapters.package import SafePackage, sha256_file
from ..formulas.evaluator import Evaluator, ExcelError
from ..formulas.graph import DependencyGraph, analyse_formula
from ..formulas.references import cell_name, split_cell
from ..formulas.translate import _shift_index, references_in
from ..infer.periods import label_dates, name, parse_period, roll_date, roll_token, tokens, unread, write_date
from ..infer.regions import SHORT_YEAR, SPLIT_YEAR, YEAR_RE, split_end
from ..inventory.capability import blocks_structural
from ..inventory.cells import load_model
from ..inventory.package import inventory_package
from ..ir.bundle import Bundle
from ..ir.plan_integrity import seal
from ..ir.schema import Plan, PlanException, Region
from ..mapping.matcher import RegionMapping, _column_readers, _period_column, bind, keyers, match_records
from .occupancy import cells_by_row, check_delete, check_insert
from ..version import __version__


@dataclass
class StructOp:
    sheet: str
    kind: str            # insert | delete
    at: int              # reference coordinates
    count: int
    exemplar_row: int | None = None
    extension: dict | None = None
    reason: str = ""
    region_id: str | None = None


class RowMapper:
    """Replays ordered structural ops to translate rows between steps."""

    def __init__(self, ops: list[StructOp]):
        self.ops = ops
        self._inserted: dict[int, list[int]] = {}
        self._sheets = {}        # sheet -> (op rows ascending, shift up to each, deletions ascending), when exact
        for sheet in {o.sheet for o in ops}:
            mine = [(o.at, o.kind == "delete", o.count) for o in ops if o.sheet == sheet]
            if any(a[:2] < b[:2] for a, b in zip(mine, mine[1:])) or any(
                    d < at < d + n for d, dele, n in mine if dele for at, ins, _c in mine if not ins):
                continue         # not bottom-up, or an insert inside a deletion: replayed op by op below
            mine.reverse()
            shift = [0]
            for at, dele, n in mine:
                shift.append(shift[-1] + (-n if dele else n))
            self._sheets[sheet] = ([at for at, _d, _n in mine], shift, [(at, n) for at, d, n in mine if d])

    def final(self, sheet: str, row: int, start: int = 0) -> int | None:
        fast = self._sheets.get(sheet) if not start else None
        if fast:                 # applied bottom-up, every op at or above a row moves it once: O(log ops)
            ats, shift, dels = fast
            j = bisect.bisect_right(dels, (row, float("inf"))) - 1
            if j >= 0 and row < dels[j][0] + dels[j][1]:
                return None
            return row + shift[bisect.bisect_right(ats, row)]
        r = row
        for op in self.ops[start:]:
            if op.sheet != sheet:
                continue
            r, deleted = _shift_index(r, op.at, op.count if op.kind == "insert" else -op.count)
            if deleted:
                return None
        return r

    def inserted_rows(self, idx: int) -> list[int]:
        if idx not in self._inserted:           # asked once per new row: computed once per op
            op = self.ops[idx]
            self._inserted[idx] = [self.final(op.sheet, op.at + i, idx + 1) for i in range(op.count)]
        return self._inserted[idx]


def _now() -> str:
    return dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()


_REFUSES = "the writer refuses: "


def build_plan(bundle: Bundle, tables: list[Table], *, refusals: list[str] | None = None, **kw) -> Plan:
    """The sealed plan: ``_derive``, then the writer's dry run of its operations, so that a ready plan never fails at
    recreate. The dry run comes after ``_derive`` has returned, its working data freed (peak memory). ``refusals``:
    the dry run's result, when it is known (re-deriving a sealed plan before its execution, which is itself the
    writer's run: a refusal the plan did not record still stops it there)."""
    plan = _derive(bundle, tables, **kw)
    _unwritable_expansions(bundle, plan.exceptions)
    if not any(e.severity == "blocking" for e in plan.exceptions):    # what recreate would refuse, refused now
        plan.exceptions += [PlanException("writer-refusal", "blocking", "writer_refusal", _REFUSES + m,
                                          proposal={"avoid_row_edits": "region_policies: expansion 'proposed', "
                                                    "absence 'flag'"} if plan.row_maps else None)
                            for m in (_preflight(bundle.reference, plan.operations) if refusals is None else refusals)]
    sev = {e.severity for e in plan.exceptions}
    plan.status = "blocked" if "blocking" in sev else ("review" if "review" in sev else "ready")
    return seal(plan)


def _derive(bundle: Bundle, tables: list[Table], *, bundle_path: str = "", period: str | None = None,
            policy: str | None = None, options: dict | None = None,
            history: dict[str, list[Table]] | None = None) -> Plan:
    """``history`` maps a period (e.g. "2026") to data tables for that period. Comparative columns are
    filled only from data whose period equals the column's label (see section 4)."""
    from ..runtime.api import ALLOWED       # the rule values a proposal may offer (runtime imports this module)
    bp = bundle.blueprint
    policy = policy or bp.policy
    options = dict(options or {})
    history = {str(k): v for k, v in (history or {}).items()}
    excs: list[PlanException] = []
    inputs = [dict(t.manifest(), role="current") for t in tables]
    for y in sorted(history):
        inputs += [dict(t.manifest(), role=f"history:{y}") for t in history[y]]
    plan = Plan(created=_now(), engine=f"ironxl/{__version__}", policy=policy, blueprint_path=str(bundle_path),
                blueprint_id=bp.blueprint_id, blueprint_version=bp.version,
                blueprint_sha256=sha256_file(bundle_path) if bundle_path and Path(bundle_path).exists() else "",
                reference_sha256=bundle.reference_sha256,
                params={"period": period, "policy": policy, "options": options,
                        "history": {y: [t.name for t in history[y]] for y in sorted(history)}},
                inputs=inputs)
    pkg = SafePackage(bundle.reference, name=bundle.reference_name)
    ref_model = load_model(pkg)
    bindings, e1 = bind(bp, tables, period)
    mappings, ledger, e2 = match_records(bp, tables, bindings, policy, model=ref_model)
    excs += e1 + e2
    hist_values, hist_ledger, hist_excs, hist_bindings = _history_values(bp, history, policy, ref_model)
    excs += hist_excs
    plan.bindings, plan.ledger = bindings + hist_bindings, ledger + hist_ledger
    all_tables = list(tables) + [t for y in sorted(history) for t in history[y]]
    columns, col_excs = _column_dispositions(bp, all_tables, plan.bindings, excs, plan.ledger)
    excs += col_excs

    inv = inventory_package(pkg)
    ref_eval = Evaluator(ref_model)
    regions = {r.id: r for r in bp.regions}
    mirrors = defaultdict(list)
    for r in bp.regions:
        if r.kind == "mirror" and r.source_region:
            mirrors[r.source_region].append(r)

    # ---- 1. structural changes (reference coordinates) ------------------------------------------
    inserts: dict[tuple[str, int], StructOp] = {}
    new_rows_plan = []       # (op key, index in op, region, record match, mirror_of)
    deletes: dict[str, set[int]] = defaultdict(set)
    delete_owner: dict[tuple[str, int], Region] = {}
    delete_keys: dict[tuple[str, int], str] = {}
    readers = None
    for rm in mappings:
        reg = rm.region
        news = [m for m in rm.matches if m.status == "new"]
        sections = bp.rules.region_policies.get(reg.id, {}).get("sections", {})     # approved: key -> section
        spans = {}      # (first, last) row of each range on this sheet read from outside the region -> one reader
        if reg.group_field and news and readers is None:
            readers = _readers(pkg, ref_model)
        linked = {(x.sheet, r) for x in mirrors.get(reg.id, []) for r in range(x.first_row, x.last_row + 1)}
        for home, where, text in [(fs, f"{fs}!{cell_name(fr, fc)}", ci.formula or "") for fs, fr, fc, ci in
                                  ref_model.formula_cells() if (fs, fr) not in linked and (
                                      fs != reg.sheet or not reg.first_row <= fr <= reg.last_row)] + readers \
                if reg.group_field and news else ():
            for ref in references_in(text):         # a single cell is the whole block of a one-row group
                if ref.resolved_sheet(home) == reg.sheet:
                    spans.setdefault((ref.start.row, (ref.end or ref.start).row), where)
        for m in news:
            pos = reg.last_row + 1
            if reg.group_field and m.group:
                grp_rows = [r.row for r in reg.rows if r.group == m.group]
                if grp_rows:
                    pos = max(grp_rows) + 1
                if grp_rows and (min(grp_rows), pos - 1) != (reg.first_row, reg.last_row) and (
                        hit := spans.get((min(grp_rows), pos - 1))):
                    excs.append(PlanException(f"block-{reg.id}-{m.key}", "review", "uncovered_insert",
                                              f"{hit} reads the '{m.group}' rows of {reg.sheet} by position; it "
                                              f"would not include new record '{m.raw_key}'", [hit], region_id=reg.id))
            _add_insert(inserts, reg, pos, f"new record '{m.raw_key}'")
            new_rows_plan.append(((reg.sheet, pos), reg, m, None))
            mirs = [x for x in mirrors.get(reg.id, []) if not x.filter_values or m.group in x.filter_values]
            if str(m.raw_key) in sections and len(mirs) > 1:
                mirs = [x for x in mirs if x.id == sections[str(m.raw_key)]]
                if not mirs:
                    excs.append(PlanException(f"section-{reg.id}-{m.key}", "review", "new_unmapped",
                                              f"the section approved for new record '{m.raw_key}' cannot take it",
                                              region_id=reg.id))
            elif len(mirs) > 1 and not all({r.row for r in reg.rows} <= _linked(ref_model, x, reg.sheet) for x in mirs):
                excs.append(PlanException(f"section-{reg.id}-{m.key}", "review", "new_unmapped",
                                          f"new record '{m.raw_key}' could go into {len(mirs)} sections "
                                          f"({', '.join(x.title or x.id for x in mirs)}); none was given it",
                                          region_id=reg.id, proposal={"rule": "region_policies.sections",
                                                                      "region": reg.id, "sections": {
                                                                          str(m.raw_key): [x.id for x in mirs]}}))
                mirs = []
            for mir in mirs:
                mpos = mir.last_row + 1
                _add_insert(inserts, mir, mpos, f"mirror of new record '{m.raw_key}'")
                new_rows_plan.append(((mir.sheet, mpos), mir, m, reg))
                if not mir.summaries:
                    excs.append(PlanException(f"nosum-{mir.id}", "review", "uncovered_insert",
                                              f"{mir.sheet} section '{mir.title}' has no aggregate formula; dependent "
                                              f"formulas reference rows individually and will not include "
                                              f"'{m.raw_key}'", [f"{mir.sheet}!R{mir.first_row}"], region_id=mir.id))
        gone = reg.absence == "remove" and rm.binding is not None and rm.absent
        looks = _column_readers(ref_model, reg, reg.key_col, skip=linked) if news or gone else []
        # an absent record may be one a lookup names; a new record needs a line only where lines look records up
        # one by one (as many lookups as half the records), not where one cell reads a parameter
        if looks and (gone or len(looks) >= max(2, len(reg.rows) / 2)):
            excs.append(PlanException(f"lookup-{reg.id}", "review", "unsafe_dependency",
                                      f"{looks[0]} looks up records of {reg.sheet} by key: no line there is added "
                                      f"for a new record or removed for an absent one", looks[:1], region_id=reg.id))
        if reg.absence == "remove" and rm.binding is not None:     # no source bound != records absent
            for row in rm.absent:
                deletes[reg.sheet].add(row.row)
                delete_owner[(reg.sheet, row.row)] = reg
                delete_keys[(reg.sheet, row.row)] = row.key
                for mir in mirrors.get(reg.id, []):
                    for mrow in _mirror_rows_linking(ref_model, mir, reg.sheet, row.row):
                        deletes[mir.sheet].add(mrow)
                        delete_owner[(mir.sheet, mrow)] = mir
                        delete_keys[(mir.sheet, mrow)] = row.key
    for reg in bp.regions:      # every row removed, none added: no data row is left for its formulas to read
        if reg.rows and {rr.row for rr in reg.rows} <= deletes.get(reg.sheet, set()) and not any(
                o.region_id == reg.id for o in inserts.values()):
            excs.append(PlanException(f"emptied-{reg.id}", "review", "unsupported",
                                      f"every record of {reg.sheet} region {reg.id} is absent and none is new: a "
                                      "region left with no data rows is not supported (formulas over its rows would "
                                      "lose their range). Keep its rows at zero with absence 'zero', or keep at "
                                      "least one record in the data", region_id=reg.id,
                                      proposal={"rule": "region_policies.absence", "region": reg.id,
                                                "absence": "zero"}))
    struct_ops: list[StructOp] = list(inserts.values())
    for sheet, rows in deletes.items():
        for start, cnt in _runs(sorted(rows), {at for (sh, at) in inserts if sh == sheet}):
            owners = {delete_owner[(sheet, r)].id for r in range(start, start + cnt)}
            # one op per owning region so each deletion is authorised by exactly one rule
            if len(owners) == 1:
                reg0 = delete_owner[(sheet, start)]
                struct_ops.append(StructOp(sheet, "delete", start, cnt, region_id=reg0.id,
                                           reason=f"absent records removed per approved absence policy of {reg0.id}"
                                           if reg0.kind == "records" else
                                           f"rows linking to removed records of {reg0.source_region}"))
            else:
                for r in range(start, start + cnt):
                    reg0 = delete_owner[(sheet, r)]
                    struct_ops.append(StructOp(sheet, "delete", r, 1, region_id=reg0.id,
                                               reason=f"absent record removed per approved policy of {reg0.id}"))
    struct_ops.sort(key=lambda o: (o.sheet, -o.at, 0 if o.kind == "delete" else 1))
    mapper = RowMapper(struct_ops)
    op_index = {(o.sheet, o.at): i for i, o in enumerate(struct_ops) if o.kind == "insert"}

    # ---- 2. safety preconditions -------------------------------------------------------------------
    struct_sheets = {o.sheet for o in struct_ops}
    feats = inv.features
    for sheet in sorted(struct_sheets):
        for feat, cnt in inv.sheet_features.get(sheet, {}).items():
            if cnt and blocks_structural(feat):
                excs.append(PlanException(f"blocked-{sheet}-{feat}", "blocking", "unsupported",
                                          f"structural edit on '{sheet}' would affect {feat} which has no certified "
                                          f"remapping", [sheet]))
    if struct_ops and feats.get("vba") and not options.get("allow_macro_structural"):
        excs.append(PlanException("blocked-vba", "blocking", "unsupported",
                                  "workbook contains VBA that may address cells by position; structural edits are "
                                  "blocked (set allow_macro_structural after reviewing the macros)"))
    dynamic = [(f"{fs}!{cell_name(fr, fc)}", fs, ci.formula) for fs, fr, fc, ci in ref_model.formula_cells()] + [
        (f"name {n}", scope, text) for (n, scope), text in ref_model.names.items()] if struct_ops else []
    for where, home, f in dynamic:          # text addresses do not move with the rows
        f = (f or "").upper()
        if re.search(r"\bINDIRECT\s*\(", f) or re.search(r"\bOFFSET\s*\(", f) and struct_sheets & {
                home, *(r.resolved_sheet(home) for r in references_in(f))}:
            excs.append(PlanException(f"indirect-{where}", "review", "unsafe_dependency",
                                      f"{where} uses INDIRECT/OFFSET, whose target does not move with the rows "
                                      f"inserted or removed on {sorted(struct_sheets)}; check it", [where]))
    if feats.get("signatures") and not options.get("allow_signature_invalidation"):
        excs.append(PlanException("blocked-signature", "blocking", "unsupported",
                                  "workbook is digitally signed; any edit invalidates the signature"))
    # 2b. two-dimensional collision analysis: full-row edits must not touch anything outside the region
    del_auth: dict[tuple[str, int], tuple[list, dict]] = {}
    by_row: dict[str, dict] = {}
    for o in struct_ops:
        reg = regions.get(o.region_id) if o.region_id else None
        if reg is None:
            continue
        if reg.sheet not in by_row:
            by_row[reg.sheet] = cells_by_row(ref_model.by_name[reg.sheet])
        if o.kind == "insert":
            col = check_insert(ref_model, reg, o.at, by_row[reg.sheet])
        else:
            auth, col = check_delete(ref_model, reg, set(range(o.at, o.at + o.count)), by_row[reg.sheet])
            del_auth[(o.sheet, o.at)] = (auth, {"region": reg.id, "rule": o.reason,
                                                "keys": sorted(delete_keys.get((o.sheet, r), "")
                                                               for r in range(o.at, o.at + o.count))})
        if col is not None:
            excs.append(PlanException(f"collision-{o.sheet}-{o.kind}-{o.at}", "blocking", "structural_collision",
                                      col.reason + "; IronXL fails closed instead of damaging neighbouring content",
                                      col.cells, region_id=reg.id))
    for sheet, rows in deletes.items():
        sd = ref_model.by_name[sheet]
        for (r, c), ci in sd.cells.items():
            if r in rows and (ci.has_comment or ci.hyperlink):
                excs.append(PlanException(f"blocked-del-{sheet}-{r}", "blocking", "unsupported",
                                          f"row {r} on {sheet} carries a note/hyperlink and cannot be removed safely",
                                          [f"{sheet}!{cell_name(r, c)}"]))
        for fs, fr, fc, ci in ref_model.formula_cells():
            if fr in deletes.get(fs, ()):       # removed itself (a mirror row of a removed record)
                continue
            for ref in references_in(ci.formula or ""):
                if not ref.is_range and ref.resolved_sheet(fs) == sheet and ref.start.row in rows:
                    excs.append(PlanException(f"blocked-ref-{fs}-{fr}-{fc}", "blocking", "unsafe_dependency",
                                              f"{fs}!{cell_name(fr, fc)} references a row that would be removed "
                                              f"(would become #REF!)", [f"{fs}!{cell_name(fr, fc)}"]))

    ops: list[dict] = []
    for o in struct_ops:
        reg = regions.get(o.region_id)
        if o.kind == "insert" and reg and o.exemplar_row in deletes.get(o.sheet, ()):     # copy a row that stays
            alive = [rr.row for rr in reg.rows if rr.row not in deletes[o.sheet]]
            # none stays (the whole list replaced): the row above the insert still stands when it is made (rows
            # are edited bottom up); it lends its style, and its formulas are copied right then (from_reference_row)
            if alive or any(f.role == "link" for f in reg.fields):
                o.exemplar_row = min(alive, key=lambda r: (r >= o.at, abs(r - o.at)), default=None)
            if o.exemplar_row is None and not any(e.id == f"no-exemplar-{reg.id}" for e in excs):
                excs.append(PlanException(f"no-exemplar-{reg.id}", "blocking", "unsupported",
                                          f"every row of {reg.sheet} region {reg.id} is removed: the new rows would "
                                          "have no row to take their links from", region_id=reg.id))
        d = {"op": "insert_rows" if o.kind == "insert" else "delete_rows", "sheet": o.sheet, "at": o.at,
             "count": o.count, "reason": o.reason}
        if o.kind == "delete":
            auth, why = del_auth.get((o.sheet, o.at), ([], {}))
            d["region_id"] = o.region_id
            d["authorized_cells"] = auth
            d["authorization"] = why
        if o.kind == "insert":
            d["exemplar_row"] = o.exemplar_row
            if o.extension:
                d["extensions"] = [o.extension]
            d["region_id"] = o.region_id
        ops.append(d)

    # ---- 3. values (final coordinates) ----------------------------------------------------------
    missing_seeds: set[tuple[str, int, int]] = set()   # reference coordinates
    missing_final: list[str] = []
    expected = {"regions": {}, "missing_cells": [], "written": {}}

    def fin(sheet, row):
        return mapper.final(sheet, row)

    def guard_cell(sheet, r, c):
        sd = ref_model.by_name.get(sheet)
        ci = sd.cells.get((r, c)) if sd else None
        if sd is not None and sd.protected and (ci is None or ci.locked):
            excs.append(PlanException(f"locked-{sheet}-{r}-{c}", "blocking", "protected",
                                      f"{sheet}!{cell_name(r, c)} is locked on a protected sheet; IronXL does not "
                                      "bypass protection", [f"{sheet}!{cell_name(r, c)}"]))

    def unknown(sheet, row, frow, col, why):       # a cell left blank: its value is not known
        ops.append(_setv(sheet, frow, col, None, "blank", why))
        missing_seeds.add((sheet, row, col))
        missing_final.append(f"{sheet}!{cell_name(frow, col)}")

    for rm in mappings:
        reg = rm.region
        inputs = [f for f in reg.fields if f.role == "input"]
        sums = {f.id: Decimal(0) for f in inputs}
        mapped_by_row = {}
        absent_rows = {r.row for r in rm.absent}
        conflicted_rows = {r.row for r in rm.conflicted} | {r.row for r in rm.unaddressable}
        renamed = {e.id for e in excs if e.kind == "renamed"}
        unclear = {e.id for e in excs if e.kind == "invalid_value"}
        for m in rm.matches:
            if m.status in ("mapped", "aggregated"):
                mapped_by_row.setdefault(m.target.row, []).append(m)
        for rr in reg.rows:
            frow = fin(reg.sheet, rr.row)
            if frow is None:
                continue
            ms = mapped_by_row.get(rr.row)
            for f in reg.fields if ms and ms[0].note == "reclassified (approved)" else ():
                if f.role == "group":
                    ops.append(_setv(reg.sheet, frow, f.col, ms[0].group, "text", "approved reclassification"))
            for f in reg.fields if ms and rm.binding else ():      # a bound name or grade is data
                names = {str(m.labels.get(f.id) or "").strip() for m in ms}
                old = ref_model.get(reg.sheet, rr.row, f.col)
                if f.id in rm.binding.label_columns and len(names) == 1 and (new := names.pop()) and \
                        new != str(old.value if old is not None else "").strip() and \
                        f"renamed-{reg.id}-{ms[0].key}-{f.id}" not in renamed:     # formulas look the old name up
                    guard_cell(reg.sheet, rr.row, f.col)
                    ops.append(_setv(reg.sheet, frow, f.col, new, "text", "name in the data"))
            for f in inputs:
                cell = f"{reg.sheet}!{cell_name(frow, f.col)}"
                if ms and f.id in (rm.binding.field_map if rm.binding else {}):
                    vals = [m.values.get(f.id) for m in ms]
                    stats = [m.value_status.get(f.id) for m in ms]
                    dates = {m.dates.get(f.id) for m in ms} if f.unit == "date" else set()
                    if len(dates) > 1:          # records of one row giving different dates: no one date to write
                        stats = ["invalid"]
                    if any(s == "invalid" for s in stats):
                        folded = f"unclear-{reg.id}-{f.id}" in unclear or f.unit == "date" and bool(
                            {f"date-order-{reg.id}", f"date-conflict-{rm.binding.table}"} & unclear)
                        if not folded:          # the column's (or the table's dates') one review says why
                            excs.append(PlanException(f"invalid-{cell}", "review", "invalid_value",
                                                      f"unreadable source value "
                                                      f"{[m.raw_values.get(f.id) for m in ms]} for {rr.key} / "
                                                      f"{f.header or f.id}: " + (
                                                          "not a date this field can take" if f.unit == "date" else
                                                          "not one number this field can take (its currency, "
                                                          "scale, percent or decimal mark is unclear, or differs "
                                                          "from the field's)"), [cell], region_id=reg.id))
                        unknown(reg.sheet, rr.row, frow, f.col, "invalid source value")
                        continue
                    if all(v is None for v in vals):
                        if f.unit == "date":
                            pass            # no zero or default date: an explicit null is review
                        elif f.null_policy == "zero":
                            vals = [Decimal(0)]
                        elif f.null_policy == "default" and f.default is not None:
                            vals = [Decimal(str(f.default))]
                        else:
                            excs.append(PlanException(f"null-{cell}", "review", "missing_input",
                                                      f"explicit null for {rr.key} / {f.header or f.id}; no null "
                                                      f"policy approved", [cell], region_id=reg.id, proposal={
                                                          "rule": "region_policies.fields", "region": reg.id,
                                                          "fields": {f.id: {"null_policy": "zero"}}}))
                            unknown(reg.sheet, rr.row, frow, f.col, "explicit null")
                            continue
                    if dates and None not in dates:         # rule D4: the calendar date, written as a date
                        guard_cell(reg.sheet, rr.row, f.col)
                        iso = dates.pop().isoformat()
                        ops.append(_setv(reg.sheet, frow, f.col, iso, "date", f"{ms[0].via} match of '{ms[0].raw_key}'",
                                         lineage=[{"table": m.table, "line": m.line, "field": f.id,
                                                   "raw": None if m.raw_values.get(f.id) is None else
                                                   str(m.raw_values.get(f.id))} for m in ms]))
                        expected["written"][cell] = iso
                        continue
                    if all(v is None for v in vals) and f.unit == "date":
                        excs.append(PlanException(f"null-{cell}", "review", "missing_input",
                                                  f"explicit null for {rr.key} / {f.header or f.id}", [cell],
                                                  region_id=reg.id))
                        unknown(reg.sheet, rr.row, frow, f.col, "explicit null")
                        continue
                    if len(vals) > 1 and any(v is None for v in vals):
                        excs.append(PlanException(f"partial-agg-{cell}", "review", "incomplete_aggregate",
                                                  f"{rr.key} / {f.header or f.id}: {len(vals)} source records are "
                                                  f"summed but {sum(v is None for v in vals)} have no value; the "
                                                  "total would be understated, so it is left unknown",
                                                  [cell], region_id=reg.id))
                        unknown(reg.sheet, rr.row, frow, f.col, "incomplete aggregate")
                        continue
                    total = sum((v for v in vals if v is not None), Decimal(0))
                    guard_cell(reg.sheet, rr.row, f.col)
                    ops.append(_setv(reg.sheet, frow, f.col, str(total), "number",
                                     f"{ms[0].via} match of '{ms[0].raw_key}'",
                                     lineage=[{"table": m.table, "line": m.line, "field": f.id,
                                               "raw": None if m.raw_values.get(f.id) is None else str(m.raw_values.get(f.id))}
                                              for m in ms]))
                    sums[f.id] += total
                    expected["written"][cell] = str(total)
                elif rr.row in conflicted_rows:
                    unknown(reg.sheet, rr.row, frow, f.col, "conflicting source records")
                else:
                    pol = reg.absence if (rm.binding is not None and f.id in rm.binding.field_map) else "flag"
                    if pol == "zero":
                        ops.append(_setv(reg.sheet, frow, f.col, "0", "number", "zero-if-absent (approved policy)"))
                        excs.append(PlanException(f"zero-{cell}", "info", "policy_applied",
                                                  f"{rr.key}: absent in source, zero written per approved policy",
                                                  [cell], region_id=reg.id))
                        expected["written"][cell] = "0"
                    elif pol == "carryforward":
                        excs.append(PlanException(f"carry-{cell}", "info", "policy_applied",
                                                  f"{rr.key}: absent in source, prior value carried forward per "
                                                  f"approved policy", [cell], region_id=reg.id))
                        old = ref_model.get(reg.sheet, rr.row, f.col)
                        if old is not None and isinstance(old.value, (int, float)):
                            sums[f.id] += Decimal(repr(old.value))
                    else:
                        unknown(reg.sheet, rr.row, frow, f.col, "missing input: never copy old value or assume zero")
            if rr.row in absent_rows and reg.absence == "flag":
                cells = [f"{reg.sheet}!{cell_name(frow, f.col)}" for f in inputs]
                excs.append(PlanException(f"missing-{reg.id}-{rr.row}", "review", "missing_input",
                                          f"'{rr.key}' ({reg.sheet}) is absent from the new data: marked unknown, "
                                          f"old value not reused", cells, region_id=reg.id,
                                          proposal={"supply": rr.key} if rm.binding is None else
                                          {"supply": rr.key, "or_rule": "region_policies.absence", "region": reg.id,
                                           "options": sorted(ALLOWED["absence"] - {reg.absence})}))
        expected["regions"][reg.id] = {"sheet": reg.sheet, "sums": {k: str(v) for k, v in sums.items()}}

    insert_cursor = defaultdict(int)
    new_hist_rows: list[tuple] = []      # (mirror region, historical field, final row, record match, source region)
    for (key, reg, m, src_reg) in new_rows_plan:
        idx = op_index[key]
        frow = mapper.inserted_rows(idx)[insert_cursor[key]]
        insert_cursor[key] += 1
        op = struct_ops[idx]
        ex_final = mapper.final(op.sheet, op.exemplar_row) if op.exemplar_row else None
        key_field = next(f for f in reg.fields if f.role == "key")
        ops.append(_setv(reg.sheet, frow, key_field.col, str(m.raw_key), "text", "label of new record"))
        if src_reg is not None and not {r.key for r in reg.rows} & {r.key for r in src_reg.rows}:
            excs.append(PlanException(f"code-line-{reg.sheet}-{frow}", "review", "new_unmapped",
                                      f"new line on {reg.sheet} is labelled '{m.raw_key}', but its lines are names, "
                                      f"not the codes of {src_reg.sheet}; name it by hand",
                                      [f"{reg.sheet}!{cell_name(frow, key_field.col)}"],
                                      region_id=reg.id))
        if src_reg is None:
            for f in reg.fields:
                if f.role == "group" and m.group:
                    ops.append(_setv(reg.sheet, frow, f.col, m.group, "text", "category of new record"))
                elif f.role == "label" and str(m.labels.get(f.id) or "").strip():
                    ops.append(_setv(reg.sheet, frow, f.col, str(m.labels[f.id]).strip(), "text", "name of new record"))
                elif f.role == "input" and rm_has(f.id, mappings, reg):
                    v = m.values.get(f.id)
                    cell = f"{reg.sheet}!{cell_name(frow, f.col)}"
                    if f.unit == "date" and m.dates.get(f.id) is not None:      # rule D4: written as a date
                        ops.append(_setv(reg.sheet, frow, f.col, m.dates[f.id].isoformat(), "date", "new record",
                                         lineage=[{"table": m.table, "line": m.line, "field": f.id,
                                                   "raw": None if m.raw_values.get(f.id) is None else
                                                   str(m.raw_values.get(f.id))}]))
                        continue
                    if v is None and f.unit != "date" and (f.null_policy == "zero" or f.null_policy == "default" and f.default is not None):
                        v = Decimal(0) if f.null_policy == "zero" else Decimal(str(f.default))     # approved
                    if v is None:
                        ops.append(_setv(reg.sheet, frow, f.col, None, "blank", "new record without value"))
                        missing_final.append(cell)
                        excs.append(PlanException(f"newnull-{cell}", "review", "missing_input",
                                                  f"new record '{m.raw_key}' has no value for {f.header or f.id}",
                                                  [cell], region_id=reg.id))
                    else:
                        ops.append(_setv(reg.sheet, frow, f.col, str(v), "number", "new record",
                                         lineage=[{"table": m.table, "line": m.line, "field": f.id,
                                                   "raw": None if m.raw_values.get(f.id) is None else
                                                   str(m.raw_values.get(f.id))}]))
                        expected["regions"][reg.id]["sums"][f.id] = str(
                            Decimal(expected["regions"][reg.id]["sums"][f.id]) + v)
                        expected["written"][cell] = str(v)
                elif f.role == "formula" and op.exemplar_row:      # a removed exemplar: copied while it stands
                    ops.append({"op": "fill_formula", "sheet": reg.sheet, "row": frow, "col": f.col,
                                **({"from_row": ex_final} if ex_final else {"from_reference_row": op.exemplar_row}),
                                "reason": f"repeat pattern {f.pattern}"})
            excs.append(PlanException(f"inserted-{reg.id}-{m.key}", "info", "inserted",
                                      f"new record '{m.raw_key}' inserted into {reg.sheet} at row {frow}",
                                      [f"{reg.sheet}!{cell_name(frow, key_field.col)}"], region_id=reg.id))
        else:
            # mirror row: link to the record's final row in the source region
            src_key = (src_reg.sheet, next(k for (k, rg, mm, mo) in new_rows_plan if mm is m and mo is None)[1])
            order = [mm for (k, rg, mm, mo) in new_rows_plan if k == src_key and mo is None].index(m)
            src_final = mapper.inserted_rows(op_index[src_key])[order]
            for f in reg.fields:
                if f.role == "link" and ex_final:
                    ops.append({"op": "link_formula", "sheet": reg.sheet, "row": frow, "col": f.col,
                                "from_row": ex_final, "target_row": src_final,
                                "reason": f"link to {src_reg.sheet} row {src_final}"})
                elif f.role == "formula" and ex_final:
                    ops.append({"op": "fill_formula", "sheet": reg.sheet, "row": frow, "col": f.col,
                                "from_row": ex_final, "reason": f"repeat pattern {f.pattern}"})
                elif f.role == "historical":
                    new_hist_rows.append((reg, f, frow, m, src_reg))
    pattern = {(c.sheet, c.row, c.col): c.pattern for c in bp.cells if c.pattern}
    for o in struct_ops:          # the row after rows inserted mid-region: its pattern re-applied ('=F{r-1}+E{r}')
        reg = regions.get(o.region_id)
        nxt = fin(o.sheet, o.at) if o.kind == "insert" and reg and reg.first_row < o.at <= reg.last_row else None
        for f in reg.fields if nxt and o.exemplar_row else ():
            if f.role == "formula" and pattern.get((o.sheet, o.at, f.col)) == f.pattern:
                ops.append({"op": "fill_formula", "sheet": o.sheet, "row": nxt, "col": f.col,
                            "from_row": mapper.final(o.sheet, o.exemplar_row), "reason": f"repeat pattern {f.pattern}"})
            elif f.role == "formula":
                excs.append(PlanException(f"after-insert-{o.sheet}-{o.at}-{f.col}", "review", "uncovered_insert",
                                          f"{o.sheet}!{cell_name(nxt, f.col)}, below rows inserted mid-region, does "
                                          f"not repeat its column's pattern; check what it reads",
                                          [f"{o.sheet}!{cell_name(nxt, f.col)}"], region_id=reg.id))

    # ---- 4. comparative (historical) columns ----------------------------------------------------------
    # A comparative column labelled FY(Y) must hold FY(Y) data, and nothing else. After relabelling, a column
    # learned as FY(Yf) is labelled FY(Yf + delta); its data must come from a source *for that period*:
    # a reference column whose learned period equals it, or a history dataset supplied for it.
    ref_period, tgt, shift, texts, series, relabels = _labels(bp, period)
    recs = {f"{c.sheet}!{c.ref}": c for c in bp.cells}
    rolls = bool(shift) and (tgt[0] != ref_period or any(v not in (None, texts[r]) for r, v in relabels.items()))
    # a roll to a quarter or month: comparatives are not shifted (only years are), so they are review
    sub_roll = rolls and tgt[1] != "Y" and bp.period.confidence >= 0.9
    # no relabel (section 5), no roll-forward: a column keeps its label, so it keeps its data
    delta = tgt[0] - ref_period if rolls and tgt[1] == "Y" and bp.period.confidence >= 0.9 else 0
    hist_headers_frozen: set[str] = set()
    expected["historical"] = []
    for reg in bp.regions:
        for f in reg.fields:
            if f.role != "historical":
                continue
            pol = _hist_policy(bp, reg, f)
            header_cell = f"{reg.sheet}!{cell_name(reg.header_row, f.col)}" if reg.header_row else None
            fy = int(f.period) if (f.period or "").isdigit() else None
            if pol in (None, "retain"):
                if header_cell:
                    hist_headers_frozen.add(header_cell)
                if pol is None:
                    excs.append(PlanException(f"hist-{reg.id}-{f.id}", "review", "historical_policy",
                                              f"historical column '{f.header}' in {reg.sheet} has no approved policy; "
                                              "values and header retained unchanged", [header_cell] if header_cell else [],
                                              region_id=reg.id,
                                              proposal={"rule": "historical", "key": f"{reg.id}:{f.id}",
                                                        "options": ["rollforward", "retain", "clear"]}))
                expected["historical"].append(_hist_expect(reg, f, fin, header_cell, fy, fy, "reference-retained",
                                                           pol or "unresolved", frozen=True))
                continue
            label = fy + delta if fy is not None else None
            if sub_roll and pol != "clear":
                excs.append(PlanException(f"hist-period-{reg.id}-{f.id}", "review", "historical_period",
                                          f"comparative column '{f.header}' in {reg.sheet}: rolling to {name(tgt)} "
                                          "cannot shift a comparative column exactly; left unchanged",
                                          [header_cell] if header_cell else [], region_id=reg.id))
                if header_cell:
                    hist_headers_frozen.add(header_cell)
                continue
            if pol == "clear":
                for rr in reg.rows:
                    frow = fin(reg.sheet, rr.row)
                    if frow is not None:
                        ops.append(_setv(reg.sheet, frow, f.col, None, "blank", "historical cleared per policy"))
                expected["historical"].append(_hist_expect(reg, f, fin, header_cell, label, None, "cleared", pol))
                continue
            # rollforward
            if fy is None or (delta and header_cell not in set(bp.period.cells)):
                excs.append(PlanException(f"hist-period-{reg.id}-{f.id}", "review", "historical_period",
                                          f"comparative column '{f.header}' in {reg.sheet}: its period label could not "
                                          "be identified, so its data cannot be matched to a period; left unchanged",
                                          [header_cell] if header_cell else [], region_id=reg.id))
                if header_cell:
                    hist_headers_frozen.add(header_cell)
                continue
            if delta == 0:
                expected["historical"].append(_hist_expect(reg, f, fin, header_cell, fy, fy, "reference-retained", pol))
                continue
            src = _hist_source(reg, f, label, regions, hist_values)
            alt = _hist_source(reg, f, label, regions, {}) if src and src["kind"] == "dataset" else None
            written = 0
            total = _like(f, [x for x in reg.fields if x.role == "formula"])
            if src is None and str(label) in hist_values:     # supplied: what it lacks is the column, not the year
                excs.append(PlanException(f"hist-missing-{reg.id}-{f.id}", "review", "historical_unavailable",
                                          f"comparative column '{f.header}' in {reg.sheet} becomes FY{label}; the "
                                          f"FY{label} history given has no column for it" + (
                                              f": this period's '{total[0].header}' is a formula total, and history "
                                              "supplies data, not totals" if len(total) == 1 else "") +
                                          ". Cells left blank, never filled from another year",
                                          [header_cell] if header_cell else [], region_id=reg.id))
            elif src is None:
                excs.append(PlanException(f"hist-missing-{reg.id}-{f.id}", "review", "historical_unavailable",
                                          f"comparative column '{f.header}' in {reg.sheet} becomes FY{label}, but no "
                                          f"FY{label} data is available (" + (
                                              f"the reference's FY{label} columns are not headed like it"
                                              if f"FY{label}" in _ref_periods(reg) else
                                              f"the reference holds {_ref_periods(reg)}") +
                                          f"); supply it with history={{'{label}': [...]}} / "
                                          f"--history {label}=FILE. Cells left blank, never filled from another year",
                                          [header_cell] if header_cell else [], region_id=reg.id,
                                          proposal={"supply_history": str(label)}))
            for rr in reg.rows:
                frow = fin(reg.sheet, rr.row)
                if frow is None:
                    continue
                cell = f"{reg.sheet}!{cell_name(frow, f.col)}"
                val, prov = (None, None) if src is None else _hist_value(bp, src, reg, rr, ref_eval, ref_model, regions)
                rv = alt and _hist_value(bp, alt, reg, rr, ref_eval, ref_model, regions)[0]
                if val is not None and rv is not None and Decimal(val) != Decimal(rv):     # two FY(label)s disagree
                    excs.append(PlanException(f"hist-conflict-{cell}", "review", "historical_conflict",
                                              f"FY{label} '{rr.key}': {src['label']} gives {val} but the reference "
                                              f"workbook {rv}; left blank", [cell], region_id=reg.id))
                    val, src_note = None, False
                else:
                    src_note = src is not None
                if val is None:
                    unknown(reg.sheet, rr.row, frow, f.col,
                            f"FY{label} comparative unavailable" + (f" for '{rr.key}'" if src else ""))
                    if src_note:
                        excs.append(PlanException(f"hist-gap-{cell}", "review", "historical_unavailable",
                                                  f"no FY{label} value for '{rr.key}' in {src['label']}; left blank",
                                                  [cell], region_id=reg.id))
                    continue
                ops.append(_setv(reg.sheet, frow, f.col, str(val), "number", f"FY{label} comparative from "
                                 f"{src['label']}") | {"provenance": dict(prov, period=str(label))})
                expected["written"][cell] = str(val)
                written += 1
            for (mreg, mf, frow, m, src_reg) in new_hist_rows:
                if mreg.id != reg.id or mf.id != f.id:
                    continue
                cell = f"{reg.sheet}!{cell_name(frow, f.col)}"
                val, prov = (None, None)
                if src is not None and src["kind"] == "dataset":
                    val, prov = _hist_lookup(src, keyers(bp, mreg, period)[1](m.raw_key))
                if val is None:
                    excs.append(PlanException(f"nohist-{reg.id}-{m.key}-{f.id}", "info", "no_comparative",
                                              f"no FY{label} comparative for new line '{m.raw_key}'"
                                              f"{'' if src is None else ' in ' + src['label']}; left blank",
                                              [cell], region_id=reg.id))
                    continue
                ops.append(_setv(reg.sheet, frow, f.col, str(val), "number", f"FY{label} comparative from "
                                 f"{src['label']}") | {"provenance": dict(prov, period=str(label))})
                expected["written"][cell] = str(val)
            expected["historical"].append(_hist_expect(reg, f, fin, header_cell, label,
                                                       label if src is not None else None,
                                                       src["label"] if src else "unavailable", pol))
    for (mreg, mf, frow, m, src_reg) in new_hist_rows:
        if _hist_policy(bp, mreg, mf) != "rollforward" or delta == 0:
            excs.append(PlanException(f"nohist-{mreg.id}-{m.key}-{mf.id}", "info", "no_comparative",
                                      f"no comparative for new line '{m.raw_key}' (column '{mf.header}'); left blank",
                                      [f"{mreg.sheet}!{cell_name(frow, mf.col)}"], region_id=mreg.id))

    # ---- 5. period relabel -----------------------------------------------------------------------------
    if period:
        if tgt is None or ref_period is None:
            excs.append(PlanException("period-unknown", "review", "period",
                                      f"cannot relabel to period {period!r}: reference period not detected or the "
                                      "period is not a year, quarter or month ('2026', 'Q1 2026', 'Dec 2026')"))
        for ref_cell in sorted(r for r, v in relabels.items() if v is None):     # finer, or not shifted exactly
            excs.append(PlanException(f"relabel-{ref_cell}", "review", "period", f"{ref_cell} ({texts[ref_cell]!r}) " + (
                f"holds '{unread(texts[ref_cell])}', a sub-year marker no rule reads: it is not rolled to {period!r}"
                if unread(texts[ref_cell]) else
                f"names a date that cannot be moved to {period!r} exactly (under a quarter or month, only the first "
                "or last day of a month moves; a numeric date read two ways must agree)" if any(
                    _moved_date(m, ds, tgt, tgt[0] - ref_period) is None for m, ds in label_dates(texts[ref_cell]))
                else f"is one of a series of quarters or months that cannot be shifted exactly to {period!r} (the "
                "latest month it names is not known, a part of a quarter, or a year beside them)" if series else
                f"names a quarter or month, finer than the period {period!r}: give the period as e.g. "
                f"'{name((tgt[0], next(k for _m, _y, k, _i in tokens(texts[ref_cell]) if k != 'Y'), 1))}'") +
                "; label left unchanged", [ref_cell]))
        if rolls and bp.period.confidence < 0.9:
            excs.append(PlanException("period-unclear", "review", "period",
                                      f"cannot relabel {bp.period.reference} to {period}: the workbook's period labels "
                                      f"({bp.period.confidence:.0%} confidence) do not name one year (and the one "
                                      "before) unambiguously; labels unchanged", list(bp.period.cells)))
        elif rolls:
            dated = [f"{c.sheet}!{c.ref}" for c in bp.cells if c.kind == "d" and (
                f"{c.sheet}!{c.ref}" in bp.period.cells or any(c.sheet == g.sheet and c.row == (
                    g.header_row or g.first_row - 1) for g in bp.regions))]
            if dated:
                excs.append(PlanException("period-dates", "review", "period", f"{len(dated)} header/period cells are "
                                          f"dates ({dated[0]}, ...); dates are not rolled to {period}", dated[:20]))
            mapped = {b.region_id for b in plan.bindings}       # the verifier's rule (historical_provenance)
            may = {(g.sheet, g.header_row, f.col) for g in bp.regions for f in g.fields
                   if f.role == "historical" or g.id in mapped and f.role in ("input", "link", "formula")}
            rolled = []
            why = f"period {bp.period.reference}->{name(tgt)}"
            for ref_cell in bp.period.cells:
                rec = recs.get(ref_cell)
                if ref_cell in hist_headers_frozen or rec is None or rec.kind not in ("n", "s") or \
                        relabels.get(ref_cell, "") is None:
                    continue
                sheet, a1 = ref_cell.rsplit("!", 1)
                r, c = split_cell(a1)
                frow = fin(sheet, r)
                if frow is None:
                    continue
                if rec.kind == "n":
                    y = str(int(rec.value))
                    ops.append(_setv(sheet, frow, c, shift.get(y, y), "number", why))
                else:
                    new = relabels[ref_cell]
                    below = ref_model.get(sheet, r + 1, c)
                    if YEAR_RE.search(str(rec.value)) and below is not None and below.kind == "n" and \
                            new != rec.value and (sheet, r, c) not in may:
                        excs.append(PlanException(f"relabel-{ref_cell}", "review", "historical_period",
                                                  f"{ref_cell} ({rec.value!r}) labels typed values that are neither "
                                                  "rolled forward nor mapped; label left unchanged", [ref_cell]))
                        continue
                    ops.append(_setv(sheet, frow, c, new, "text", why))
                rolled.append((sheet, r, c))
            # period date cells: a typed date outside every region naming a date of a period label, or approved as
            # one (role_overrides 'period_date'); moved as the labels' dates are (roll_date). Others are kept
            # constants (a loan's start on 1 Jan is no period's)
            named = {d for t in texts.values() for _m, ds in label_dates(t) if len(ds) == 1 for d in ds}
            inside = {(g.sheet, r) for g in bp.regions for r in range(
                min(g.first_row, g.header_row or g.first_row), g.last_row + 1)}
            for c in bp.cells:
                when = dt.datetime.fromisoformat(str(c.value)) if c.kind == "d" else None
                if when is None or (c.sheet, c.row) in inside or when.date() not in named and \
                        bp.rules.role_overrides.get(f"{c.sheet}!{c.ref}") != "period_date" or \
                        (frow := fin(c.sheet, c.row)) is None:
                    continue
                new = roll_date(when.date(), tgt, tgt[0] - ref_period)
                if new is None:
                    dated.append(f"{c.sheet}!{c.ref}")
                    excs.append(PlanException(f"period-date-{c.sheet}!{c.ref}", "review", "period",
                                              f"{c.sheet}!{c.ref} ({when.date()}) marks the period, but is neither the "
                                              f"first nor the last day of its month: it cannot be moved to {period} "
                                              "exactly; left unchanged", [f"{c.sheet}!{c.ref}"]))
                    continue
                new = dt.datetime.combine(new, when.time())
                ops.append(_setv(c.sheet, frow, c.col, new.isoformat() if when.time() != dt.time() else new.date().isoformat(),
                                 "date", why))
            excs += _kept_constants(bp, ref_model, ops, fin, rolled, set(dated), mapped)
            # any other typed date of the reference year outside every region (rule T): kept, for review
            kept = {r for e in excs if e.kind == "stale_constant" for r in e.refs} | set(dated)
            written = {(o["sheet"], o["row"], o["col"]) for o in ops if o["op"] == "set_value"}
            for c in bp.cells:
                when, loc = dt.datetime.fromisoformat(str(c.value)) if c.kind == "d" else None, f"{c.sheet}!{c.ref}"
                if when is None or (c.sheet, c.row) in inside or str(when.year) != bp.period.reference or loc in kept or (
                        c.sheet, fin(c.sheet, c.row), c.col) in written or bp.rules.role_overrides.get(loc):
                    continue
                excs.append(PlanException(f"kept-{loc}", "review", "stale_constant",
                                          f"{loc} ({when.date()}) is a date of {bp.period.reference} and nothing writes "
                                          "it: last period's date would stand for this one. Supply it, approve it as the "
                                          "period's date ('period_date'), which rolls it, or as an assumption that "
                                          "carries over", [loc], proposal={
                                              "rule": "role_overrides", "role_overrides": {loc: "assumption"},
                                              "options": {loc: ["assumption", "period_date"]}}))
    else:
        excs.append(PlanException("period-none", "info", "period", "no period supplied; period labels unchanged"))

    # ---- 6. incomplete outputs ------------------------------------------------------------------------
    graph = DependencyGraph()
    for fs, fr, fc, ci in ref_model.formula_cells():
        graph.add(analyse_formula((fs, fr, fc), ci.formula or "", ref_model.defined_name))
    affected = graph.downstream(missing_seeds)
    incomplete = []
    for (s, r, c) in sorted(affected):
        fr = fin(s, r)
        if fr is not None:
            incomplete.append(f"{s}!{cell_name(fr, c)}")
    plan.incomplete = sorted(set(missing_final)) + incomplete
    if incomplete:
        excs.append(PlanException("incomplete-outputs", "review", "incomplete_output",
                                  f"{len(incomplete)} dependent output(s) are incomplete because inputs are missing",
                                  incomplete[:50]))

    # ---- 7. finalise ---------------------------------------------------------------------------------
    expected["missing_cells"] = sorted(set(missing_final))
    expected["columns"] = columns
    expected["accounting"] = _value_accounting(all_tables, plan.ledger, columns)
    expected["row_counts"] = {}
    for reg in bp.regions:
        n_del = sum(1 for rr in reg.rows if fin(reg.sheet, rr.row) is None)
        n_new = sum(1 for (k, rg, mm, mo) in new_rows_plan if rg.id == reg.id)
        expected["row_counts"][reg.id] = len(reg.rows) - n_del + n_new
    plan.expected = expected
    plan.operations = ops
    plan.exceptions = _dedupe(excs)
    plan.row_maps = {s: [[o["at"], o["count"] if o["op"] == "insert_rows" else -o["count"]]
                         for o in ops if o["op"] in ("insert_rows", "delete_rows") and o["sheet"] == s]
                     for s in struct_sheets}
    return plan


_PREFLIGHT: tuple[str, list[str]] = ("", [])     # the last (reference + operations digest, refusals): one entry


def _unwritable_expansions(bundle: Bundle, excs: list[PlanException]) -> None:
    """An expansion is proposed only where the writer would add the row: the dry run of one row inserted after the
    region's last (as a new record goes) decides."""
    regions, refused = {r.id: r for r in bundle.blueprint.regions}, {}
    for e in excs:
        reg = regions.get(e.region_id or "")
        if reg is None or (e.proposal or {}).get("rule") != "region_policies.expansion":
            continue
        if reg.id not in refused:
            ext = {"sheet": reg.sheet, "first": reg.first_row, "last": reg.last_row, "col_lo": reg.col_lo,
                   "col_hi": reg.col_hi, "count": 1}
            refused[reg.id] = _preflight(bundle.reference, [{
                "op": "insert_rows", "sheet": reg.sheet, "at": reg.last_row + 1, "count": 1, "reason": "dry run",
                "exemplar_row": reg.last_row, "extensions": [ext], "region_id": reg.id}])
        if refused[reg.id]:
            e.proposal = None
            e.message += f"; expansion is not proposed, a new row could not be written: {refused[reg.id][0]}"


def _preflight(reference: bytes, ops: list[dict]) -> list[str]:
    """``writer.recreate.preflight``, memoised: a plan is re-derived (recreate, verify) with the same edits."""
    global _PREFLIGHT
    from ..writer.recreate import preflight
    key = hashlib.sha256(reference).hexdigest() + hashlib.sha256(json.dumps(ops, sort_keys=True, default=str)
                                                                  .encode()).hexdigest()
    k, refusals = _PREFLIGHT                       # one read: plans run in threads (batch, UI)
    if k != key:
        refusals = preflight(reference, ops)
        _PREFLIGHT = (key, refusals)
    return list(refusals)


def _hist_policy(bp, reg: Region, f) -> str | None:
    return (bp.rules.historical.get(f"{reg.id}:{f.id}") or bp.rules.region_policies.get(reg.id, {})
            .get("fields", {}).get(f.id, {}) or {}).get("policy") or \
        bp.rules.region_policies.get(reg.id, {}).get("historical")


def rolled_labels(bp, period) -> dict[str, str | None]:
    """The text period labels of blueprint ``bp`` ('Sheet!A1': new text) as a plan for ``period`` writes them; None
    for a label left unchanged for review; {} when the period or the reference year is not known. A field whose
    header is one of them binds by its rolled header (rule B)."""
    return _labels(bp, period)[-1]


def _labels(bp, period):
    """(reference year, target (year, kind, index), year shift, {cell: label text}, series?, {cell: rolled text})."""
    ref_period = int(bp.period.reference) if (bp.period.reference or "").isdigit() else None
    tgt = parse_period(period) if period else None
    recs = {f"{c.sheet}!{c.ref}": c for c in bp.cells}
    shift = {y: str(int(y) + tgt[0] - ref_period) for y in bp.period.years or (bp.period.reference, bp.period.prior)
             if y} if tgt and ref_period is not None else {}
    texts = {ref: str(recs[ref].value) for ref in bp.period.cells if ref in recs and recs[ref].kind == "s"}
    # a series (the period labels of all sheets name two or more quarters, or two or more months: an axis, a sheet
    # per month, a range 'Jul 2024 - Jun 2025') shifts every label by the plan's delta (rule S)
    named = {(k, i) for t in texts.values() for _m, _y, k, i in tokens(t)}
    series = any(len({i for k, i in named if k == kind}) > 1 for kind in ("Q", "M"))
    step = _series_step(texts.values(), tgt) if series and tgt and tgt[1] != "Y" else None
    relabels = {ref: _roll_label(t, shift, tgt, series, step, tgt[0] - ref_period) for ref, t in texts.items()} \
        if shift else {}
    return ref_period, tgt, shift, texts, series, relabels


def _series_step(texts, tgt: tuple) -> int | None:
    """A series under a quarter or month plan: the plan period minus the reference period at the plan's grain, in
    quarters or months. The reference is the latest quarter named (or the quarter of the latest month named) under
    a quarter plan; the latest month named under a month plan, None (not known) if only quarters are named."""
    named = [(y, k, i) for t in texts for _m, y, k, i in tokens(t) if k != "Y"]
    if tgt[1] == "Q":
        return tgt[0] * 4 + tgt[2] - 1 - max(y * 4 + (i - 1 if k == "Q" else (i - 1) // 3) for y, k, i in named)
    months = [y * 12 + i - 1 for y, k, i in named if k == "M"]
    return tgt[0] * 12 + tgt[2] - 1 - max(months) if months else None


def _roll_label(text: str, shift: dict, tgt: tuple, series: bool, step: int | None = None,
                years: int = 0) -> str | None:
    """A period label rolled to period ``tgt``: each full date in it by ``roll_date`` (``years``: the year delta of
    a year plan), its other text by ``_roll_text``. None if a date cannot be moved exactly (a numeric date read
    two ways that roll apart, a day neither first nor last of its month under a quarter or month plan)."""
    if unread(text):                # 'H2 2025', 'P12', 'Week 52', 'Dezember 2025': never rolled
        return None
    out, pos = [], 0
    for m, ds in label_dates(text):
        new, seg = _moved_date(m, ds, tgt, years), _roll_text(text[pos:m.start()], shift, tgt, series, step)
        if new is None or seg is None:
            return None
        out += [seg, new]
        pos = m.end()
    tail = _roll_text(text[pos:], shift, tgt, series, step)
    return None if tail is None else "".join(out) + tail


def _moved_date(m, ds, tgt: tuple, years: int) -> str | None:
    """Date ``m`` of a label (the dates ``ds`` it can be) written moved to ``tgt``; None unless exactly one."""
    new = {write_date(m, d, r) if (r := roll_date(d, tgt, years)) else None for d in ds}
    return new.pop() if len(new) == 1 and None not in new else None


def _roll_text(text: str, shift: dict, tgt: tuple, series: bool, step: int | None = None) -> str | None:
    """A period label rolled to period ``tgt`` (year, kind, index): its years by the year delta (``shift``); a
    quarter becomes the target's quarter (a month target's quarter), a month the target's month, in their own style
    ('Q4 2025' -> 'Q1 2026', 'Dec-25' -> 'Jan-26'). None if it names a quarter or month finer than ``tgt`` (a
    quarter under a year, a month under a year or a quarter). The labels of a ``series`` keep their own quarters and
    months, shifted by the plan's delta: under a year plan its years; under a quarter or month plan ``step``
    quarters or months (a quarter by step / 3 under a month plan, a month by 3 * step under a quarter plan). None
    if that is not exact: no step, a part of a quarter, or a year beside the tokens (by which delta?)."""
    def years(seg):
        seg = _shift_years(seg, shift)
        return SHORT_YEAR.sub(lambda mm: mm.group(1) + shift.get("20" + mm.group(2), mm.group(2))[-2:], seg)
    moved = series and tgt[1] != "Y"
    out, pos = [], 0
    for m, y, kind, i in tokens(text):
        if kind == "Y":         # a year: by the year delta (beside a series' moved quarters or months: by which?)
            if moved:
                return None
            out += [years(text[pos:m.start()]), roll_token(m, kind, None, int(shift.get(str(y), y)))]
            pos = m.end()
            continue
        if not series and (kind == "Q" and tgt[1] == "Y" or kind == "M" and tgt[1] != "M"):
            return None
        if moved:
            n = None if step is None else step * 3 if kind == "M" and tgt[1] == "Q" else \
                step // 3 if kind == "Q" and tgt[1] == "M" and step % 3 == 0 else \
                None if kind == "Q" and tgt[1] == "M" else step
            if n is None or years(text[pos:m.start()]) != text[pos:m.start()]:
                return None
            per = 4 if kind == "Q" else 12
            ny, ni = divmod(y * per + i - 1 + n, per)
            out += [text[pos:m.start()], roll_token(m, kind, ni + 1, ny)]
        else:
            idx = i if series else tgt[2] if kind == tgt[1] else (tgt[2] - 1) // 3 + 1
            out += [years(text[pos:m.start()]), roll_token(m, kind, idx, int(shift.get(str(y), y)))]
        pos = m.end()
    if moved and years(text[pos:]) != text[pos:]:
        return None
    return "".join(out) + years(text[pos:])


def _shift_years(text: str, shift: dict) -> str:
    def one(m):
        end = split_end(m)
        if end:      # 'FY2025/26' is FY2026, shifted as a whole by that year: 'FY2026/27'
            new = int(shift.get(end, end))
            return f"{new - 1}{m[2]}{str(new)[-len(m[3]):]}"
        return shift.get(m[1], m[1]) + YEAR_RE.sub(lambda y: shift.get(y[1], y[1]), m[0][4:])
    return SPLIT_YEAR.sub(one, text)


def _ref_periods(reg: Region) -> str:
    ps = sorted({f.period for f in reg.fields if f.period})
    return ", ".join(f"FY{p}" for p in ps) or "no labelled periods"


def _hist_expect(reg, f, fin, header_cell, label, source_period, source, policy, frozen=False) -> dict:
    hc = None
    if header_cell and reg.header_row:
        fr = fin(reg.sheet, reg.header_row)
        hc = f"{reg.sheet}!{cell_name(fr, f.col)}" if fr else None
    return {"region": reg.id, "field": f.id, "col": f.col, "header_cell": hc, "learned_period": f.period,
            "label_period": None if label is None else str(label),
            "source_period": None if source_period is None else str(source_period),
            "source": source, "policy": policy, "frozen": frozen}


def _hist_source(reg: Region, f, label: int, regions: dict, hist_values: dict) -> dict | None:
    """Where FY(label) data for this comparative column comes from, or None."""
    if str(label) in hist_values:
        if reg.kind == "mirror":
            lf = next((x for x in reg.fields if x.role == "link"), None)
            src_reg = regions.get(reg.source_region) if reg.source_region else None
            if lf is None or src_reg is None:
                return None
            sf = next((x for x in src_reg.fields if x.col == lf.link_col and x.role == "input"), None)
            vals = hist_values[str(label)].get(src_reg.id)
            if sf is None or vals is None:
                return None
            return {"kind": "dataset", "label": f"FY{label} history data ({vals['table']})", "values": vals,
                    "field": sf.id, "sign": lf.link_sign, "link_field": lf, "source_region": src_reg.id}
        vals = hist_values[str(label)].get(reg.id)
        cur = _like(f, [x for x in reg.fields if x.role == "input"])
        if vals is not None and len(cur) == 1:
            return {"kind": "dataset", "label": f"FY{label} history data ({vals['table']})", "values": vals,
                    "field": cur[0].id, "sign": 1, "link_field": None, "source_region": reg.id}
        return None
    same = _like(f, [x for x in reg.fields if x.period == str(label) and x.role in ("link", "input", "historical")])
    if len(same) == 1:
        g = same[0]
        return {"kind": "reference", "label": f"reference column {g.header or g.id} (FY{label})", "field_spec": g}
    return None


def _targets(bp, bindings, col: str) -> bool:
    """Whether a source column is headed as a field of a region it is bound to, but for the period: it holds that
    field's data, so ignoring it is never proposed."""
    regs = {r.id: r for r in bp.regions}
    return any(_unperiod(f.header) == _unperiod(col) for b in bindings if b.region_id in regs for f in regs[b.region_id].fields
               if f.role in ("input", "historical"))


def _like(f, fields: list) -> list:
    """``fields``, or if several, those headed as ``f`` but for the period ('Actual FY2025' for 'Actual FY2024')."""
    return fields if len(fields) < 2 else [x for x in fields if _unperiod(x.header) == _unperiod(f.header)]


def _unperiod(header) -> str:
    """A header's words without its period: 'Actual FY2025', 'actual_2026' -> 'actual'."""
    return re.sub(r"(?<![a-z])(?:(?:fy|cy) ?'?)?(?:19|20)\d\d(?!\d)|[^a-z]+", "", str(header or "").casefold())


def _hist_value(bp, src: dict, reg: Region, rr, ref_eval, ref_model, regions) -> tuple:
    if src["kind"] == "reference":
        g = src["field_spec"]
        try:
            val = ref_eval.value(reg.sheet, rr.row, g.col)
        except Exception:
            return None, None
        if isinstance(val, bool) or not isinstance(val, (int, float)):
            return None, None
        d = Decimal(repr(val)) if isinstance(val, float) else Decimal(val)
        d = d.normalize() if d == d.to_integral_value() else d
        return _dec_str(d), {"source": "reference", "cell": f"{reg.sheet}!{cell_name(rr.row, g.col)}"}
    key, kreg = rr.key, reg
    if reg.kind == "mirror":
        from ..infer.regions import link_target
        lf = src["link_field"]
        ci = ref_model.get(reg.sheet, rr.row, lf.col)
        lt = link_target(ci.formula, reg.sheet) if ci is not None and ci.formula else None
        sreg = regions[src["source_region"]]
        if lt:
            srow = next((x for x in sreg.rows if x.row == lt[1]), None)
            key, kreg = (srow.key, sreg) if srow else (key, reg)
    return _hist_lookup(src, keyers(bp, kreg, None)[0](key))


def _hist_lookup(src: dict, nkey: str | None) -> tuple:
    rec = src["values"]["by_key"].get(nkey) if nkey else None
    if rec is None or rec["values"].get(src["field"]) is None:
        return None, None
    v = rec["values"][src["field"]] * src["sign"]
    return _dec_str(v), {"source": "dataset", "table": rec["table"], "line": rec["line"], "key": rec["raw_key"],
                         "field": src["field"], "sign": src["sign"]}


def _dec_str(d: Decimal) -> Decimal:
    if d == d.to_integral_value():
        return d.quantize(Decimal(1))
    return d.normalize()


def _history_values(bp, history: dict, policy: str, model=None):
    """Map each history dataset with the same bindings/rules as current data -> values by region and key."""
    out: dict[str, dict] = {}
    ledger_all, excs_all, binds_all = [], [], []
    for year in sorted(history):
        tabs = history[year]
        hb, he = bind(bp, tabs, year)
        hm, hl, he2 = match_records(bp, tabs, hb, policy, model=model)
        for e in he + he2:
            if e.kind in ("conflict", "ambiguous", "invalid_value", "unbound_table"):  # a missing field: a gap where used
                e.id = f"h{year}-{e.id}"
                e.message = f"[FY{year} history] {e.message}"
                excs_all.append(e)
        for le in hl:
            le.note = (le.note + "; " if le.note else "") + f"FY{year} history"
        ledger_all += hl
        for b in hb:
            b.evidence.append(f"history period {year}")
        binds_all += hb
        per_region = {}
        for rm in hm:
            if rm.binding is None:
                continue
            by_key = {}
            wk, sk = keyers(bp, rm.region, year)
            for m in rm.matches:
                if m.status in ("mapped", "new"):
                    k = wk(m.target.key) if m.target else sk(m.raw_key)
                    by_key[k] = {"values": dict(m.values), "table": m.table, "line": m.line,
                                 "raw_key": None if m.raw_key is None else str(m.raw_key)}
            per_region[rm.region.id] = {"table": rm.binding.table, "by_key": by_key}
        out[year] = per_region
    return out, ledger_all, excs_all, binds_all


_TYPED_FORMULA = re.compile(r"=?[\d\s.+\-*/^()%]+")     # '=12*6250', '=-75000': a value typed as a formula


def _kept_constants(bp, ref_model, ops, fin, rolled, dated, fed) -> list[PlanException]:
    """Typed numbers and dates (also a formula of numbers only, '=12*6250') outside every region row (or the inputs
    of a region no data feeds, directly or as the mirror of one: ``fed`` are the bound regions) under a period
    label now rolled (its column below it, its row right of it, or, a title, its sheet), that nothing writes: last
    period's value would stand for the new one. Review, unless an approved rule makes the cell an assumption (header
    dates: reported as such, ``dated``)."""
    rows = {(g.sheet, rr.row) for g in bp.regions for rr in g.rows}
    unfed = {(g.sheet, rr.row, f.col) for g in bp.regions if g.id not in fed and g.source_region not in fed
             for rr in g.rows for f in g.fields if f.role == "input"}
    sv = {(o["sheet"], o["row"], o["col"]) for o in ops if o["op"] == "set_value"}
    out, seen = [], set(dated)
    for sheet, r, c in rolled:
        sd = ref_model.by_name.get(sheet)
        cells = [(rr, cc) for (rr, cc), ci in sd.cells.items() if ci.kind in ("n", "d") or ci.kind == "f" and
                 _TYPED_FORMULA.fullmatch(ci.formula or "")] if sd else []
        scope = [x for x in cells if x[1] == c and x[0] > r] or [x for x in cells if x[0] == r and x[1] > c] or cells
        numbered = set()        # a schedule's numbering (1, 2, 3 ... down its rows) holds no period's value
        for rr, cc in cells:
            n, run = sd.cells[(rr, cc)].value, [(rr, cc)]
            if n in (0, 1) and getattr(sd.cells.get((rr - 1, cc)), "value", None) != n - 1:
                while getattr(nx := sd.cells.get((rr + len(run), cc)), "kind", "") == "n" and nx.value == n + len(run):
                    run.append((rr + len(run), cc))
                numbered.update(run if len(run) > 1 else ())
        kept = [loc for rr, cc in sorted(set(scope) - numbered) if (loc := f"{sheet}!{cell_name(rr, cc)}") not in seen
                and ((sheet, rr) not in rows or (sheet, rr, cc) in unfed) and loc not in bp.period.cells and (fr := fin(sheet, rr)) is not None and
                (sheet, fr, cc) not in sv and bp.rules.role_overrides.get(loc) != "assumption"]
        seen.update(kept)
        if kept:
            dates = [loc for loc in kept if sd.cells[split_cell(loc.rsplit("!", 1)[1])].kind == "d"]
            out.append(PlanException(f"kept-{sheet}!{cell_name(r, c)}", "review", "stale_constant",
                                     f"{len(kept)} typed value(s) ({', '.join(kept[:4])}{', ...' if len(kept) > 4 else ''})"
                                     f" sit under the period label {sheet}!{cell_name(r, c)}, now rolled, and nothing "
                                     "writes them: last period's values would stand for this one. Supply them, or "
                                     "approve them as assumptions that carry over" + (
                                         f"; a date ({', '.join(dates[:4])}) may instead be approved as the period's "
                                         "date ('period_date'), which rolls it" if dates else ""), kept,
                                     proposal={"rule": "role_overrides", "role_overrides": dict.fromkeys(
                                         kept, "assumption")} | ({"options": dict.fromkeys(
                                             dates, ["assumption", "period_date"])} if dates else {})))
    return out


def _column_dispositions(bp, tables: list[Table], bindings, raised, ledger) -> tuple[dict, list[PlanException]]:
    """Every source column is consumed by a binding, excluded by an approved rule, empty, or unresolved. Ignoring
    is not proposed for a column another exception names (a field binding's candidate, the periods that tell a
    long-format conflict's records apart): the proposals would contradict each other."""
    out, excs = {}, []
    by_table = {}
    for b in bindings:
        by_table.setdefault(b.table, []).append(b)
    named = defaultdict(set)
    for e in raised:
        if (e.proposal or {}).get("field"):
            for b in bindings:
                if b.region_id == e.region_id:
                    named[b.table].update(e.proposal.get("candidates") or [])
    clashes = defaultdict(list)
    for le in ledger:
        if le.status == "conflict" and le.target_key is not None:
            clashes[(le.table, le.region_id, le.target_key)].append(le)
    tabs = {t.name: t for t in tables}
    for (tn, rid, _k), ms in clashes.items():
        b = next((x for x in by_table.get(tn, []) if x.region_id == rid), None)
        if b is not None and tn in tabs and len(ms) > 1 and (per := _period_column(tabs[tn], b, ms)):
            named[tn].add(per)
    for t in tables:
        base = t.name.split("@FY")[0]
        excluded = set(bp.rules.ignore_columns.get("*", [])) | set(bp.rules.ignore_columns.get(base, [])) | \
            set(bp.rules.ignore_columns.get(t.name, []))
        uses: dict[str, str] = {}
        for b in by_table.get(t.name, []):
            uses[b.key_column] = "key"
            if b.group_column:
                uses[b.group_column] = "group"
            uses.update((c, "period") for c in b.period_columns)
            uses.update((c, f"label:{fid}") for fid, c in b.label_columns.items())
            for fid, c in b.key_columns.items():
                uses.setdefault(c, f"identity:{fid}")
            for fid, c in b.field_map.items():
                uses[c] = f"field:{b.region_id}:{fid}"
        disp = {}
        for c in t.columns:
            nonnull = sum(1 for r in t.rows if r.get(c) not in (None, ""))
            if c in uses:
                disp[c] = uses[c]
            elif c in excluded:
                disp[c] = "excluded:ignore_columns"
            elif nonnull == 0:
                disp[c] = "empty"
            else:
                disp[c] = "unconsumed"
                if t.name in by_table:
                    excs.append(PlanException(f"unconsumed-{t.name}-{c}", "review", "unconsumed_column",
                                              f"source column '{c}' of {t.name} ({nonnull} values) is not used by any "
                                              "binding; bind it or approve ignore_columns so no data is dropped "
                                              "silently", [f"{t.name}:{c}"],
                                              proposal=None if c in named[t.name] or _targets(
                                                  bp, by_table[t.name], c) else
                                              {"rule": "ignore_columns", "table": base, "column": c}))
        out[t.name] = disp
    return out, excs


def _value_accounting(tables: list[Table], ledger, columns: dict) -> dict:
    """Counts of non-null source values by disposition (consumed / excluded / unresolved)."""
    status = {(e.table, e.line): e.status for e in ledger}
    acc = {}
    for t in tables:
        c = {"consumed": 0, "excluded": 0, "unresolved": 0, "ignored": 0}
        disp = columns.get(t.name, {})
        for row, line in zip(t.rows, t.lines):
            st_ = status.get((t.name, line), "quarantined")
            for col in t.columns:
                if row.get(col) in (None, ""):
                    continue
                d = disp.get(col, "unconsumed")
                if d.startswith("excluded") or d == "empty":
                    c["excluded"] += 1
                elif st_ == "ignored":
                    c["ignored"] += 1
                elif d == "unconsumed" or st_ in ("quarantined", "conflict"):
                    c["unresolved"] += 1
                else:
                    c["consumed"] += 1
        acc[t.name] = c
    return acc


def rm_has(fid: str, mappings: list[RegionMapping], reg: Region) -> bool:
    for rm in mappings:
        if rm.region.id == reg.id and rm.binding is not None:
            return fid in rm.binding.field_map
    return False


def _add_insert(inserts, reg: Region, pos: int, reason: str) -> None:
    key = (reg.sheet, pos)
    if key in inserts:
        inserts[key].count += 1
        inserts[key].reason += f"; {reason}"
        if inserts[key].extension:
            inserts[key].extension["count"] = inserts[key].count
        return
    ext = {"sheet": reg.sheet, "first": reg.first_row, "last": reg.last_row, "col_lo": reg.col_lo,
           "col_hi": reg.col_hi, "count": 1} if pos == reg.last_row + 1 else None
    inserts[key] = StructOp(reg.sheet, "insert", pos, 1, exemplar_row=pos - 1, extension=ext, reason=reason,
                            region_id=reg.id)


def _linked(model, mir: Region, src_sheet: str) -> set[int]:
    """The rows of ``src_sheet`` that the mirror section links."""
    return {_link_row(model, mir, rr.row, src_sheet) for rr in mir.rows} - {None}


def _link_row(model, mir: Region, row: int, src_sheet: str) -> int | None:
    from ..infer.regions import link_target
    lf = next((f for f in mir.fields if f.role == "link"), None)
    ci = model.get(mir.sheet, row, lf.col) if lf else None
    lt = link_target(ci.formula, mir.sheet) if ci is not None and ci.formula else None
    return lt[1] if lt and lt[0] == src_sheet else None


def _mirror_rows_linking(model, mir: Region, src_sheet: str, src_row: int) -> list[int]:
    return [rr.row for rr in mir.rows if _link_row(model, mir, rr.row, src_sheet) == src_row]


def _readers(pkg: SafePackage, model) -> list[tuple[str, str, str]]:
    """(home sheet, where, text) of every reference held outside cell formulas: defined names, chart series,
    validation and conditional-format ranges and rules, table ranges."""
    out = [(scope or "", f"name {n}", text) for (n, scope), text in model.names.items()]
    for sp in pkg.sheet_parts():
        if sp["kind"] != "worksheet":
            continue
        for el in pkg.xml(sp["part"]).iter():
            tag = el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""
            if tag in ("dataValidation", "conditionalFormatting") and el.get("sqref"):
                out.append((sp["name"], f"{sp['name']} {tag} {el.get('sqref')}", ",".join(el.get("sqref").split())))
            elif tag in ("formula", "formula1", "formula2") and el.text:
                out.append((sp["name"], f"{sp['name']} rule {el.text}", el.text))
        out += [(sp["name"], f"table {rel['part']}", pkg.xml(rel["part"]).get("ref") or "")
                for rel in pkg.rels(sp["part"]) if rel["type"].endswith("/table") and rel["part"]]
    out += [("", f"chart {part}", f.text) for part in pkg.order if (pkg.content_type(part) or "").endswith(
        "chart+xml") for f in pkg.xml(part).iter() if isinstance(f.tag, str) and f.tag.endswith("}f") and f.text]
    return out


def _runs(rows: list[int], cuts=frozenset()):
    """Runs of consecutive rows; a run also breaks where a row is inserted, so no insert lands inside a deletion."""
    start = prev = None
    for r in rows:
        if start is None:
            start = prev = r
        elif r == prev + 1 and r not in cuts:
            prev = r
        else:
            yield start, prev - start + 1
            start = prev = r
    if start is not None:
        yield start, prev - start + 1


def _setv(sheet, row, col, value, vtype, reason, lineage=None) -> dict:
    return {"op": "set_value", "sheet": sheet, "row": row, "col": col, "cell": cell_name(row, col),
            "value": value, "type": vtype, "reason": reason} | ({"lineage": lineage} if lineage else {})


def _dedupe(excs: list[PlanException]) -> list[PlanException]:
    order = {"blocking": 0, "review": 1, "info": 2}             # the first exception of each id
    return sorted({e.id: e for e in reversed(excs)}.values(), key=lambda e: (order.get(e.severity, 3), e.kind, e.id))


__all__ = ["build_plan", "RowMapper", "ExcelError"]
