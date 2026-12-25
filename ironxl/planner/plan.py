"""Side-effect-free planner: blueprint + new data -> immutable, reproducible edit plan.

Coordinates: structural operations are emitted bottom-up per sheet in *reference* coordinates, so
each one is valid at the moment the writer applies it. Every later operation (values, formulas,
relabels) is expressed in *final* coordinates, computed by replaying the structural ops.
"""
from __future__ import annotations

import datetime as dt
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
from ..infer.regions import YEAR_RE
from ..inventory.capability import blocks_structural
from ..inventory.cells import load_model
from ..inventory.package import inventory_package
from ..ir.bundle import Bundle
from ..ir.schema import Plan, PlanException, Region, content_hash
from ..mapping.matcher import RegionMapping, bind, match_records
from ..mapping.normalize import decimal_to_cell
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

    def final(self, sheet: str, row: int, start: int = 0) -> int | None:
        r = row
        for op in self.ops[start:]:
            if op.sheet != sheet:
                continue
            r, deleted = _shift_index(r, op.at, op.count if op.kind == "insert" else -op.count)
            if deleted:
                return None
        return r

    def inserted_rows(self, idx: int) -> list[int]:
        op = self.ops[idx]
        return [self.final(op.sheet, op.at + i, idx + 1) for i in range(op.count)]


def _now() -> str:
    return dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()


def build_plan(bundle: Bundle, tables: list[Table], *, bundle_path: str = "", period: str | None = None,
               policy: str | None = None, options: dict | None = None) -> Plan:
    bp = bundle.blueprint
    policy = policy or bp.policy
    options = options or {}
    excs: list[PlanException] = []
    plan = Plan(created=_now(), engine=f"ironxl/{__version__}", policy=policy, blueprint_path=str(bundle_path),
                blueprint_id=bp.blueprint_id, blueprint_version=bp.version,
                blueprint_sha256=sha256_file(bundle_path) if bundle_path and Path(bundle_path).exists() else "",
                reference_sha256=bundle.reference_sha256,
                params={"period": period, "policy": policy, **options},
                inputs=[t.manifest() for t in tables])
    bindings, e1 = bind(bp, tables, period)
    mappings, ledger, e2 = match_records(bp, tables, bindings, policy)
    excs += e1 + e2
    plan.bindings, plan.ledger = bindings, ledger

    pkg = SafePackage(bundle.reference, name=bundle.reference_name)
    ref_model = load_model(pkg)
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
    for rm in mappings:
        reg = rm.region
        news = [m for m in rm.matches if m.status == "new"]
        for m in news:
            pos = reg.last_row + 1
            if reg.group_field and m.group:
                grp_rows = [r.row for r in reg.rows if r.group == m.group]
                if grp_rows:
                    pos = max(grp_rows) + 1
            _add_insert(inserts, reg, pos, f"new record '{m.raw_key}'")
            new_rows_plan.append(((reg.sheet, pos), reg, m, None))
            for mir in mirrors.get(reg.id, []):
                if mir.filter_values and m.group not in mir.filter_values:
                    continue
                mpos = mir.last_row + 1
                _add_insert(inserts, mir, mpos, f"mirror of new record '{m.raw_key}'")
                new_rows_plan.append(((mir.sheet, mpos), mir, m, reg))
                if not mir.summaries:
                    excs.append(PlanException(f"nosum-{mir.id}", "review", "uncovered_insert",
                                              f"{mir.sheet} section '{mir.title}' has no aggregate formula; dependent "
                                              f"formulas reference rows individually and will not include "
                                              f"'{m.raw_key}'", [f"{mir.sheet}!R{mir.first_row}"], region_id=mir.id))
        if reg.absence == "remove":
            for row in rm.absent:
                deletes[reg.sheet].add(row.row)
                for mir in mirrors.get(reg.id, []):
                    for mrow in _mirror_rows_linking(ref_model, mir, reg.sheet, row.row):
                        deletes[mir.sheet].add(mrow)
    struct_ops: list[StructOp] = list(inserts.values())
    for sheet, rows in deletes.items():
        for start, cnt in _runs(sorted(rows)):
            struct_ops.append(StructOp(sheet, "delete", start, cnt, reason="absent records removed per approved "
                                       "absence policy"))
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
    if feats.get("signatures") and not options.get("allow_signature_invalidation"):
        excs.append(PlanException("blocked-signature", "blocking", "unsupported",
                                  "workbook is digitally signed; any edit invalidates the signature"))
    for sheet, rows in deletes.items():
        sd = ref_model.by_name[sheet]
        for (r, c), ci in sd.cells.items():
            if r in rows and (ci.has_comment or ci.hyperlink):
                excs.append(PlanException(f"blocked-del-{sheet}-{r}", "blocking", "unsupported",
                                          f"row {r} on {sheet} carries a note/hyperlink and cannot be removed safely",
                                          [f"{sheet}!{cell_name(r, c)}"]))
        for fs, fr, fc, ci in ref_model.formula_cells():
            if fs == sheet and fr in rows:
                continue
            for ref in references_in(ci.formula or ""):
                if not ref.is_range and ref.resolved_sheet(fs) == sheet and ref.start.row in rows:
                    excs.append(PlanException(f"blocked-ref-{fs}-{fr}-{fc}", "blocking", "unsafe_dependency",
                                              f"{fs}!{cell_name(fr, fc)} references a row that would be removed "
                                              f"(would become #REF!)", [f"{fs}!{cell_name(fr, fc)}"]))

    ops: list[dict] = []
    for o in struct_ops:
        d = {"op": "insert_rows" if o.kind == "insert" else "delete_rows", "sheet": o.sheet, "at": o.at,
             "count": o.count, "reason": o.reason}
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

    for rm in mappings:
        reg = rm.region
        inputs = [f for f in reg.fields if f.role == "input"]
        sums = {f.id: Decimal(0) for f in inputs}
        mapped_by_row = {}
        absent_rows = {r.row for r in rm.absent}
        conflicted_rows = {r.row for r in rm.conflicted}
        for m in rm.matches:
            if m.status in ("mapped", "aggregated"):
                mapped_by_row.setdefault(m.target.row, []).append(m)
        for rr in reg.rows:
            frow = fin(reg.sheet, rr.row)
            if frow is None:
                continue
            ms = mapped_by_row.get(rr.row)
            for f in inputs:
                cell = f"{reg.sheet}!{cell_name(frow, f.col)}"
                if ms and f.id in (rm.binding.field_map if rm.binding else {}):
                    vals = [m.values.get(f.id) for m in ms]
                    stats = [m.value_status.get(f.id) for m in ms]
                    if any(s == "invalid" for s in stats):
                        excs.append(PlanException(f"invalid-{cell}", "review", "invalid_value",
                                                  f"non-numeric source value {[m.raw_values.get(f.id) for m in ms]} "
                                                  f"for {rr.key} / {f.header or f.id}", [cell], region_id=reg.id))
                        ops.append(_setv(reg.sheet, frow, f.col, None, "blank", "invalid source value"))
                        missing_seeds.add((reg.sheet, rr.row, f.col))
                        missing_final.append(cell)
                        continue
                    if all(v is None for v in vals):
                        if f.null_policy == "zero":
                            vals = [Decimal(0)]
                        elif f.null_policy == "default" and f.default is not None:
                            vals = [Decimal(str(f.default))]
                        else:
                            excs.append(PlanException(f"null-{cell}", "review", "missing_input",
                                                      f"explicit null for {rr.key} / {f.header or f.id}; no null "
                                                      f"policy approved", [cell], region_id=reg.id))
                            ops.append(_setv(reg.sheet, frow, f.col, None, "blank", "explicit null"))
                            missing_seeds.add((reg.sheet, rr.row, f.col))
                            missing_final.append(cell)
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
                    ops.append(_setv(reg.sheet, frow, f.col, None, "blank", "conflicting source records"))
                    missing_seeds.add((reg.sheet, rr.row, f.col))
                    missing_final.append(cell)
                else:
                    pol = reg.absence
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
                        ops.append(_setv(reg.sheet, frow, f.col, None, "blank", "missing input: never copy old value "
                                         "or assume zero"))
                        missing_seeds.add((reg.sheet, rr.row, f.col))
                        missing_final.append(cell)
            if rr.row in absent_rows and reg.absence == "flag":
                cells = [f"{reg.sheet}!{cell_name(frow, f.col)}" for f in inputs]
                excs.append(PlanException(f"missing-{reg.id}-{rr.row}", "review", "missing_input",
                                          f"'{rr.key}' ({reg.sheet}) is absent from the new data: marked unknown, "
                                          f"old value not reused", cells, region_id=reg.id,
                                          proposal={"supply": rr.key, "or_rule": "region_policies.absence"}))
        expected["regions"][reg.id] = {"sheet": reg.sheet, "sums": {k: str(v) for k, v in sums.items()}}

    insert_cursor = defaultdict(int)
    for (key, reg, m, src_reg) in new_rows_plan:
        idx = op_index[key]
        frow = mapper.inserted_rows(idx)[insert_cursor[key]]
        insert_cursor[key] += 1
        op = struct_ops[idx]
        ex_final = mapper.final(op.sheet, op.exemplar_row) if op.exemplar_row else None
        key_field = next(f for f in reg.fields if f.role == "key")
        ops.append(_setv(reg.sheet, frow, key_field.col, str(m.raw_key), "text", "label of new record"))
        if src_reg is None:
            for f in reg.fields:
                if f.role == "group" and m.group:
                    ops.append(_setv(reg.sheet, frow, f.col, m.group, "text", "category of new record"))
                elif f.role == "input" and rm_has(f.id, mappings, reg):
                    v = m.values.get(f.id)
                    cell = f"{reg.sheet}!{cell_name(frow, f.col)}"
                    if v is None:
                        ops.append(_setv(reg.sheet, frow, f.col, None, "blank", "new record without value"))
                        missing_final.append(cell)
                        excs.append(PlanException(f"newnull-{cell}", "review", "missing_input",
                                                  f"new record '{m.raw_key}' has no value for {f.header or f.id}",
                                                  [cell], region_id=reg.id))
                    else:
                        ops.append(_setv(reg.sheet, frow, f.col, str(v), "number", "new record",
                                         lineage=[{"table": m.table, "line": m.line, "field": f.id,
                                                   "raw": str(m.raw_values.get(f.id))}]))
                        expected["regions"][reg.id]["sums"][f.id] = str(
                            Decimal(expected["regions"][reg.id]["sums"][f.id]) + v)
                        expected["written"][cell] = str(v)
                elif f.role == "formula" and ex_final:
                    ops.append({"op": "fill_formula", "sheet": reg.sheet, "row": frow, "col": f.col,
                                "from_row": ex_final, "reason": f"repeat pattern {f.pattern}"})
            excs.append(PlanException(f"inserted-{reg.id}-{m.key}", "info", "inserted",
                                      f"new record '{m.raw_key}' inserted into {reg.sheet} at row {frow}",
                                      [f"{reg.sheet}!{cell_name(frow, key_field.col)}"], region_id=reg.id))
        else:
            # mirror row: link to the record's final row in the source region
            src_key = (src_reg.sheet, next(k for (k, rg, mm, mo) in new_rows_plan if mm is m and mo is None)[1])
            src_idx = op_index[src_key]
            pos_in = [i for i, (k, rg, mm, mo) in enumerate(new_rows_plan) if k == src_key and mo is None]
            order = [mm for (k, rg, mm, mo) in [new_rows_plan[i] for i in pos_in]].index(m)
            src_final = mapper.inserted_rows(src_idx)[order]
            for f in reg.fields:
                if f.role == "link" and ex_final:
                    ops.append({"op": "link_formula", "sheet": reg.sheet, "row": frow, "col": f.col,
                                "from_row": ex_final, "target_row": src_final,
                                "reason": f"link to {src_reg.sheet} row {src_final}"})
                elif f.role == "formula" and ex_final:
                    ops.append({"op": "fill_formula", "sheet": reg.sheet, "row": frow, "col": f.col,
                                "from_row": ex_final, "reason": f"repeat pattern {f.pattern}"})
                elif f.role == "historical":
                    excs.append(PlanException(f"nohist-{reg.id}-{m.key}-{f.id}", "info", "no_comparative",
                                              f"no prior-period comparative for new line '{m.raw_key}' "
                                              f"(prior-period column); left blank", [f"{reg.sheet}!{cell_name(frow, f.col)}"],
                                              region_id=reg.id))

    # ---- 4. historical columns -------------------------------------------------------------------------
    hist_headers_frozen: set[str] = set()
    for reg in bp.regions:
        for f in reg.fields:
            if f.role != "historical":
                continue
            pol = (bp.rules.historical.get(f"{reg.id}:{f.id}") or bp.rules.region_policies.get(reg.id, {})
                   .get("fields", {}).get(f.id, {}) or {}).get("policy") or \
                bp.rules.region_policies.get(reg.id, {}).get("historical")
            header_cell = f"{reg.sheet}!{cell_name(reg.header_row, f.col)}" if reg.header_row else None
            if pol == "rollforward":
                cur = next((x for x in reg.fields if x.role in ("link", "input")), None)
                for rr in reg.rows:
                    frow = fin(reg.sheet, rr.row)
                    if frow is None or cur is None:
                        continue
                    try:
                        val = ref_eval.value(reg.sheet, rr.row, cur.col)
                    except Exception:
                        val = None
                    if isinstance(val, (int, float)) and not isinstance(val, bool):
                        ops.append(_setv(reg.sheet, frow, f.col, repr(float(val)) if val != int(val) else str(int(val)),
                                         "number", f"rollforward: prior period = reference {cur.header or cur.id}"))
                    else:
                        ops.append(_setv(reg.sheet, frow, f.col, None, "blank", "rollforward source unavailable"))
            elif pol == "clear":
                for rr in reg.rows:
                    frow = fin(reg.sheet, rr.row)
                    if frow is not None:
                        ops.append(_setv(reg.sheet, frow, f.col, None, "blank", "historical cleared per policy"))
            elif pol == "retain":
                if header_cell:
                    hist_headers_frozen.add(header_cell)
            else:
                if header_cell:
                    hist_headers_frozen.add(header_cell)
                excs.append(PlanException(f"hist-{header_cell or reg.id + f.id}", "review", "historical_policy",
                                          f"historical column '{f.header}' in {reg.sheet} has no approved policy; "
                                          "values and header retained unchanged", [header_cell] if header_cell else [],
                                          region_id=reg.id,
                                          proposal={"rule": "historical", "key": f"{reg.id}:{f.id}",
                                                    "options": ["rollforward", "retain", "clear"]}))

    # ---- 5. period relabel -----------------------------------------------------------------------------
    if period:
        ref_p = bp.period.reference
        if not ref_p or not re.fullmatch(r"\d{4}", str(period)):
            excs.append(PlanException("period-unknown", "review", "period",
                                      f"cannot relabel to period {period!r}: reference period not detected or new "
                                      "period not a year"))
        elif str(period) != ref_p:
            delta = int(period) - int(ref_p)
            recs = {f"{c.sheet}!{c.ref}": c for c in bp.cells}
            for ref in bp.period.cells:
                if ref in hist_headers_frozen:
                    continue
                rec = recs.get(ref)
                if rec is None:
                    continue
                sheet, a1 = ref.rsplit("!", 1)
                r, c = split_cell(a1)
                frow = fin(sheet, r)
                if frow is None:
                    continue
                if rec.kind == "n":
                    ops.append(_setv(sheet, frow, c, str(int(rec.value) + delta), "number", f"period {ref_p}->{period}"))
                else:
                    new = YEAR_RE.sub(lambda mm: str(int(mm.group(1)) + delta), str(rec.value))
                    ops.append(_setv(sheet, frow, c, new, "text", f"period {ref_p}->{period}"))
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
    expected["row_counts"] = {}
    for reg in bp.regions:
        n_del = sum(1 for rr in reg.rows if fin(reg.sheet, rr.row) is None)
        n_new = sum(1 for (k, rg, mm, mo) in new_rows_plan if rg.id == reg.id)
        expected["row_counts"][reg.id] = len(reg.rows) - n_del + n_new
    plan.expected = expected
    plan.operations = ops
    plan.exceptions = _dedupe(excs)
    sev = {e.severity for e in plan.exceptions}
    plan.status = "blocked" if "blocking" in sev else ("review" if "review" in sev else "ready")
    plan.row_maps = {s: [[o["at"], o["count"] if o["op"] == "insert_rows" else -o["count"]]
                         for o in ops if o["op"] in ("insert_rows", "delete_rows") and o["sheet"] == s]
                     for s in struct_sheets}
    plan.plan_id = "plan-" + content_hash(plan, exclude=Plan.VOLATILE_FIELDS)[:16]
    return plan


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
    ext = None
    if pos == reg.last_row + 1:
        ext = {"sheet": reg.sheet, "first": reg.first_row, "last": reg.last_row, "col_lo": reg.col_lo,
               "col_hi": reg.col_hi, "count": 1}
    inserts[key] = StructOp(reg.sheet, "insert", pos, 1, exemplar_row=pos - 1, extension=ext, reason=reason,
                            region_id=reg.id)


def _mirror_rows_linking(model, mir: Region, src_sheet: str, src_row: int) -> list[int]:
    from ..infer.regions import link_target
    out = []
    lf = next((f for f in mir.fields if f.role == "link"), None)
    if lf is None:
        return out
    for rr in mir.rows:
        ci = model.get(mir.sheet, rr.row, lf.col)
        lt = link_target(ci.formula, mir.sheet) if ci is not None and ci.formula else None
        if lt and lt[0] == src_sheet and lt[1] == src_row:
            out.append(rr.row)
    return out


def _runs(rows: list[int]):
    start = prev = None
    for r in rows:
        if start is None:
            start = prev = r
        elif r == prev + 1:
            prev = r
        else:
            yield start, prev - start + 1
            start = prev = r
    if start is not None:
        yield start, prev - start + 1


def _setv(sheet, row, col, value, vtype, reason, lineage=None) -> dict:
    d = {"op": "set_value", "sheet": sheet, "row": row, "col": col, "cell": cell_name(row, col),
         "value": value, "type": vtype, "reason": reason}
    if lineage:
        d["lineage"] = lineage
    return d


def _dedupe(excs: list[PlanException]) -> list[PlanException]:
    seen, out = set(), []
    for e in excs:
        if e.id in seen:
            continue
        seen.add(e.id)
        out.append(e)
    order = {"blocking": 0, "review": 1, "info": 2}
    return sorted(out, key=lambda e: (order.get(e.severity, 3), e.kind, e.id))


__all__ = ["build_plan", "RowMapper", "decimal_to_cell", "ExcelError"]
