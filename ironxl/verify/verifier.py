"""Independent verification.

The verifier does not trust the planner or the writer. It re-opens the output with a different reader
(openpyxl + stdlib XML) than the writer used (lxml patcher), re-derives every expectation from the
reference, the sealed plan and the re-read source files, and checks three dimensions separately:

structural   package integrity and parity, feature parity, authorised deletions only, untouched cells
             identical (formulas translated by an *independent* translator, compared exactly), positional
             objects (names, tables, charts, validation, formats, merges, notes) compared exactly, styles
             (new rows against their planned exemplar), formula graph.
semantic     planned values exact, generated formulas exact, mirror links point at the right record,
             independent source-to-output reconciliation, comparative-period provenance, invariants.
numerical    cached results recomputed by independent engines (the ``formulas`` package, LibreOffice, and
             Microsoft Excel where it is installed); new Excel errors; the built-in oracle is reported only as a
             self-consistency check.

A run is ``verified`` only if all three are verified. Anything not independently established is
``review_required``; anything contradicted is ``failed``.
"""
from __future__ import annotations

import calendar
import datetime as dt
import functools
import io
import math
import re
import uuid
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles.stylesheet import apply_stylesheet

from ..adapters.package import SafePackage, sha256_bytes
from ..formulas.engine_form import engine_formula
from ..formulas.evaluator import ENGINE_NAME, ENGINE_VERSION, CircularReference, Evaluator, Unverifiable
from ..formulas.graph import UNREPEATABLE_FUNCS, DependencyGraph, analyse_formula
from ..formulas.references import cell_name, split_cell
from ..inventory.cells import _style_key, load_model, to_serial
from ..inventory.package import inventory_package
from ..ir.bundle import Bundle
from ..ir.plan_integrity import PlanIntegrityError, check_seal
from ..ir.schema import Check, Plan, Report
from ..version import __version__
from . import backends as B
from . import objects as O
from .reconcile import _aliases, _dec, load_inputs, reconcile
from .shadow import Edit, ShadowUnsupported, _col_num, _key, _operand_spans, _shift, lookups, range_box, \
    relative_form, row_span, single_link, \
    split_sheet, translate_copy, translate_structural, Edits, RowMap
from .sources import column_rules, key_text, month_axis_start, points, region_currency, to_decimal

STRUCTURAL = ("plan_integrity", "integrity", "package_parity", "feature_parity", "deletions", "cell_parity",
              "objects", "style_parity", "formula_graph")
SEMANTIC = ("planned_values", "generated_formulas", "link_semantics", "source_reconciliation",
            "historical_provenance", "placement", "invariants")
NUMERICAL = ("calculation", "calc_selfcheck", "new_errors")
_VIS = re.compile(r"\b(?:_xlfn\.)?(SUBTOTAL|AGGREGATE)\s*\(", re.I)


def _now() -> str:
    return dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()


def _same(a, b) -> bool:
    """Independent value equality (numbers to 1e-12 relative / 1e-9 absolute: a ledger in the billions agrees to
    the thousandth of a unit, while engines' last-bit summation differences (~1e-15) pass; text exact, errors by
    code, booleans only to booleans)."""
    if isinstance(a, (dt.datetime, bool)) or isinstance(b, (dt.datetime, bool)):
        return type(a) is type(b) and a == b
    na = isinstance(a, (int, float)) and not isinstance(a, bool)
    nb = isinstance(b, (int, float)) and not isinstance(b, bool)
    if na and nb:
        return math.isclose(float(a), float(b), rel_tol=1e-12, abs_tol=1e-9)
    if a in (None, "") and b in (None, ""):
        return True
    if B.is_error(str(a)) or B.is_error(str(b)):
        return str(a).upper() == str(b).upper()
    return a == b


def verify(output_path: str | Path, plan: Plan, bundle: Bundle, *, run_id: str | None = None,
           backends: list[str] | None = None, in_memory: dict | None = None) -> Report:
    out_path = Path(output_path)
    rep = Report(run_id=run_id or "run-" + uuid.uuid4().hex[:12], created=_now(), engine=f"ironxl/{__version__}",
                 output_path=str(out_path), reference_sha256=bundle.reference_sha256, plan_id=plan.plan_id,
                 blueprint_id=plan.blueprint_id, blueprint_version=plan.blueprint_version)
    checks = rep.checks
    # 0. the plan is the approved artefact: it must be intact and belong to this blueprint/reference
    pi = []
    try:
        check_seal(plan)
    except PlanIntegrityError as exc:
        pi.append(str(exc))
    if plan.reference_sha256 != bundle.reference_sha256:
        pi.append("plan was made for a different reference package")
    if plan.blueprint_id != bundle.blueprint.blueprint_id or plan.blueprint_version != bundle.blueprint.version:
        pi.append("plan was made for a different blueprint version")
    own = getattr(bundle.stored, "_zip", None)    # the bytes this bundle was loaded from, else the file it names
    paths = [plan.blueprint_path] + ([] if own else [getattr(bundle, "path", "")])
    if plan.blueprint_sha256 and any(sha256_bytes(x) != plan.blueprint_sha256 for x in [own] * bool(own) +
                                     [Path(f).read_bytes() for f in paths if f and Path(f).is_file()]):
        pi.append("blueprint bundle bytes changed since the plan was made")
    checks.append(Check("plan_integrity", "Plan sealed and bound to this blueprint", "fail" if pi else "pass",
                        "; ".join(pi) or f"seal {plan.content_sha256[:16]} verified"))

    # 1. integrity ---------------------------------------------------------------------------------
    try:
        raw = out_path.read_bytes()
        rep.output_sha256 = sha256_bytes(raw)
        out_pkg = SafePackage(raw, name=out_path.name)
        out_inv = inventory_package(out_pkg)
    except Exception as exc:
        checks.append(Check("integrity", "Package integrity", "fail", f"output unreadable: {exc}"))
        return _finish(rep, plan, set())
    ref_pkg = SafePackage(bundle.reference, name=bundle.reference_name)
    ref_inv = inventory_package(ref_pkg)
    ref_model = load_model(ref_pkg)
    problems = []
    try:
        out_model = load_model(out_pkg)       # refuses DTDs: the sheet parts are safe to stream below
    except Exception as exc:
        out_model = None
        problems.append(f"workbook does not load: {exc}")
    for s in out_inv.sheets if out_model is not None else ():
        if s["kind"] == "worksheet" and s["part"] and out_pkg.has(s["part"]):
            problems += _cell_order(out_pkg.read(s["part"]), s["name"])
    if out_inv.broken_relationships:
        problems.append(f"{len(out_inv.broken_relationships)} broken relationships")
    ref_typed = {p["name"] for p in ref_inv.parts if p["content_type"]}
    ref_all = {p["name"] for p in ref_inv.parts}
    untyped = [p["name"] for p in out_inv.parts if not p["content_type"]
               and (p["name"] in ref_typed or p["name"] not in ref_all)]
    if untyped:
        problems.append(f"parts without content type: {untyped[:5]}")
    sheet_parts_missing = [s["name"] for s in out_inv.sheets if s["part"] and not out_pkg.has(s["part"])]
    if sheet_parts_missing:
        problems.append(f"missing sheet parts {sheet_parts_missing}")
    checks.append(Check("integrity", "Package integrity", "fail" if problems else "pass",
                        "; ".join(problems) or f"{len(out_inv.parts)} parts readable; relationships resolve"))

    # 2. package parity ---------------------------------------------------------------------------
    struct_ops = [o for o in plan.operations if o["op"] in ("insert_rows", "delete_rows")]
    ref_parts = {p["name"]: p["sha256"] for p in ref_inv.parts}
    out_parts = {p["name"]: p["sha256"] for p in out_inv.parts}
    allowed_removed = {"xl/calcChain.xml"} if plan.operations else set()
    missing = sorted(set(ref_parts) - set(out_parts) - allowed_removed)
    extra = sorted(set(out_parts) - set(ref_parts))
    changed = sorted(n for n in ref_parts if n in out_parts and ref_parts[n] != out_parts[n])
    detail = f"{len(ref_parts) - len(changed) - len(missing)} parts byte-identical, {len(changed)} edited"
    if missing:
        detail += f"; MISSING {missing}"
    if extra:
        detail += f"; UNEXPECTED {extra}"
    checks.append(Check("package_parity", "Package parity (no silent feature loss)",
                        "fail" if (missing or extra) else "pass", detail,
                        [{"changed": changed, "removed": sorted(set(ref_parts) - set(out_parts))}]))
    feat_issues = []
    for feat in sorted(set(ref_inv.features) | set(out_inv.features)):
        cnt = ref_inv.features.get(feat, 0)
        if feat in ("calc_chain", "merged_cells", "conditional_formats", "data_validations", "hyperlinks",
                    "shared_formulas", "comments"):
            continue            # these are compared object-by-object below
        oc = out_inv.features.get(feat, 0)
        if oc != cnt:
            feat_issues.append(f"{feat}: {cnt} -> {oc}")
    want_calc = dict(ref_inv.workbook["calc"], **({"fullCalcOnLoad": "1"} if changed else {}))  # the writer's
    if out_inv.workbook["calc"] != want_calc:                       # only change: recalculate on open
        feat_issues.append(f"calcPr {out_inv.workbook['calc']} != expected {want_calc}")
    checks.append(Check("feature_parity", "Feature inventory parity", "fail" if feat_issues else "pass",
                        "; ".join(feat_issues) or f"{sum(ref_inv.features.values())} feature instances preserved"))
    if out_model is None:
        return _finish(rep, plan, set())

    # row map: replayed independently from the plan's structural operations ---------------------------
    edits = Edits(Edit(o["sheet"], o["at"], o["count"] if o["op"] == "insert_rows" else -o["count"],
                       tuple(o.get("extensions", []) or ())) for o in struct_ops)
    rowmap = edits.rowmap

    def fmap(sheet, row, start=0):
        if not start:
            return rowmap.map(sheet, row)
        r = row
        for e in edits[start:]:
            if e.sheet == sheet:
                r = _shift(r, e)
                if r is None:
                    return None
        return r

    inserted: dict[int, list[int]] = {}        # index into struct_ops -> final rows of the new rows
    for k, o in enumerate(struct_ops):
        if o["op"] == "insert_rows":
            inserted[k] = [fmap(o["sheet"], o["at"] + i, k + 1) for i in range(o["count"])]
    new_at = {(struct_ops[k]["sheet"], r) for k, rs in inserted.items() for r in rs}    # styled as their exemplar
    regions = {r.id: r for r in bundle.blueprint.regions}

    def region_rows(reg) -> list[int]:
        rows = [fmap(reg.sheet, rr.row) for rr in reg.rows]
        rows = [r for r in rows if r is not None]
        for k, o in enumerate(struct_ops):
            if o["op"] == "insert_rows" and o.get("region_id") == reg.id:
                rows += inserted[k]
        return sorted(set(rows))

    planned: dict[tuple[str, int, int], dict] = {}
    for o in plan.operations:
        if o["op"] in ("set_value", "fill_formula", "link_formula"):
            planned[(o["sheet"], o["row"], o["col"])] = o

    # 3. deletions: every removed data-bearing cell explicitly authorised by an approved rule -------
    inputs = load_inputs(plan, in_memory)
    tables = inputs[0]
    del_fail = []
    authorised = {}

    present_of: dict[str, set] = {}             # records region -> identities its bound source still holds
    prefix = RowMap()                           # the edits before op k: the ops' order is the plan's, not assumed
    for k, o in enumerate(struct_ops):
        if k:
            prefix.apply(edits[k - 1])
        if o["op"] != "delete_rows":
            continue
        gone = {prefix.inverse(o["sheet"], r) for r in range(o["at"], o["at"] + o["count"])}
        for c in o.get("authorized_cells", []):
            sh, a1 = c["cell"].rsplit("!", 1)
            rr, cc = split_cell(a1)
            authorised[f"{sh}!{cell_name(prefix.inverse(sh, rr) or 0, cc)}"] = (c, o)
        reg = regions.get(o.get("region_id") or "")
        if reg is None:
            del_fail.append(f"rows {o['sheet']}!{o['at']}+{o['count']} deleted without an owning region")
            continue
        owner = regions.get(reg.source_region) if reg.kind == "mirror" else reg
        if owner is None or owner.absence != "remove":
            del_fail.append(f"rows of {reg.id} deleted but its records region has no approved 'remove' policy")
        elif not any(b.region_id == owner.id for b in plan.bindings):
            del_fail.append(f"rows of {reg.id} deleted although no data source is bound to {owner.id} "
                            "(an absent source is not absent records)")
        rows_in_region = {rr.row for rr in reg.rows}
        for r in sorted(gone, key=lambda x: x or 0):
            if r not in rows_in_region:
                del_fail.append(f"{o['sheet']} row {r} deleted but is not a reference row of region {reg.id}")
        if owner is not None:
            b = next((x for x in plan.bindings if x.region_id == owner.id and x.table in tables), None)
            if b is not None:
                if owner.id not in present_of:   # in the bound table or any other input not a past year's
                    present_of[owner.id] = _present(bundle.blueprint, owner, b, [tables[b.table]] + [
                        tables[i["name"]] for i in plan.inputs if i["name"] in tables and i["name"] != b.table
                        and not re.fullmatch(r"history:\d{4}", i.get("role") or "")])
                present, ident = present_of[owner.id]
                keys = {rr.row: rr for rr in owner.rows}
                lf = next((f for f in reg.fields if f.role == "link"), None) if reg.kind == "mirror" else None
                for rr in (rr for rr in reg.rows if rr.row in gone):
                    rec = rr               # a statement line: the record it links (its own label, failing that)
                    t = _link_to(ref_model, reg.sheet, rr.row, lf.col, owner.sheet) if lf else None
                    if t and t[1] in keys:
                        rec = keys[t[1]]
                    key = rec.key
                    if ident(rec, ref_model) in present:
                        del_fail.append(f"{reg.sheet} row {rr.row} ('{rr.key}') deleted although the source still "
                                        f"contains {'that record' if key == rr.key else repr(key) + ', the record it links'}")
    deleted_cells = 0
    for sd in ref_model.sheets:
        for (r, c), ci in sd.cells.items():
            if fmap(sd.name, r) is not None:
                continue
            if ci.kind == "blank" and not ci.has_comment and not ci.hyperlink:
                continue
            deleted_cells += 1
            loc = f"{sd.name}!{cell_name(r, c)}"
            if loc not in authorised:
                del_fail.append(f"{loc} ({ci.formula if ci.kind == 'f' else ci.value!r}) deleted without authorisation")
    checks.append(Check("deletions", "Only explicitly authorised cells deleted", "fail" if del_fail else "pass",
                        f"{deleted_cells} data-bearing cells removed, all authorised by approved rules"
                        if not del_fail else f"{len(del_fail)} unauthorised or unjustified deletions", del_fail[:50]))

    # 4. cell parity: untouched cells identical, formulas translated independently and compared exactly ----
    cell_fail, style_fail, unsupported, formulas_changed = [], [], [], 0
    mapped_out: set[tuple[str, int, int]] = set()
    # stored results of array formulas (every cell of an array's range but its formula's own): they are checked
    # with their formula by the numerical checks, not as constants
    ref_anchors, out_anchors = ref_model.array_anchors(), out_model.array_anchors()
    ref_members, out_members = _array_members(ref_anchors), _array_members(out_anchors)
    for sd in ref_model.sheets:
        osd = out_model.by_name.get(sd.name)
        if osd is None:
            cell_fail.append(f"sheet {sd.name} missing")
            continue
        for (r, c), ci in sd.cells.items():
            fr = fmap(sd.name, r)
            if fr is None:
                continue
            key = (sd.name, fr, c)
            mapped_out.add(key)
            oc = osd.cells.get((fr, c))
            loc = f"{sd.name}!{cell_name(fr, c)}"
            if ci.style_key != (oc.style_key if oc is not None else ci.style_key and _default_style(ref_pkg.raw)) and \
                    not (ci.style_key == "" and key in out_members):   # a cell a spill grew into, not stored before
                style_fail.append(f"{loc}: style changed" if oc is not None else f"{loc}: styled cell removed")
            if key in planned:
                continue
            if (sd.name, r, c) in ref_members:
                if key not in out_members and oc is not None and oc.kind != "blank":
                    cell_fail.append(f"{loc}: stale array result {oc.value!r} left outside its formula's range")
                continue
            if key in out_members:
                if ci.kind != "blank":
                    cell_fail.append(f"{loc}: {ci.value if ci.kind != 'f' else ci.formula!r} overwritten by the "
                                     f"result of the array formula at {_loc(out_members[key])}")
                continue
            if (sd.name, r, c) in ref_anchors and ci.kind == "f":
                (r1, c1, r2, c2), dyn = ref_anchors[(sd.name, r, c)]
                oa = out_anchors.get(key)
                if oa is None or oa[1] != dyn:
                    cell_fail.append(f"{loc}: {'dynamic ' if dyn else ''}array formula is no longer one")
                    continue
                (o1, d1, o2, d2), _ = oa
                if not dyn and (o2 - o1, d2 - d1) != (r2 - r1, c2 - c1):
                    cell_fail.append(f"{loc}: array formula range resized from {ci.array_ref} to "
                                     f"{osd.cells[(fr, c)].array_ref}")
                    continue
            if ci.kind == "f":
                if oc is None or oc.kind != "f":
                    cell_fail.append(f"{loc}: formula {ci.formula!r} overwritten by {None if oc is None else oc.value!r}")
                    continue
                try:
                    exp = translate_structural("=" + (ci.formula or ""), sd.name, edits, r)[1:]
                except ShadowUnsupported as exc:
                    unsupported.append(f"{loc}: {exc}")
                    continue
                if (oc.formula or "") != exp:
                    cell_fail.append(f"{loc}: formula {oc.formula!r} != expected {exp!r}")
                elif oc.formula != ci.formula:
                    formulas_changed += 1
            elif ci.kind == "blank":
                if oc is not None and oc.kind != "blank":
                    cell_fail.append(f"{loc}: unexpected content {oc.value!r}")
            else:
                if oc is None or oc.kind != ci.kind or oc.value != ci.value:
                    cell_fail.append(f"{loc}: {None if oc is None else oc.value!r} != reference {ci.value!r}")
        for (r, c), oc in osd.cells.items():
            key = (sd.name, r, c)
            if key in mapped_out or key in planned or key in out_members:
                continue
            if oc.kind != "blank" or (sd.name, r) not in new_at and _styled(oc, ref_pkg.raw):
                cell_fail.append(f"{sd.name}!{cell_name(r, c)}: unplanned content or style {oc.value or oc.formula!r}")
    # a planned value only where the reference's own roles put data: a record's input, a comparative, a period
    # label, a cell of a new row (judged from the blueprint, not the plan): never a total, link or other formula
    may_set, named = set(), {(b.region_id, f) for b in plan.bindings for f in b.label_columns}   # labels data feeds
    for reg in regions.values():
        recl = bool(bundle.blueprint.rules.region_policies.get(reg.id, {}).get("reclassify"))
        rows_out = region_rows(reg)
        for f in reg.fields:
            if f.role in ("input", "historical") or f.role == "group" and recl or (reg.id, f.id) in named:
                may_set |= {(reg.sheet, r, f.col) for r in rows_out}
            if f.role == "historical" and reg.header_row and fmap(reg.sheet, reg.header_row):
                may_set.add((reg.sheet, fmap(reg.sheet, reg.header_row), f.col))
    for ref in bundle.blueprint.period.cells:
        sheet, a1 = ref.rsplit("!", 1)
        pr, pc = split_cell(a1)
        may_set.add((sheet, fmap(sheet, pr), pc))
    if plan.params.get("period"):      # a date marking the period (rule E3; its value checked in historical)
        may_set |= {(sheet, fmap(sheet, r), c) for sheet, r, c in _period_marks(bundle.blueprint, ref_model)}
    for k, rs in inserted.items():     # a new row: where its region's records hold data (keys, labels, inputs...)
        reg = regions.get(struct_ops[k].get("region_id") or "")
        may_set |= {(struct_ops[k]["sheet"], r, f.col) for r in rs for f in (reg.fields if reg else ())
                    if f.role in ("key", "label", "group", "input", "historical")}
    for key, o in planned.items():
        if o["op"] != "set_value":
            continue
        loc = f"{key[0]}!{cell_name(key[1], key[2])}"
        if key not in may_set:
            cell_fail.append(f"{loc}: a planned value {o.get('value')!r} where the reference has no data role (not a "
                             "record's input, a comparative, a period label or a new row)")
    checks.append(Check("cell_parity", "Untouched cells identical; only planned deltas",
                        "fail" if cell_fail else ("warn" if unsupported else "pass"),
                        f"{len(mapped_out)} reference cells traced through the row map (independent translator); "
                        f"{len(planned)} planned edits" + (f"; {len(cell_fail)} unexplained differences" if cell_fail
                                                         else "") +
                        (f"; {len(unsupported)} formulas outside the independent translator" if unsupported else ""),
                        (cell_fail + unsupported)[:50]))

    # 5. planned values, generated formulas, link semantics ------------------------------------------
    value_fail, gen_fail, link_fail = [], [], []
    region_at = {(reg.sheet, fmap(reg.sheet, rr.row)) for reg in regions.values() for rr in reg.rows}   # final rows
    new_op = {(o["sheet"], nr): o for k, o in enumerate(struct_ops) for nr in inserted.get(k, ())}  # row -> insert

    def replaced(reg) -> bool:         # a list replaced whole: none of the region's reference rows survives
        return reg is not None and all(fmap(reg.sheet, rr.row) is None for rr in reg.rows)
    record_rows = {(reg.sheet, rr.row) for reg in regions.values() if reg.kind == "records" for rr in reg.rows}
    date_cols = {(reg.sheet, f.col) for reg in regions.values() for f in reg.fields if f.dtype == "date"}
    for (sheet, r, c), o in planned.items():
        oc = out_model.get(sheet, r, c)
        loc = f"{sheet}!{cell_name(r, c)}"
        if o["op"] == "set_value":
            t = o["type"]
            if t == "blank":
                if oc is not None and oc.kind != "blank":
                    value_fail.append(f"{loc}: expected blank (unknown), found {oc.value!r}")
            elif t == "number":         # a date field's date: its serial number, written as a date (rule D)
                if oc is None or (_dec(oc.value) if oc.kind == "n" else _dec(to_serial(oc.value, out_model.date1904))
                                  if oc.kind == "d" and (sheet, c) in date_cols else None) != Decimal(o["value"]):
                    value_fail.append(f"{loc}: expected {o['value']}, found {None if oc is None else oc.value!r}")
            elif t == "text":
                if oc is None or oc.kind == "f":
                    value_fail.append(f"{loc}: expected text {o['value']!r}, found "
                                      f"{'a formula (injection)' if oc is not None else None}")
                elif oc.kind != "s" or oc.value != o["value"]:
                    value_fail.append(f"{loc}: expected text {o['value']!r}, found {oc.value!r}")
            elif t == "bool":
                if oc is None or oc.value is not (o["value"] == "true"):
                    value_fail.append(f"{loc}: expected {o['value']}, found {None if oc is None else oc.value!r}")
            elif t == "date":
                want = dt.datetime.fromisoformat(str(o["value"]))
                if oc is None or oc.kind != "d" or not isinstance(oc.value, dt.date) or \
                        (oc.value if isinstance(oc.value, dt.datetime) else dt.datetime.combine(oc.value, dt.time())) \
                        != want:
                    value_fail.append(f"{loc}: expected date {o['value']}, found {None if oc is None else oc.value!r}")
            else:
                value_fail.append(f"{loc}: a planned value of unknown type {t!r}")
            continue
        ex = out_model.get(sheet, o["from_row"], c) if "from_row" in o else None
        if oc is None or oc.kind != "f":
            gen_fail.append(f"{loc}: expected a generated formula, found {None if oc is None else oc.value!r}")
            continue
        # where a formula may be generated, by the reference alone: a new row's cell under its exemplar's formula
        # (a statement line's link among them), or a records row's formula, rewritten to its own pattern
        r0 = rowmap.inverse(sheet, r)
        ins = new_op.get((sheet, r))
        ex_row, reg = (ins.get("exemplar_row"), regions.get(ins.get("region_id") or "")) if ins else (None, None)
        rci = ref_model.get(sheet, ex_row if ins else r0 or 0, c)
        if rci is None or rci.kind != "f" or not ins and (
                (sheet, r0) not in record_rows or _pattern(rci.formula, r0) != _pattern(oc.formula, r)):
            gen_fail.append(f"{loc}: a generated formula over " + ("a cell with no formula" if rci is None or
                            rci.kind != "f" else f"the formula {rci.formula!r}") + " (not a new row's formula, nor "
                            "a records row's own)")
            continue
        gone = bool(ins) and replaced(reg)      # its exemplar deleted with its list
        if "from_reference_row" in o and not (gone and o["from_reference_row"] in {rr.row for rr in reg.rows}):
            gen_fail.append(f"{loc}: exemplar reference row {o['from_reference_row']} is not a row of the new row's "
                            "region, or that region is not replaced whole")
            continue
        if gone:                         # the reference exemplar's pattern, as the blueprint's region rows hold it
            if o["op"] == "fill_formula" and _pattern(oc.formula, r) != _pattern(rci.formula, ex_row):
                gen_fail.append(f"{loc}: formula {oc.formula!r} is not the pattern of {rci.formula!r}, the formula "
                                f"of the reference exemplar row {ex_row}")
            continue
        if ex is None or ex.kind != "f":
            gen_fail.append(f"{loc}: exemplar {sheet}!{cell_name(o['from_row'], c)} holds no formula")
            continue
        if (sheet, o["from_row"]) not in region_at:
            gen_fail.append(f"{loc}: exemplar row {o['from_row']} is not a row of a learned region")
        try:
            if o["op"] == "fill_formula":
                want = translate_copy("=" + ex.formula, r - o["from_row"])[1:]
            else:
                want = _relink("=" + ex.formula, o["target_row"])[1:]
        except ShadowUnsupported as exc:
            gen_fail.append(f"{loc}: cannot independently derive expected formula ({exc})")
            continue
        if oc.formula != want:
            gen_fail.append(f"{loc}: formula {oc.formula!r} != expected {want!r}")
    n_links, link_notes, signs_of = 0, [], {}

    def signs(src):          # group (or, without one, section) -> Counter of the signs its reference lines link with
        if src.id not in signs_of:
            g = next((f.col for f in src.fields if f.role == "group"), None)
            signs_of[src.id] = defaultdict(Counter)
            for m in (m for m in bundle.blueprint.regions if m.kind == "mirror" and m.source_region == src.id):
                mf = next((f for f in m.fields if f.role == "link"), None)
                for rr in m.rows if mf else ():
                    t = _link_to(ref_model, m.sheet, rr.row, mf.col, src.sheet)
                    if t:
                        signs_of[src.id][key_text(_value(ref_model.get(t[0], t[1], g))) if g else m.id][t[3]] += 1
        return signs_of[src.id]
    for reg in bundle.blueprint.regions:
        if reg.kind != "mirror" or not reg.source_region or reg.source_region not in regions:
            continue
        src = regions[reg.source_region]
        lf = next((f for f in reg.fields if f.role == "link"), None)
        if lf is None:
            continue
        ref_rows = {fmap(reg.sheet, rr.row): rr for rr in reg.rows}
        for row in region_rows(reg):
            n_links += 1
            oc = out_model.get(reg.sheet, row, lf.col)
            loc = f"{reg.sheet}!{cell_name(row, lf.col)}"
            tgt = single_link("=" + oc.formula, reg.sheet) if oc is not None and oc.kind == "f" else None
            if tgt is None:
                link_fail.append(f"{loc}: mirror row has no single-cell link")
                continue
            ts, trow, tcol, sg = tgt
            if ts != src.sheet or tcol != lf.link_col:
                link_fail.append(f"{loc}: links to {ts}!{cell_name(trow, tcol)}, outside {src.sheet} column "
                                 f"{lf.link_col}")
                continue
            got_key = out_model.get(ts, trow, src.key_col)
            if row in ref_rows:
                rci = ref_model.get(reg.sheet, ref_rows[row].row, lf.col)
                rt = single_link("=" + rci.formula, reg.sheet) if rci is not None and rci.kind == "f" else None
                want_key = ref_model.get(rt[0], rt[1], src.key_col) if rt else None
                if want_key is None or got_key is None or key_text(want_key.value) != key_text(got_key.value):
                    link_fail.append(f"{loc}: links to '{None if got_key is None else got_key.value}', the reference "
                                     f"linked '{None if want_key is None else want_key.value}'")
            else:
                label = out_model.get(reg.sheet, row, reg.key_col)
                if label is None or got_key is None or key_text(label.value) != key_text(got_key.value):
                    link_fail.append(f"{loc}: new line '{None if label is None else label.value}' links to "
                                     f"'{None if got_key is None else got_key.value}'")
                g = next((f.col for f in src.fields if f.role == "group"), None)
                seen = signs(src).get(key_text(_value(out_model.get(ts, trow, g))) if g else reg.id, Counter())
                if seen and sg not in seen:
                    link_fail.append(f"{loc}: new line linked with sign {sg:+d}; the reference's lines of its group "
                                     f"all use {next(iter(seen)):+d}")
                elif len(seen) > 1 and seen[sg] * 2 <= sum(seen.values()):
                    link_notes.append(f"{loc}: new line linked with sign {sg:+d}, as only a minority of the "
                                      "reference's lines of its group are: left for review")
    for k, o in enumerate(struct_ops):       # every new row carries its region's formulas and links
        reg = regions.get(o.get("region_id") or "") if o["op"] == "insert_rows" else None
        ex = fmap(o["sheet"], o["exemplar_row"], k) if reg and o.get("exemplar_row") else None
        # an exemplar the plan deletes (a list replaced whole): the reference's row, its formulas' pattern
        gone = ex is None and replaced(reg) and o.get("exemplar_row")
        for nr, f in ((nr, f) for nr in (inserted[k] if ex or gone else [])
                      for f in reg.fields if f.role in ("formula", "link")):
            eci = ref_model.get(o["sheet"], gone, f.col) if gone else out_model.get(o["sheet"], ex, f.col)
            nci = out_model.get(o["sheet"], nr, f.col)
            if eci is None or eci.kind != "f":
                continue
            try:                         # a link is re-pointed at its own record (checked above): it must exist
                want = None if f.role != "formula" else _pattern(eci.formula, gone) if gone else \
                    translate_copy("=" + eci.formula, nr - ex)[1:]
            except ShadowUnsupported as exc:
                gen_fail.append(f"{o['sheet']}!{cell_name(nr, f.col)}: cannot derive the new row's formula ({exc})")
                continue
            if nci is None or nci.kind != "f" or want is not None and \
                    (_pattern(nci.formula, nr) if gone else nci.formula) != want:
                gen_fail.append(f"{o['sheet']}!{cell_name(nr, f.col)}: new row lacks the {f.role} "
                                f"{eci.formula!r} of its exemplar row {ex or gone}")
    value_notes = _respelled(bundle.blueprint, plan, tables, out_model, region_rows, planned)
    checks.append(Check("planned_values", "Planned values written exactly (decimal)",
                        "fail" if value_fail else "warn" if value_notes else "pass",
                        f"{sum(1 for o in planned.values() if o['op'] == 'set_value')} planned cells checked",
                        (value_fail + value_notes)[:50]))
    checks.append(Check("generated_formulas", "Generated formulas exactly as derived independently",
                        "fail" if gen_fail else "pass",
                        f"{sum(1 for o in planned.values() if o['op'] != 'set_value')} generated formulas checked",
                        gen_fail[:50]))
    checks.append(Check("link_semantics", "Every statement line links to its own record", "fail" if link_fail else
                        "warn" if link_notes else "pass", f"{n_links} mirror links checked",
                        (link_fail + link_notes)[:50]))

    # 6. styles: new rows inherit their *planned* exemplar, which must be a row of the same region ---------
    inherit_fail = []
    new_rows = []                             # (sheet, exemplar row, inserted rows): the rows take its attributes
    for k, o in enumerate(struct_ops):
        if o["op"] != "insert_rows":
            continue
        reg = regions.get(o.get("region_id") or "")
        ex = o.get("exemplar_row")
        osd = out_model.by_name.get(o["sheet"])
        if reg is None or ex is None or ex not in {rr.row for rr in reg.rows} or osd is None:
            inherit_fail.append(f"insert at {o['sheet']}!{o['at']}: exemplar row {ex} is not a row of its region"
                                if osd is not None else f"insert at {o['sheet']}!{o['at']}: sheet missing")
            continue
        ex_final = fmap(o["sheet"], ex, k)
        if ex_final is None and not replaced(reg):
            inherit_fail.append(f"insert at {o['sheet']}!{o['at']}: exemplar row {ex} does not survive the plan")
            continue
        if ex_final is None:            # deleted with its whole list: the reference's row
            ex_cells = {c: ci for (rr, c), ci in ref_model.by_name[o["sheet"]].cells.items() if rr == ex}
        else:
            ex_cells = {c: ci for (rr, c), ci in osd.cells.items() if rr == ex_final}
            new_rows.append((o["sheet"], ex_final, inserted[k]))
        for nr in inserted[k]:
            for c in set(ex_cells) | {c for (rr, c) in osd.cells if rr == nr}:
                if _styled(osd.cells.get((nr, c)), ref_pkg.raw) != _styled(ex_cells.get(c), ref_pkg.raw):
                    inherit_fail.append(f"{o['sheet']}!{cell_name(nr, c)}: style differs from exemplar row "
                                        f"{ex_final or f'{ex} of the reference'}")
    checks.append(Check("style_parity", "Styles preserved; new rows match their planned exemplar",
                        "fail" if (style_fail or inherit_fail) else "pass",
                        f"{len(style_fail)} style differences in existing cells, {len(inherit_fail)} on new rows",
                        (style_fail + inherit_fail)[:50]))

    # 7. every part as the reference after the plan (default-deny) -------------------------------------
    def adjust(items):        # inserted rows take their exemplar's attributes (their cells only r and s); a
        rows = {it[1:3]: it[3] for it in items if it[0] == "row"}         # planned cell loses its runs, cm and vm
        items = [it[:4] + (tuple(a for a in it[4] if a[0] not in ("cm", "vm")),) if it[0] == "cell" and it[1:4] in
                 planned else it for it in items if not (it[0] == "runs" and it[1:4] in planned)]
        ends = {it: [split_cell(x) for x in it[2].split(":")] for it in items if it[0] == "merge"}
        items += [("merge", s, f"{cell_name(nr, a[1])}:{cell_name(nr, b[1])}") for s, ex, nrs in new_rows
                  for m, (a, b) in ends.items() if m[1] == s and a[0] == b[0] == ex for nr in nrs]  # one-row merges
        def folded(s, ex, skip):   # the exemplar sits in a collapsed outline group of any level it belongs to
            lvl = lambda r: int(dict(rows.get((s, r), ())).get("outlineLevel", 0))   # noqa: E731
            for k in range(1, lvl(ex) + 1):
                for step in (1, -1):        # the group's summary row: below or above
                    r = ex + step
                    while r in skip or lvl(r) >= k:
                        r += step
                    if dict(rows.get((s, r), ())).get("collapsed") in ("1", "true"):
                        return True
            return False
        new = [("row", s, nr, tuple(a for a in rows[(s, ex)] if folded(s, ex, set(nrs)) or
                                    a[0] not in ("hidden", "collapsed")))
               for s, ex, nrs in new_rows if (s, ex) in rows for nr in nrs]   # hidden only inside a folded group
        return [it for it in items if it[0] != "cell" or it[4]] + [it for it in new if it[3]]
    try:
        obj_fail, obj_unsup, n_parts = O.compare(ref_pkg, out_pkg, edits, allowed_removed, adjust)
    except Exception as exc:
        obj_fail, obj_unsup, n_parts = [f"object inspection failed: {exc}"], [], 0
    checks.append(Check("objects", "Every part as the reference after the planned edits (names, tables, charts, "
                        "validation, formats, merges, notes, properties)",
                        "fail" if obj_fail else ("warn" if obj_unsup else "pass"),
                        f"{n_parts} parts compared in canonical form" + (f"; {len(obj_fail)} differences" if obj_fail
                                                                         else ""), (obj_fail + obj_unsup)[:50]))

    # 8. independent source reconciliation ------------------------------------------------------------
    rc, stats = reconcile(plan, bundle, out_model, region_rows, inputs)
    checks.append(rc)

    # 9. comparative-period provenance ---------------------------------------------------------------
    checks.append(_historical(plan, bundle, out_model, ref_model, fmap, region_rows, tables))
    checks.append(_placement(bundle, ref_model, out_model, fmap, region_rows, edits, ref_pkg, out_pkg))

    # 10. formula graph --------------------------------------------------------------------------------
    def graph_of(model):
        g = DependencyGraph()
        refs = 0
        for s, r, c, ci in model.formula_cells():
            info = analyse_formula((s, r, c), ci.formula or "", model.defined_name)
            refs += info.ref_errors
            g.add(info)
        return g, refs
    g_ref, ref_refs = graph_of(ref_model)
    g_out, out_refs = graph_of(out_model)
    lit_ref = sum((ci.formula or "").count("#REF!") for *_x, ci in ref_model.formula_cells())
    lit_out = sum((ci.formula or "").count("#REF!") for *_x, ci in out_model.formula_cells())
    cyc_ref, cyc_out = len(g_ref.cycles()), len(g_out.cycles())
    undefined = []
    for s, r, c, ci in out_model.formula_cells():
        info = g_out.formulas[(s, r, c)]
        for n in info.names:
            if out_model.defined_name(n, s) is None and "[" not in n and not _is_table(out_model, n):
                undefined.append(f"{s}!{cell_name(r, c)}: {n}")
    gf = []
    if out_refs > ref_refs or lit_out > lit_ref:
        gf.append(f"{max(out_refs - ref_refs, lit_out - lit_ref)} new #REF! references")
    if cyc_out > cyc_ref:
        gf.append(f"{cyc_out - cyc_ref} new circular reference groups")
    if undefined:
        gf.append(f"{len(undefined)} references to undefined names")
    checks.append(Check("formula_graph", "Formula/reference graph consistent", "fail" if gf else "pass",
                        "; ".join(gf) or f"{len(g_out.formulas)} formulas; no new #REF!, cycles or dangling names; "
                                         f"{formulas_changed} reference formulas remapped", undefined[:20]))

    # 11. numerical: independent engines ----------------------------------------------------------------
    incomplete_cells = set(_incomplete(g_out, plan))
    indep = _numerical(rep, out_path, out_model, ref_model, fmap, backends, incomplete_cells, g_out,
                       reference=bundle.reference)
    rep.calc["calc_pr"] = out_inv.workbook["calc"]
    rep.calc["full_calc_on_load"] = out_inv.workbook["calc"].get("fullCalcOnLoad") in ("1", "true")

    # 12. invariants ---------------------------------------------------------------------------------
    ev = Evaluator(out_model)
    inv_fail, inv_warn, inv_items = [], [], []
    for invar in bundle.blueprint.invariants:
        for ref in invar.cells:
            sheet, a1 = ref.rsplit("!", 1)
            r, c = split_cell(a1)
            fr = fmap(sheet, r)
            loc = f"{sheet}!{cell_name(fr, c)}" if fr else ref
            if fr is None:
                inv_fail.append(f"{invar.id}: control cell removed")
                continue
            if loc in incomplete_cells:
                inv_warn.append(f"{invar.id}: depends on missing inputs (not evaluable as complete)")
                continue
            if (sheet, fr, c) in indep:
                val = indep[(sheet, fr, c)]
            else:
                try:
                    val = ev.value(sheet, fr, c)
                except (Unverifiable, CircularReference) as exc:
                    inv_warn.append(f"{invar.id}: unverifiable ({exc})")
                    continue
            ok = (abs(float(val)) <= float(invar.tolerance)) if invar.kind == "zero" and isinstance(val, (int, float)) \
                and not isinstance(val, bool) else (val is True if invar.kind == "true" else False)
            inv_items.append(f"{invar.id} [{invar.status}] {loc} = {val!r}: {'ok' if ok else 'BROKEN'}")
            if not ok:
                (inv_fail if invar.status == "confirmed" else inv_warn).append(f"{invar.id}: {loc} = {val!r}")
            elif (sheet, fr, c) not in indep:         # the writer's own engine can break a control, never clear it
                inv_warn.append(f"{invar.id}: {loc} holds only by the built-in engine (not independent)")
    checks.append(Check("invariants", "Business invariants / controls",
                        "fail" if inv_fail else ("warn" if inv_warn else "pass"),
                        f"{len(bundle.blueprint.invariants)} invariants; {len(inv_fail)} broken (confirmed), "
                        f"{len(inv_warn)} need review", inv_items + inv_fail + inv_warn))

    # exceptions, lineage, summary ----------------------------------------------------------------
    rep.exceptions = [{"severity": e.severity, "kind": e.kind, "message": e.message, "refs": e.refs,
                       "proposal": e.proposal} for e in plan.exceptions]
    for o in plan.operations:
        for ln in o.get("lineage", []) or []:
            rep.lineage.append({"cell": f"{o['sheet']}!{o['cell']}", **ln})
        if o.get("provenance"):
            rep.lineage.append({"cell": f"{o['sheet']}!{o['cell']}", **o["provenance"]})
    statuses = Counter(e.status for e in plan.ledger)
    rep.summary = {
        "mapped": statuses.get("mapped", 0) + statuses.get("aggregated", 0),
        "inserted": statuses.get("new", 0),
        "missing": len(plan.expected.get("missing_cells", [])),
        "quarantined": statuses.get("quarantined", 0),
        "conflicts": statuses.get("conflict", 0),
        "formulas_changed": formulas_changed,
        "rows_inserted": sum(o["count"] for o in struct_ops if o["op"] == "insert_rows"),
        "rows_removed": sum(o["count"] for o in struct_ops if o["op"] == "delete_rows"),
        "incomplete_outputs": sorted(incomplete_cells),
        "plan_status": plan.status,
        "reconciliation": stats,
    }
    # unknown source values left blank make the output incomplete, whatever the plan expected
    return _finish(rep, plan, incomplete_cells or stats.get("blank_unknown"))


def _finish(rep: Report, plan: Plan, incomplete: set | int) -> Report:
    by = {c.id: c.status for c in rep.checks}

    def dim(ids):
        sts = [by[i] for i in ids if i in by]
        if "fail" in sts:
            return "failed"
        if "warn" in sts or len(sts) < len(ids):
            return "review"
        return "verified"
    structural = STRUCTURAL + (("excel_opens",) if "excel_opens" in by else ())   # only where Excel ran
    rep.statuses = {"structural": dim(structural), "semantic": dim(SEMANTIC), "numerical": dim(NUMERICAL)}
    if any(c.status == "fail" for c in rep.checks):
        rep.status = "failed"
    elif plan.status != "ready" or incomplete or any(v != "verified" for v in rep.statuses.values()):
        rep.status = "review_required"
    else:
        rep.status = "verified"
    return rep


def _numerical(rep, out_path, out_model, ref_model, fmap, backends, incomplete, graph, reference=None) -> dict:
    formula_cells = {(s, r, c): ci for s, r, c, ci in out_model.formula_cells()}
    # built-in oracle: self-consistency only (it is the writer's own engine)
    ev = Evaluator(out_model)
    mism, unver = [], 0
    outside = set()        # beyond the writer's engine: the writer may have taken their results from Excel
    for (s, r, c), ci in formula_cells.items():
        try:
            val = ev.value(s, r, c)
            if ci.cached is not None and not _same(val, ci.cached):
                mism.append(f"{s}!{cell_name(r, c)}: cached {ci.cached!r} vs built-in {val!r}")
        except Unverifiable:
            unver += 1
            outside.add((s, r, c))
        except CircularReference:
            unver += 1
    rep.checks.append(Check("calc_selfcheck", "Cached results consistent with the built-in engine (self-check)",
                            "fail" if mism else "pass",
                            f"{len(formula_cells)} formulas; {len(mism)} inconsistent; {unver} outside the built-in "
                            "subset (not used for certification)", mism[:30]))
    names = [s.name for s in out_model.sheets]
    chosen = B.available() if backends is None else [b for b in backends if b in ("formulas", "libreoffice", "excel")]
    cyclic = {k for comp in graph.cycles() for k in comp} if len(formula_cells) > B.WORKBOOK_MODE_MAX else set()
    results = [B.run(b, out_path, names, model=out_model, cyclic=cyclic) for b in chosen]
    good = [res for res in results if res.available and not res.failed]
    # the formulas package ignores row visibility: its SUBTOTAL/AGGREGATE results (and everything computed
    # from them) are not evidence on a workbook with hidden rows
    if any((d or {}).get("hidden") for sd in out_model.sheets for d in sd.row_dims.values()):
        blind = {k for k, ci in formula_cells.items() if _VIS.search(ci.formula or "")}
        blind |= graph.downstream(blind)
        for res in good:
            if res.name == "formulas":
                for k in blind:
                    res.values.pop(k, None)
    bad_engine = [f"{res.name}: {res.failed}" for res in results if res.failed]
    xl = next((res for res in results if res.name == "excel" and res.available), None)
    if xl is not None and xl.open_failed:
        if reference is not None and _excel_refuses(reference):
            rep.checks.append(Check("excel_opens", "Opens in Microsoft Excel", "warn",
                                    "Excel refuses to open the reference workbook too: the output inherits the "
                                    "problem (repair the reference in Excel and learn it again)", [xl.failed]))
        else:
            rep.checks.append(Check("excel_opens", "Opens in Microsoft Excel", "fail",
                                    "Excel refused to open the file (Excel would offer to repair it); it opens "
                                    "the reference", [xl.failed]))
    elif xl is not None and not xl.failed:
        rep.checks.append(Check("excel_opens", "Opens in Microsoft Excel", "pass",
                                f"opened read-only and recalculated by {xl.mode}"))
    anchors = out_model.array_anchors()
    # results that depend on when or where the workbook is calculated: the stored value is a snapshot
    unrepeatable = {k for k, info in graph.formulas.items() if UNREPEATABLE_FUNCS.intersection(info.functions)}
    if unrepeatable:
        unrepeatable = _downstream(graph, unrepeatable, anchors) | unrepeatable
    mismatch, uncovered, new_err, excel_only, not_evidence, open_err = [], set(), [], [], [], []
    agreed: dict = {}
    ref_errs = _ref_errors(ref_model, fmap)
    xl_good = next((res for res in good if res.name == "excel"), None)
    arr = _arrays(rep, out_model, formula_cells, anchors, graph, chosen, good, xl_good, unrepeatable,
                  mismatch, uncovered, excel_only, not_evidence)
    for (s, r, c), ci in formula_cells.items():
        loc = f"{s}!{cell_name(r, c)}"
        if (s, r, c) in unrepeatable:
            continue
        vals = [(res.name, res.values[(s, r, c)]) for res in good if (s, r, c) in res.values]
        # an error from a second engine (a function it lacks, a name it cannot resolve) is evidence only if the
        # stored value or another engine agrees; Excel, the reference implementation, is always evidence
        lone = [(n, v) for n, v in vals if n != "excel" and B.is_error(v) and not _same(v, ci.cached)
                and not any(m != n and _same(v, w) for m, w in vals)]
        not_evidence.extend(f"{loc}: {n} returns {v}, confirmed by neither the stored value nor another engine"
                            for n, v in lone)
        vals = [x for x in vals if x not in lone]
        if (s, r, c) in anchors:
            if (s, r, c) in arr["agreed"]:
                agreed[(s, r, c)] = arr["agreed"][(s, r, c)]
            vals = [(n, v) for n, v in vals if n == "excel"]      # for the error check below only
        elif not vals:
            uncovered.add(loc)
        else:
            for name, v in vals:
                if ci.cached is None:
                    uncovered.add(loc)
                    next(res for res in good if res.name == name).uncovered[(s, r, c)] = "no cached value"
                elif not _same(v, ci.cached):
                    mismatch.append(f"{loc}: cached {ci.cached!r} but {name} computes {v!r}")
            if (s, r, c) in outside and all(name == "excel" for name, _v in vals):
                uncovered.add(loc)             # Excel may have supplied this result: it cannot also certify it
                excel_only.append(loc)
            agreed[(s, r, c)] = vals[0][1]
        # a new error (computed, or stored outside an array): over an input the plan declares missing, or the
        # independent engine's own result from this period's inputs (the source's values, by reconciliation),
        # review; otherwise a failure
        errs = [str(v).upper() for _n, v in vals if isinstance(v, str) and B.is_error(v)]
        stored = _err(ci.cached) if (s, r, c) not in anchors else None
        err = errs[0] if errs else stored
        if err and ref_errs.get((s, r, c)) != err:
            if loc in incomplete:
                open_err.append(f"{loc}: evaluates to {err} (not an error in the reference)")
            elif stored == err and any(n != "excel" and str(v).upper() == err for n, v in vals):
                open_err.append(f"{loc} evaluates to {err} from this period's data; check the data or the formula")
            else:
                new_err.append(f"{loc}: evaluates to {err} (not an error in the reference)")
    uncovered -= set(incomplete)
    if not chosen:
        status, detail = "warn", "no independent calculation engine available (install 'formulas' or LibreOffice)"
    elif not good:
        status, detail = "warn", "independent engines could not evaluate the workbook: " + "; ".join(bad_engine)
    else:
        status = "fail" if mismatch else ("warn" if uncovered else "pass")
        detail = (f"{len(formula_cells)} formulas recomputed by {', '.join(r.name for r in good)}; "
                  f"{len(mismatch)} mismatches; {len(uncovered)} not independently covered")
        if excel_only:
            detail += (f" ({len(excel_only)} computed only by Excel, which may also have supplied the stored "
                       "result: a second engine must agree)")
    if anchors and good:
        detail += (f"; {len(anchors)} array formulas ({arr['cells']} result cells): {arr['checked']} checked whole "
                   f"(size and every cell) by a second engine")
        if arr["excel_only"]:
            detail += f", {arr['excel_only']} computed only by Excel (no second engine computes them: review)"
        if arr["open"]:
            detail += f", {arr['open']} not checked"
    if not_evidence:
        detail += (f"; {len(not_evidence)} errors from an engine that neither the stored value nor another engine "
                   "confirms were not taken as evidence (functions or names it does not support)")
    if unrepeatable:
        detail += (f"; {len(unrepeatable)} depend on TODAY/NOW/RAND/CELL/INFO: their result is set when the "
                   "workbook is calculated, so it is not compared (the formulas themselves are checked exactly)")
    rep.checks.append(Check("calculation", "Calculation equivalence (independent engine)", status, detail,
                            (mismatch + sorted(uncovered) + bad_engine)[:50]))
    rep.checks.append(Check("new_errors", "No new Excel errors",
                            "fail" if new_err else ("pass" if good and not open_err else "warn"),
                            (f"{len(new_err)} formulas newly evaluate to an error" + (
                                f"; {len(open_err)} more over inputs the plan declares missing or from this "
                                "period's data (review)"
                                if open_err else "")) if good else "not established (no independent engine)",
                            (new_err + open_err)[:30]))
    rep.calc |= {"engines": [{"name": r.name, "available": r.available, "failed": r.failed, "mode": r.mode,
                             "worker_peak_mb": r.worker_peak_mb,
                             "evaluated": len(r.values), "seconds": round(r.seconds, 2),
                             "not_covered": dict(list({f"{s}!{cell_name(rr, cc)}": why for (s, rr, cc), why
                                                       in r.uncovered.items()}.items())[:50])}
                            for r in results],
                "builtin": f"{ENGINE_NAME}/{ENGINE_VERSION} (self-check only)",
                "engine": ", ".join(r.name for r in good) or "none",
                "status": {"pass": "verified", "warn": "partial", "fail": "failed"}[status],
                "evaluated": len(formula_cells) - len(uncovered) - len(unrepeatable),
                "unverifiable": len(uncovered), "unrepeatable": len(unrepeatable), "excel_only": len(excel_only),
                "arrays": {"formulas": len(anchors), "result_cells": arr["cells"], "checked": arr["checked"],
                           "excel_only": arr["excel_only"], "not_checked": arr["open"]},
                "not_evidence": not_evidence[:50],
                "mismatches": len(mismatch)}
    return agreed


def _loc(key) -> str:
    return f"{key[0]}!{cell_name(key[1], key[2])}"


def _array_members(anchors: dict) -> dict:
    """Every stored-result cell of every array formula (its range but the formula's own cell) -> the formula."""
    out = {}
    for (s, r, c), ((r1, c1, r2, c2), _dyn) in anchors.items():
        for rr in range(r1, r2 + 1):
            for cc in range(c1, c2 + 1):
                if (rr, cc) != (r, c):
                    out[(s, rr, cc)] = (s, r, c)
    return out


def _downstream(graph, seeds: set, anchors: dict) -> set:
    """graph.downstream, also following array formulas to whatever reads their stored results."""
    out = graph.downstream(seeds)
    seen: set = set()
    while True:
        fresh = set()
        for a in ((out | seeds) & anchors.keys()) - seen:
            seen.add(a)
            (r1, c1, r2, c2), _dyn = anchors[a]
            fresh |= {(a[0], r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)} - {a}
        if not fresh:
            return out
        out |= graph.downstream(fresh)


def _self_reading(graph, anchors: dict) -> set:
    """Array formulas on a cycle once their stored results count as their own (one that reads, directly or
    through other formulas, a cell of its own range): local consistency proves nothing there."""
    members = _array_members(anchors)
    region = _downstream(graph, set(anchors), anchors) | set(anchors)

    def succ(k):
        out = [d for d in graph.dependents_of_cell(k) if d in region]
        if k in anchors:
            for m, a in members.items():
                if a == k:
                    out.extend(d for d in graph.dependents_of_cell(m) if d in region)
        return out
    index, low, on, stack, cyclic, counter = {}, {}, set(), [], set(), 0
    for root in region:
        if root in index:
            continue
        work = [(root, iter(succ(root)))]
        index[root] = low[root] = counter
        counter += 1
        stack.append(root)
        on.add(root)
        while work:
            node, it = work[-1]
            nxt = next(it, None)
            if nxt is not None:
                if nxt not in index:
                    index[nxt] = low[nxt] = counter
                    counter += 1
                    stack.append(nxt)
                    on.add(nxt)
                    work.append((nxt, iter(succ(nxt))))
                elif nxt in on:
                    low[node] = min(low[node], index[nxt])
                continue
            work.pop()
            if work:
                low[work[-1][0]] = min(low[work[-1][0]], low[node])
            if low[node] == index[node]:
                comp = []
                while True:
                    w = stack.pop()
                    on.discard(w)
                    comp.append(w)
                    if w == node:
                        break
                if len(comp) > 1 or node in succ(node):
                    cyclic |= set(comp) & anchors.keys()
    return cyclic


def _fit(rows: int, cols: int, vals: list, h: int, w: int) -> list:
    """A result placed in a legacy array formula's fixed range, as Excel does: a single row or column is
    repeated across the range, anything beyond the result is #N/A."""
    out = []
    for i in range(h):
        line = []
        for j in range(w):
            ii = 0 if rows == 1 else i
            jj = 0 if cols == 1 else j
            line.append(vals[ii][jj] if ii < rows and jj < cols else "#N/A")
        out.append(line)
    return out


def _arrays(rep, out_model, formula_cells, anchors, graph, chosen, good, xl, unrepeatable,
            mismatch, uncovered, excel_only, not_evidence) -> dict:
    """Array formulas: the whole stored result (the range's size and every cell in it) against each engine.

    Excel supplied these results (the writer's engine computes none), so Excel alone never certifies one: the
    formulas engine must compute the same result itself, from the formula's precedents, at the size of its
    own result (a dynamic array) or placed in the formula's fixed range (a legacy array formula)."""
    out = {"agreed": {}, "cells": 0, "checked": 0, "excel_only": 0, "open": 0}
    if not anchors:
        return out
    fa = None
    if "formulas" in chosen and any(res.name == "formulas" for res in good):
        cyclic = _self_reading(graph, anchors)
        fa = B.run_formulas_arrays(out_model, list(anchors), cyclic)
        if fa.failed or not fa.available:
            fa = None
    for key, ((r1, c1, r2, c2), dyn) in anchors.items():
        s, r, c = key
        loc = _loc(key)
        h, w = r2 - r1 + 1, c2 - c1 + 1
        out["cells"] += h * w
        if key in unrepeatable:
            continue
        ci = formula_cells[key]
        if ci.cached is None:              # left for Excel to compute when the file is opened
            uncovered.add(loc)
            out["open"] += 1
            continue
        stored = [[ci.cached if (i, j) == (0, 0) else out_model.cell(s, r1 + i, c1 + j).value for j in range(w)]
                  for i in range(h)]
        results = []
        if xl is not None and key in xl.arrays:
            results.append(("excel", xl.arrays[key]))
        if fa is not None and key in fa.arrays:
            results.append(("formulas", fa.arrays[key]))
        evidence, bad = [], []
        for name, (_kind, rows, cols, vals) in results:
            if not dyn:
                vals, rows, cols = _fit(rows, cols, vals, h, w), h, w
            diffs = []
            if (rows, cols) != (h, w):
                diffs.append(f"{loc}: stored result fills {cell_name(r1, c1)}:{cell_name(r2, c2)} ({h} x {w}) but "
                             f"{name} spills {rows} x {cols} ({cell_name(r, c)}:{cell_name(r + rows - 1, c + cols - 1)})")
            for i in range(min(rows, h)):
                for j in range(min(cols, w)):
                    if not _same(vals[i][j], stored[i][j]):
                        diffs.append(f"{s}!{cell_name(r1 + i, c1 + j)}: stored {stored[i][j]!r} but {name} computes "
                                     f"{vals[i][j]!r} (array formula at {loc})")
            if name == "formulas" and diffs and xl is not None and key in xl.arrays and \
                    any(B.is_error(v) for line in vals for v in line):
                not_evidence.append(f"{loc}: formulas returns an error in the array result where Excel computes "
                                    "another (a function it does not support)")
                continue
            if diffs:
                bad.extend(diffs)
            else:
                evidence.append(name)
        mismatch.extend(bad[:20])
        if bad:
            continue
        if any(n != "excel" for n in evidence):
            out["checked"] += 1
            out["agreed"][key] = ci.cached
        else:
            uncovered.add(loc)
            if evidence:
                excel_only.append(loc)
                out["excel_only"] += 1
            else:
                out["open"] += 1
                why = (fa.uncovered.get(key) if fa is not None else None) or "no engine computed its whole result"
                rep.calc.setdefault("array_not_covered", {})[loc] = why
    return out


def _cell_order(xml: bytes, sheet: str) -> list[str]:
    """Rows and cells must be stored in strictly increasing order, each cell inside its own row: openpyxl
    silently reorders them and keeps the last of two copies of a cell, so the model cannot see this. The stored
    used range (<dimension>) must cover every cell: readers that trust it skip the cells beyond it."""
    problems, row, col, dim = [], 0, 0, None
    for ev, el in ET.iterparse(io.BytesIO(xml), events=("start", "end")):
        tag = el.tag.rsplit("}", 1)[-1]
        if ev == "end":
            if tag == "row":
                el.clear()
        elif tag == "dimension":
            a, _, b = el.get("ref", "").partition(":")
            dim = (*split_cell(a), *split_cell(b or a)) if a else None
        elif tag == "row":
            r = int(el.get("r") or row + 1)
            if r <= row:
                problems.append(f"{sheet}: row {r} stored after row {row}")
            row, col = r, 0
        elif tag == "c":
            r, c = split_cell(el.get("r")) if el.get("r") else (row, col + 1)
            if r != row or c <= col:
                problems.append(f"{sheet}!{cell_name(r, c)}: stored out of order or twice")
            if dim and not (dim[0] <= r <= dim[2] and dim[1] <= c <= dim[3]):
                problems.append(f"{sheet}!{cell_name(r, c)}: outside the stored used range")
                dim = None                                  # reported once
            col = c
    return problems[:20]


def _styled(ci, raw: bytes) -> str:
    """A cell's style key, "" for the default format (stored or not)."""
    return "" if ci is None or ci.style_key in ("", _default_style(raw)) else ci.style_key


@functools.lru_cache(maxsize=2)
def _default_style(raw: bytes) -> str:
    """Style key of a cell that is not stored (the workbook's default format)."""
    wb = Workbook()
    apply_stylesheet(zipfile.ZipFile(io.BytesIO(raw)), wb)
    return _style_key(wb.active.cell(1, 1))


def _excel_refuses(raw: bytes) -> bool:
    """Whether Excel also refuses to open the reference (asked only when it refused the output)."""
    import tempfile
    with tempfile.TemporaryDirectory(prefix="ironxl-ref-") as tmp:
        path = Path(tmp) / "reference.xlsx"
        path.write_bytes(raw)
        return B.excel_compute(path, {}).open_failed


def _ref_errors(ref_model, fmap) -> dict:
    """Reference formula cells whose cached value is an Excel error, keyed by their output position."""
    out = {}
    for s, r, c, ci in ref_model.formula_cells():
        if _err(ci.cached):
            fr = fmap(s, r)
            if fr is not None:
                out[(s, fr, c)] = _err(ci.cached)
    return out


def _err(v) -> str | None:
    """The Excel error a stored or computed value is ('#N/A'), or None."""
    v = getattr(v, "code", v)
    return v.upper() if B.is_error(v) else None


def _placement(bundle, ref_model, out_model, fmap, region_rows, edits, ref_pkg, out_pkg) -> Check:
    """Where records land, judged from the reference alone (not from the plan): a formula field of one pattern
    keeps it on every row; a range that read all of a region's (or a section's) rows, or one group's block,
    reads exactly those rows of the output; a record linked from one statement line is not linked from two; a
    new statement line sits in a section that may take its record."""
    fail, notes, n, regs = [], [], 0, bundle.blueprint.regions
    k = lambda v: None if v is None else str(v).strip().casefold()                  # noqa: E731
    gk = lambda ci: None if ci is None else k(ci.value)                             # noqa: E731
    by_id = {r.id: r for r in regs}

    # every range the reference reads (cells, names, formats, validations, tables, charts), indexed by the region,
    # section or group block it covers: exactly, or with only header/blank rows around it (=SUM(C3:C11) over a
    # header and rows 4-11). Only text naming such a row pair is parsed.
    spans_of = {}
    for reg in regs:
        rows = sorted(rr.row for rr in reg.rows)
        if len(rows) > 1:
            spans_of.setdefault((_key(reg.sheet), rows[0], rows[-1]), [])
        g = next((f for f in reg.fields if f.role == "group"), None) if reg.kind == "records" else None
        for rs in (_blocks(reg, ref_model, g, gk) if g else {}).values():      # a one-person group is a block too
            spans_of.setdefault((_key(reg.sheet), rs[0], rs[-1]), [])
    data_rows = {(_key(reg.sheet), rr.row) for reg in regs for rr in reg.rows}
    his_at = defaultdict(set)
    for _s, lo, hi in spans_of:
        his_at[lo].add(hi)

    def near(a, b):                    # (lo, hi) of targets within a..b leaving at most _PAD rows either side
        return [(a + d, hi) for d in range(_PAD + 1) for hi in his_at.get(a + d, ()) if hi <= b <= hi + _PAD]
    ref_rr, out_rr = (O.range_readers(ref_pkg), O.range_readers(out_pkg)) if spans_of else ({}, {})
    readers = [(("cell", sd.name, r, c), sd.name, r, ci.formula) for sd in (ref_model.sheets if spans_of else ())
               for (r, c), ci in sd.cells.items() if ci.kind == "f" and ":" in (ci.formula or "")]
    readers += [(("name", key), key[1], None, t) for key, t in ref_model.names.items() if ":" in t]
    readers += [(ident, home, None, t) for ident, (home, t) in ref_rr.items() if ":" in t]
    texts = []
    for ident, home, hrow, text in readers:
        if not any(near(int(a), int(b)) for a, b in _ROW_PAIR.findall(text)):
            continue
        for i, (_a, _b, v) in enumerate(_safe_spans(text)):
            x = row_span(v, home)
            for lo, hi in near(x[1], x[2]) if x and ":" in v else ():
                tk = (_key(x[0]), lo, hi)
                if tk in spans_of and ((lo, hi) == (x[1], x[2]) or not (ident[0] == "name" and ident[1][0].lower().startswith("_xlnm")) and
                                       _no_data(ref_model, x[0], [*range(x[1], lo), *range(hi + 1, x[2] + 1)],
                                                x[3], x[4], data_rows)):
                    spans_of[tk].append((len(texts), i, x[3], x[4], lo - x[1], x[2] - hi))
        texts.append((ident, home, hrow, text))
    out_cache = {}

    def out_span(t, i):
        if t not in out_cache:
            ident, home, hrow, _text = texts[t]
            if ident[0] == "cell":
                fr = fmap(ident[1], ident[2])
                ot = None if fr is None else _formula_at(out_model, ident[1], fr, ident[3]) or ""
            elif ident[0] == "name":
                ot = out_model.names.get(ident[1])
            else:
                ot = (out_rr.get(ident) or (None, None))[1]
            out_cache[t] = False if ot is None else \
                [row_span(v, home) for _a, _b, v in _safe_spans(ot)]                 # a formula gone reads nothing
        sp = out_cache[t]
        return False if sp is False else (sp[i] if i < len(sp) else None)

    def covers(reg, lo, hi, own, want, what):
        nonlocal n
        cols = (min(f.col for f in reg.fields), max(f.col for f in reg.fields))
        for t, i, clo, chi, above, below in spans_of.get((_key(reg.sheet), lo, hi), ()):
            ident, home, hrow, text = texts[t]
            if not (cols[0] <= clo and chi <= cols[1]) or \
                    hrow is not None and _key(home) == _key(reg.sheet) and hrow in own:
                continue        # another table's columns; the region's own formulas: the pattern check
            osp = out_span(t, i)
            if osp is False:
                continue        # the reader is gone with its row, or is compared as an object
            n += 1
            if not want or want[-1] - want[0] + 1 != len(want) or not osp or \
                    (osp[1], osp[2]) != (want[0] - above, want[-1] + below):
                where = f"{ident[1]}!{cell_name(fmap(ident[1], ident[2]) or ident[2], ident[3])}" \
                    if ident[0] == "cell" else f"name {ident[1][0]}" if ident[0] == "name" else f"{ident[0]} {ident[1:]}"
                fail.append(f"{where}: reads {_span_txt(osp)} of {reg.sheet}, not exactly {what} rows "
                            f"{_rows_txt(want)}" + (f" and the {above + below} header/blank row(s) around them"
                                                    if above + below else "") +
                            f" (in the reference it read all of them, rows {lo}-{hi})")

    for reg in regs:
        rows, out_rows = sorted(rr.row for rr in reg.rows), region_rows(reg)
        own = set(rows) if reg.kind == "records" else set()
        if len(rows) > 1:
            covers(reg, rows[0], rows[-1], own, out_rows, f"the {reg.title or reg.id!r}")
        if reg.kind != "records":
            continue
        for f in (f for f in reg.fields if f.role == "formula"):
            cells = [ref_model.get(reg.sheet, r, f.col) for r in rows]
            live = [r for r in rows if fmap(reg.sheet, r) is not None]
            try:
                if not live or any(c is None or c.kind != "f" for c in cells) or \
                        len({relative_form(c.formula, r) for c, r in zip(cells, rows)}) != 1:
                    continue
                r0 = live[0]
                want = relative_form(translate_structural("=" + cells[rows.index(r0)].formula, reg.sheet, edits, r0),
                                     fmap(reg.sheet, r0))
            except ShadowUnsupported:
                continue
            for r in out_rows:
                n += 1
                oc = out_model.get(reg.sheet, r, f.col)
                try:
                    got = relative_form("=" + oc.formula, r) if oc is not None and oc.kind == "f" else None
                except ShadowUnsupported:
                    got = None
                if got != want:
                    fail.append(f"{reg.sheet}!{cell_name(r, f.col)}: {None if oc is None else oc.formula!r} breaks the "
                                f"pattern {want!r} every row of the column has")
        g = next((f for f in reg.fields if f.role == "group"), None)
        blocks = _blocks(reg, ref_model, g, gk) if g else {}
        out_by_group = defaultdict(list)
        for r in (out_rows if blocks else ()):
            out_by_group[gk(out_model.get(reg.sheet, r, g.col))].append(r)
        for v, rs in blocks.items():
            covers(reg, rs[0], rs[-1], own, sorted(out_by_group.get(v, ())), f"the '{v}'")
        one = {rs[0]: v for v, rs in blocks.items() if len(rs) == 1 and len(out_by_group.get(v, ())) > 1}
        for where in _cell_readers(ref_model, regs, reg, one, own) if one else ():
            notes.append(f"{where} reads the one row of a group that now has more; whether it reads the record or "
                         "the group is not known: left for review")
        lfs = [(m, next(f for f in m.fields if f.role == "link")) for m in regs if m.kind == "mirror" and
               m.source_region == reg.id and any(f.role == "link" for f in m.fields)]

        def linked(model, rowsets):     # source row -> statement lines linking it
            cnt = defaultdict(list)
            for (m, lf), mrows in zip(lfs, rowsets):
                for r in mrows:
                    t = _link_to(model, m.sheet, r, lf.col, reg.sheet)
                    if t:
                        cnt[t[1]].append((m.id, f"{m.sheet}!{cell_name(r, lf.col)}"))
            return cnt
        if not lfs:
            continue
        ref_links = linked(ref_model, [[rr.row for rr in m.rows] for m, _ in lfs])
        out_links = linked(out_model, [region_rows(m) for m, _ in lfs])
        if all(len(x) <= 1 for x in ref_links.values()):
            for r, where in out_links.items():
                n += 1
                if len(where) > 1:
                    fail.append(f"{reg.sheet} row {r} is linked from {len(where)} statement lines "
                                f"{[w for _m, w in where]}; every record of the reference was linked from at most one")
        # a statement line for a record its section did not list in the reference: a section that may take it
        had = defaultdict(set)              # section -> output rows of the records it linked in the reference
        for r, where in ref_links.items():
            for mid, _w in where:
                had[mid].add(fmap(reg.sheet, r))
        every = {rr.row for rr in reg.rows}
        full = {m.id for m, _ in lfs if every <= {r for r, w in ref_links.items() if any(x == m.id for x, _ in w)}}
        approved = {k(key): sec for key, sec in
                    (bundle.blueprint.rules.region_policies.get(reg.id, {}).get("sections") or {}).items()}
        for r, where in out_links.items():
            key, grp = gk(out_model.get(reg.sheet, r, reg.key_col)), gk(out_model.get(reg.sheet, r, g.col)) if g else None
            cands = [m.id for m, _ in lfs if not m.filter_values or grp in {k(x) for x in m.filter_values}]
            for mid, w in where:
                if r in had[mid]:
                    continue
                n += 1
                m = by_id[mid]
                ok = (approved.get(key) == mid or cands == [mid]) if key in approved else \
                    bool(m.filter_values) and mid in cands or cands == [mid] or not m.filter_values and mid in full
                if not ok:
                    fail.append(f"{w}: a new line in section {m.title or mid!r} for record {key!r} (group {grp!r}), "
                                f"which that section's filter {m.filter_values or 'none'} does not admit and no "
                                f"approved 'sections' rule gives it (sections that could take it: {cands})")
    for f, nt, m in (_chains(regs, ref_model, out_model, fmap, region_rows),
                     _lookup_lines(bundle.blueprint, ref_model, out_model, fmap, region_rows),
                     _renamed_labels(bundle.blueprint, ref_model, out_model, fmap, region_rows),
                     _category_lines(bundle.blueprint, ref_model, out_model, region_rows)):
        fail, notes, n = fail + f, notes + nt, n + m
    return Check("placement", "Records placed where the reference's own structure puts them (independent of the plan)",
                 "fail" if fail else "warn" if notes else "pass",
                 f"{n} placements checked" + (f"; {len(fail)} problems" if fail else ""), (fail + notes)[:50])


_PAD = 3            # header/blank rows a range may hold around the rows it totals
_CELLREF = re.compile(r"(?<![A-Za-z0-9_.])\$?([A-Za-z]{1,3})\$?(\d+)(?![\d(!:A-Za-z_])")


def _col_rows(text, home, sheet, col) -> set:
    """Rows of ``sheet`` column ``col`` a formula reads, as single cells or within ranges (not whole columns)."""
    rows = set()
    for _a, _b, v in _safe_spans(text):
        x = range_box(v, home)
        if x and _key(x[0]) == _key(sheet) and x[3] <= col <= x[4] and x[2] - x[1] < 1 << 16:
            rows.update(range(x[1], x[2] + 1))
    return rows


def _chains(regs, ref_model, out_model, fmap, region_rows):
    """A formula outside a region adding every row of one of its columns cell by cell (=B4+B5+...+B9, or
    =SUM(B4,B5,...)) reads the whole region: in the output it must read exactly the region's rows."""
    fail, n, targets = [], 0, defaultdict(list)
    for reg in (r for r in regs if len(r.rows) > 1):
        for col in {f.col for f in reg.fields if f.role in ("input", "formula", "link", "historical")}:
            targets[col].append((reg, {rr.row for rr in reg.rows}))
    for fs, fr, fc, ci in ref_model.formula_cells() if targets else ():
        found = defaultdict(set)
        for c, r in _CELLREF.findall(ci.formula or ""):
            found[_col_num(c)].add(int(r))
        for col, rs in found.items():
            for reg, rows in targets.get(col, ()):
                if not rows <= rs or _key(fs) == _key(reg.sheet) and fr in rows:
                    continue
                singles = {x[1] for _a, _b, v in _safe_spans(ci.formula or "") if ":" not in v
                           for x in [row_span(v, fs)] if x and _key(x[0]) == _key(reg.sheet) and x[3] == col}
                ofr = fmap(fs, fr)
                if not rows <= singles or ofr is None:
                    continue
                n += 1
                read = _col_rows(ci.formula or "", fs, reg.sheet, col)
                want = set(region_rows(reg)) | {fmap(reg.sheet, r) for r in read - rows} - {None}
                ot = _formula_at(out_model, fs, ofr, fc)
                got = _col_rows(ot, fs, reg.sheet, col) if ot else set()
                if got != want:
                    fail.append(f"{fs}!{cell_name(ofr, fc)}: adds up {reg.sheet} column {col} row by row; it reads "
                                f"rows {_rows_txt(sorted(got))}, not the region's {_rows_txt(sorted(want))}")
    return fail, [], n


def _lookup_lines(bp, ref_model, out_model, fmap, region_rows):
    """A region the reference reads line by line by key (VLOOKUP, INDEX/MATCH, SUMIF... on at least half of its
    records' keys): in the output every record has such a line and every line's key is a record. Whether a new record
    belongs on the statement cannot be told from the reference alone, so a gap is left for review."""
    notes, n = [], 0
    regs = [r for r in bp.regions if r.kind == "records" and len(r.rows) > 1]

    def keyed(model, reg, rows, skip):    # key -> cells looking it up in ``reg``'s key column
        out = defaultdict(list)
        for fs, fr, fc, ci in model.formula_cells():
            if not _READERS.search(ci.formula or "") or _key(fs) == _key(reg.sheet) and fr in skip:
                continue
            for crit, rng, rule in lookups(_a1(model, fs, fr, fc, ci.formula)):
                x = range_box(rng, fs)
                if not x or _key(x[0]) != _key(reg.sheet) or x[1] > rows[0] or x[2] < rows[-1] or \
                        x[3] != reg.key_col or rule == "row" or rule == "one" and x[4] != x[3]:
                    continue
                if crit[0] == "cell":
                    c = row_span(crit[1], fs)
                    v = _value(model.get(c[0], c[1], c[3])) if c and c[1] == c[2] and c[3] == c[4] else None
                else:
                    v = crit[1]
                if v is not None:
                    out[key_text(v)].append(f"{fs}!{cell_name(fr, fc)}")
        return out
    ignored = {key_text(k) for k in bp.rules.ignore_keys}
    for reg in regs if any(_READERS.search(ci.formula or "") for *_x, ci in ref_model.formula_cells()) else ():
        rows = sorted(rr.row for rr in reg.rows)
        ref_keys = {key_text(rr.key) for rr in reg.rows}
        ref_looked = keyed(ref_model, reg, rows, set(rows))
        if len(ref_keys & set(ref_looked)) * 2 < len(ref_keys):
            continue                          # parameters, not lines: under half the records are looked up
        out_rows = region_rows(reg)
        out_keys = {key_text(_value(out_model.get(reg.sheet, r, reg.key_col))) for r in out_rows} - {None}
        out_looked = keyed(out_model, reg, out_rows, set(out_rows)) if out_rows else {}
        for k in sorted(out_keys - set(out_looked) - (ref_keys - set(ref_looked)) - ignored):
            n += 1
            notes.append(f"{reg.sheet}: record {k!r} has no line looking it up, though the reference's lines look up "
                         "its records by key: left for review")
        for k in sorted(set(out_looked) - out_keys):
            if k in ref_keys:
                n += 1
                notes.append(f"{', '.join(out_looked[k][:3])}: look(s) up {k!r}, no longer a record of {reg.sheet}: "
                             "left for review")
    return [], notes, n


_READERS = re.compile(r"\b(?:(?:SUM|COUNT|AVERAGE)IFS?|MAXIFS|MINIFS|[VHX]?LOOKUP|MATCH)\s*\(", re.I)  # by name


def _a1(model, sheet, row, col, formula) -> str:
    """``formula`` with its Excel Table structured references as the A1 ranges they denote (as the engines read
    it), so a reader through ``Orders[Account]`` is found like one through ``B4:B9``."""
    f = formula or ""
    return (engine_formula(f, sheet, row, model.table_defs(), col) or f) if "[" in f else f


def _respelled(bp, plan, tables, out_model, region_rows, planned) -> list[str]:
    """A key, label or category written from a source in a spelling other than the source's own text (stripped):
    an identity folding (case, punctuation, '&'/'and'). Where a formula of the output reads that column by name, it
    now matches a name the source does not use: left for review, unless an approved rule writes it so (a category
    by the region's 'reclassify' of the record, a key by an alias of the source's text). Respellings no formula
    reads by name pass."""
    regs, cells = {r.id: r for r in bp.regions}, defaultdict(list)    # (sheet, col) -> respelled cells
    for b in plan.bindings:
        reg, table = regs.get(b.region_id), tables.get(b.table)
        if reg is None or not table:
            continue
        cols = {reg.key_col: b.key_column} | {f.col: b.group_column for f in reg.fields if f.role == "group"
                                              and b.group_column} | \
            {f.col: b.label_columns[f.id] for f in reg.fields if f.id in b.label_columns}
        recs = defaultdict(list)
        for _l, rec in table:
            recs[key_text(rec.get(b.key_column))].append(rec)
        recl = {key_text(k): v for k, v in (bp.rules.region_policies.get(reg.id, {}).get("reclassify") or {}).items()}
        alias = {str(k).strip(): v for scope in ("*", reg.id) for k, v in bp.rules.aliases.get(scope, {}).items()}
        for row in region_rows(reg):
            got = recs.get(key_text(_value(out_model.get(reg.sheet, row, reg.key_col))), ())
            for col, src in cols.items() if len(got) == 1 else ():
                o, have, text = planned.get((reg.sheet, row, col)), _value(out_model.get(reg.sheet, row, col)), \
                    got[0].get(src)
                if o and o["op"] == "set_value" and isinstance(have, str) and isinstance(text, str) and \
                        have != text.strip() and have != (alias.get(text.strip()) if col == reg.key_col else recl.get(
                            key_text(got[0].get(b.key_column))) if src == b.group_column else None):
                    cells[(_key(reg.sheet), col)].append((reg.sheet, row, col, have, text.strip()))
    out, seen = [], set()
    for fs, fr, fc, ci in out_model.formula_cells() if cells else ():
        if not _READERS.search(ci.formula or ""):
            continue
        for _crit, rng, rule in lookups(_a1(out_model, fs, fr, fc, ci.formula)):
            x = range_box(rng, fs)
            for s, r, c, have, text in (it for (sk, col), its in cells.items() if x and _key(x[0]) == sk and
                                        x[3] <= col <= (x[3] if rule == "first" else x[4]) for it in its):
                if (s, r, c) not in seen and (r == x[1] if rule == "row" else x[1] <= r <= x[2]):
                    seen.add((s, r, c))
                    out.append(f"{s}!{cell_name(r, c)}: written {have!r} where the source reads {text!r}; "
                               f"{fs}!{cell_name(fr, fc)} reads that column by name: left for review")
    return out


def _named(model, sheet, col, rows) -> tuple[set, bool]:
    """The names formulas outside ``rows`` look up by name in ``sheet`` column ``col`` over those rows (a literal
    criterion, or a criterion cell's value), as identity text; and whether a criterion could not be told."""
    names, unknown = set(), False
    for fs, fr, fc, ci in model.formula_cells():
        if not _READERS.search(ci.formula or "") or _key(fs) == _key(sheet) and fr in rows:
            continue
        for crit, rng, rule in lookups(_a1(model, fs, fr, fc, ci.formula)):
            x = range_box(rng, fs)
            if not x or _key(x[0]) != _key(sheet) or not x[3] <= col <= (x[3] if rule == "first" else x[4]) or \
                    rule == "row" or not any(x[1] <= r <= x[2] for r in rows):
                continue
            c = row_span(crit[1], fs) if crit[0] == "cell" else None
            cc = model.get(c[0], c[1], c[3]) if c and c[1] == c[2] and c[3] == c[4] else None
            v = crit[1] if crit[0] != "cell" else None if cc is None else cc.cached if cc.kind == "f" else cc.value
            if v is None or _err(v) or isinstance(v, str) and re.search(r"[*?<>=~]", v):
                unknown = True                    # a wildcard, a comparison or a value not told: any name
            else:
                names.add(key_text(v))
    return names, unknown


def _category_lines(bp, ref_model, out_model, region_rows):
    """A region whose categories the reference's formulas outside it look up by name, every one of them (or by a
    criterion that cannot be told: the cautious side), is broken down by category: a category new in the output
    that no reader of the output names has no line, and the breakdown no longer adds up to its total. Left for
    review. Readers naming only some categories pick lines out; a new category passes them."""
    notes, n = [], 0
    for reg in bp.regions:
        g = next((f.col for f in reg.fields if f.role == "group"), None)
        rows = {rr.row for rr in reg.rows}
        if g is None or not rows:
            continue
        cats = {key_text(_value(ref_model.get(reg.sheet, r, g))) for r in rows} - {None}
        named, unknown = _named(ref_model, reg.sheet, g, rows)
        if not (unknown or named and cats <= named):
            continue
        out_rows = set(region_rows(reg))
        out_named, _u = _named(out_model, reg.sheet, g, out_rows)
        new = {}
        for r in sorted(out_rows):
            v = _value(out_model.get(reg.sheet, r, g))
            if key_text(v) not in cats | out_named | {None}:
                new.setdefault(key_text(v), v)
        for v in new.values():
            n += 1
            notes.append(f"{reg.sheet}: new category {v!r} has no line among the formulas that read every category "
                         "of the region by name: the breakdown no longer adds up to its total; left for review")
    return [], notes, n


def _renamed_labels(bp, ref_model, out_model, fmap, region_rows):
    """A label the reference's formulas outside its region look up by name (SUMIF, VLOOKUP, MATCH... on a typed
    name, or on a criterion that cannot be told, which may be any name in the column): renamed in the output with
    its old name nowhere left in that column, those formulas find nothing. A criterion that is itself a formula
    reading the column follows the rename. Readers and names as the matcher finds and compares them."""
    fail, n, looked = [], 0, defaultdict(set)          # (region, column) -> names looked up (... for any)
    regs = [(reg, f.col, {rr.row for rr in reg.rows}) for reg in bp.regions for f in reg.fields if f.role == "label"]

    def name(v):                # as the matcher compares names: case, spacing and punctuation aside
        if not isinstance(v, str):
            return v
        return re.sub(r"\s+", " ", re.sub(r"[^\w]+", " ", v.strip().casefold().replace("&", " and "))).strip()
    for fs, fr, fc, ci in ref_model.formula_cells() if regs else ():
        for crit, rng, rule in lookups(_a1(ref_model, fs, fr, fc, ci.formula)) if _READERS.search(ci.formula or "") else ():
            x, c = range_box(rng, fs), row_span(crit[1], fs) if crit[0] == "cell" else None
            cc = ref_model.get(c[0], c[1], c[3]) if c and c[1] == c[2] and c[3] == c[4] else None
            v = name(crit[1]) if crit[0] != "cell" else ... if cc is None or cc.kind == "f" else name(cc.value)
            for reg, col, rows in regs if x else ():
                if _key(x[0]) == _key(reg.sheet) and not (_key(fs) == _key(reg.sheet) and fr in rows) and \
                        x[3] <= col <= (x[3] if rule == "first" else x[4]) and \
                        (x[1] in rows if rule == "row" else x[1] <= max(rows) and x[2] >= min(rows)) and \
                        not (cc is not None and _col_rows(_a1(ref_model, c[0], c[1], c[3], cc.formula), c[0], reg.sheet,
                                                          col) & rows):
                    looked[(reg.id, col)].add(v)
    for reg, col, rows in regs:
        names = looked.get((reg.id, col))
        now = {name(_value(out_model.get(reg.sheet, r, col))) for r in region_rows(reg)} if names else ()
        for r in sorted(rows) if names else ():
            o, old = fmap(reg.sheet, r), _value(ref_model.get(reg.sheet, r, col))
            if o is None or old is None:
                continue
            n += 1
            new = _value(out_model.get(reg.sheet, o, col))
            if name(new) != name(old) and name(old) not in now and names & {name(old), ...}:
                fail.append(f"{reg.sheet}!{cell_name(o, col)}: formulas look {old!r} up by name; it is gone (the "
                            f"cell now reads {new!r})")
    return fail, [], n


def _no_data(model, sheet, rows, clo, chi, data_rows) -> bool:
    """Header or spacer rows: no region's record, and no value a total would count (numbers, formulas, booleans,
    errors) in columns clo..chi."""
    return all((_key(sheet), r) not in data_rows for r in rows) and \
        all(ci is None or ci.kind in ("blank", "s") for r in rows for ci in
            (model.get(sheet, r, c) for c in range(clo, chi + 1)))


def _cell_readers(model, regs, reg, one, own) -> list[str]:
    """Formulas reading a single cell of a one-row group block of ``reg`` (rows in ``one``), other than statement
    links (the blueprint's mirror link cells) and the region's own formulas."""
    links = {(m.sheet, rr.row, f.col) for m in regs if m.kind == "mirror" for f in m.fields if f.role == "link"
             for rr in m.rows}
    cols = (min(f.col for f in reg.fields), max(f.col for f in reg.fields))
    out = []
    for fs, fr, fc, ci in model.formula_cells():
        text = _a1(model, fs, fr, fc, ci.formula)
        if (fs, fr, fc) in links or _key(fs) == _key(reg.sheet) and fr in own or not any(str(r) in text for r in one):
            continue
        for _a, _b, v in _safe_spans(text):
            x = row_span(v, fs)
            if x and ":" not in v and _key(x[0]) == _key(reg.sheet) and x[1] in one and cols[0] <= x[3] <= cols[1]:
                out.append(f"{fs}!{cell_name(fr, fc)}")
    return out


_ROW_PAIR = re.compile(r"[A-Za-z]{0,3}\$?(\d+):\$?[A-Za-z]{0,3}\$?(\d+)")


def _safe_spans(text):
    try:
        return _operand_spans("=" + text)
    except ShadowUnsupported:
        return []


def _blocks(reg, model, g, gk) -> dict:
    """group value -> its reference rows, for each group whose rows are one contiguous block of the region."""
    by_group = defaultdict(list)
    for rr in reg.rows:
        by_group[gk(model.get(reg.sheet, rr.row, g.col))].append(rr.row)
    return {v: sorted(rs) for v, rs in by_group.items() if max(rs) - min(rs) + 1 == len(rs)}


def _span_txt(sp) -> str:
    return "nothing" if not sp else f"rows {sp[1]}-{sp[2]}"


def _rows_txt(rows) -> str:
    return "(none)" if not rows else f"{rows[0]}-{rows[-1]}" if rows[-1] - rows[0] + 1 == len(rows) else str(rows)


def _present(bp, owner, b, tabs) -> tuple[set, object]:
    """The identities the current-period sources still hold (read by the bound columns), and how a reference row's
    identity is read to compare with them: its key, or each field of the approved ``key_fields`` identity (customer
    + invoice). Keys of the region that ``key_text`` reads alike ('AA+', 'AA', 'AA-') are compared by their text."""
    start = month_axis_start(owner)
    seen = defaultdict(set)
    for rr in owner.rows:
        seen[key_text(rr.key, bp.period.reference, start)].add(str(rr.key).strip().casefold())
    clash = {k for k, v in seen.items() if len(v) > 1}
    aliases = _aliases(bp, owner)
    fids = bp.rules.key_fields.get(owner.id) or ["key"]       # the approved identity, never the plan's
    cols = {f.id: f.col for f in owner.fields}

    def one(v, year):
        k = key_text(v, year, start)
        return str(v).strip().casefold() if k in clash and v is not None else k

    def parts(key, other):
        return tuple(key if f == "key" else other(f) for f in fids)
    present = set()
    for _l, rec in (x for t in tabs for x in t):   # each record, by its key and the reference key it is an alias of
        k = one(rec.get(b.key_column), b.period or bp.period.reference)
        present |= {parts(x, lambda f: key_text(rec.get(b.group_column if f == owner.group_field else
                                                         b.key_columns.get(f)))) for x in (k, aliases.get(k)) if x}

    def ident(rr, model):            # the identity of a reference row of ``owner``
        return parts(one(rr.key, bp.period.reference), lambda f: key_text(
            rr.group if f == owner.group_field else _value(model.get(owner.sheet, rr.row, cols.get(f)))))
    return present, ident


def _link_to(model, sheet, row, col, target):
    """(sheet, row, col, sign) of the cell of ``target`` that the formula at sheet!row,col links to, if it is one."""
    ci = model.get(sheet, row, col)
    t = single_link("=" + ci.formula, sheet) if ci is not None and ci.kind == "f" else None
    return t if t and _key(t[0]) == _key(target) else None


def _pattern(formula, row):
    try:
        return relative_form("=" + formula, row)
    except ShadowUnsupported:
        return None


def _value(ci):
    return None if ci is None else ci.value


def _formula_at(model, sheet, row, col):
    ci = model.get(sheet, row, col) if row else None
    return ci.formula if ci is not None and ci.kind == "f" else None


def _historical(plan, bundle, out_model, ref_model, fmap, region_rows, tables) -> Check:
    """Each comparative column's label period must equal the period of the data under it."""
    bp = bundle.blueprint
    tgt = plan.params.get("period")
    rp, tp = _period(bp.period.reference), _period(tgt)       # a year, a quarter or a month
    delta = tp[1] - rp[1] if tp and rp else 0
    moved = bool(delta) or bool(tp and tp[0] != "Y" and tp != rp)       # a roll within a year moves it too
    sv = {(o["sheet"], o["row"], o["col"]): o for o in plan.operations if o["op"] == "set_value"}
    prov = {k: o for k, o in sv.items() if o.get("provenance")}
    fail, notes, n = [], [], 0
    ref_eval = None
    regions = {r.id: r for r in bp.regions}

    def links(row) -> list:         # (key, sign) of the record the output row links
        src, out = regions.get(reg.source_region or ""), []
        for f in (f for f in reg.fields if f.role == "link" and src is not None):
            t = _link_to(out_model, reg.sheet, row, f.col, src.sheet)
            if t:
                out.append((key_text(_value(out_model.get(src.sheet, t[1], src.key_col))), t[3]))
        return out

    def own_keys(row) -> set:       # the output row's record: its own key, and the key of the record it links
        return ({key_text(_value(out_model.get(reg.sheet, row, reg.key_col)))} | {k for k, _s in links(row)}) - {None}
    for reg in bp.regions:
        for f in reg.fields:
            if f.role != "historical":
                continue
            fy = int(f.period) if (f.period or "").isdigit() else None
            pol = (bp.rules.historical.get(f"{reg.id}:{f.id}") or bp.rules.region_policies.get(reg.id, {}).get(
                "fields", {}).get(f.id, {}) or {}).get("policy") or bp.rules.region_policies.get(reg.id, {}).get("historical")
            back = {fmap(reg.sheet, rr.row): rr.row for rr in reg.rows}
            for row in region_rows(reg) if pol in (None, "retain") or not delta else ():
                if (reg.sheet, row, f.col) in sv:   # retained (or unresolved): the reference's own value, or blank
                    a, b = out_model.get(reg.sheet, row, f.col), ref_model.get(reg.sheet, back.get(row) or 0, f.col)
                    if (a.kind if a else "blank") != (b.kind if b else "blank") or not _same(_value(a), _value(b)):
                        fail.append(f"{reg.sheet}!{cell_name(row, f.col)}: retained comparative {_value(a)!r} where "
                                    f"the reference holds {_value(b)!r}")
            hrow = fmap(reg.sheet, reg.header_row) if reg.header_row else None
            hci = out_model.get(reg.sheet, hrow, f.col) if hrow else None
            years = re.findall(r"(?<!\d)(19\d{2}|20\d{2})(?!\d)", str(hci.value)) \
                if hci is not None and hci.value is not None else []
            label = int(years[-1]) if years else None
            if label is None or fy is None:
                notes.append(f"{reg.sheet} column {f.col}: comparative period label not identifiable")
                continue
            if label not in (fy, fy + delta):
                fail.append(f"{reg.sheet}!{cell_name(hrow, f.col)}: labelled FY{label}; a FY{fy} comparative may "
                            f"only read FY{fy} (not rolled) or FY{fy + delta} (rolled {delta:+d})")
            for row in region_rows(reg):
                ci = out_model.get(reg.sheet, row, f.col)
                if ci is None or ci.kind == "blank":
                    continue
                n += 1
                loc = f"{reg.sheet}!{cell_name(row, f.col)}"
                op = prov.get((reg.sheet, row, f.col))
                if op is None and label == fy:
                    continue        # untouched reference data under its own label: compared by cell parity
                if op is None:
                    fail.append(f"{loc}: {ci.value!r} sits under FY{label} with no recorded FY{label} source")
                    continue
                pv = op["provenance"]
                if str(pv.get("period")) != str(label):
                    fail.append(f"{loc}: data for FY{pv.get('period')} under a FY{label} label")
                    continue
                got = _dec(ci.value)
                if pv.get("source") == "reference":
                    s2, a1 = pv["cell"].rsplit("!", 1)
                    rr, cc = split_cell(a1)
                    g = next((x for x in reg.fields if x.col == cc), None)
                    if g is None or g.period != str(label) or _key(s2) != _key(reg.sheet):
                        fail.append(f"{loc}: reference column {pv['cell']} is not FY{label}")
                        continue
                    if key_text(_value(ref_model.get(s2, rr, reg.key_col))) not in own_keys(row):
                        fail.append(f"{loc}: FY{label} value cited from {pv['cell']}, the reference row of "
                                    f"{_value(ref_model.get(s2, rr, reg.key_col))!r}, not of this line's record")
                        continue
                    rci = ref_model.get(s2, rr, cc)
                    want = None
                    if rci is not None and rci.kind == "n":
                        want = float(rci.value)
                    elif rci is not None and rci.kind == "f":
                        lk = single_link("=" + rci.formula, s2)
                        tci = ref_model.get(*lk[:3]) if lk else None
                        if isinstance(rci.cached, (int, float)) and not isinstance(rci.cached, bool):
                            want = float(rci.cached)
                        elif tci is not None and tci.kind == "n":       # a link, followed without an engine
                            want = float(tci.value) * lk[3]
                        else:                  # only the planner's own engine computes it: it can contradict, not confirm
                            notes.append(f"{loc}: reference value {pv['cell']} computed only by the built-in engine")
                            ref_eval = ref_eval or Evaluator(ref_model)
                            try:
                                v = ref_eval.value(s2, rr, cc)
                                want = float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None
                            except Exception:
                                want = None
                    if want is None or got is None or not _same(float(got), want):
                        fail.append(f"{loc}: {ci.value!r} != reference FY{label} value {want!r} at {pv['cell']}")
                else:
                    role = next((i.get("role") for i in plan.inputs if i["name"] == pv.get("table")), None)
                    if role != f"history:{label}" or str(label) == str(tgt):
                        fail.append(f"{loc}: under a FY{label} label but taken from input {pv.get('table')!r}, "
                                    f"which was supplied as {role or 'no input'!r}, not as FY{label} history")
                        continue
                    table = tables.get(pv.get("table"), [])
                    recs = dict(table)
                    rec = recs.get(pv.get("line"))
                    if rec is None:
                        fail.append(f"{loc}: FY{label} source record {pv.get('table')}:{pv.get('line')} not found")
                        continue
                    b = next((x for x in plan.bindings if x.table == pv.get("table")), None)
                    col = b.field_map.get(pv.get("field")) if b else None
                    fld = next((x for x in reg.fields if x.id == pv.get("field")), None)     # read as the plan reads
                    v, ok = to_decimal(rec.get(col), *column_rules(
                        region_currency(reg), [r.get(col) for _l, r in table], getattr(table, "decimal_comma", False),
                        fld is not None and fld.unit == "percent", fld is not None and points(fld), col, True)) \
                        if col else (None, False)
                    sign = next((s for _k, s in links(row)), 1)     # the line's own link sign; a record's: 1
                    if not ok or v is None or got is None or got != v * sign:
                        fail.append(f"{loc}: {ci.value!r} != FY{label} source value {v} "
                                    f"({pv.get('table')}:{pv.get('line')})")
                    elif key_text(rec.get(b.key_column)) != key_text(pv.get("key")) or not own_keys(row) & (
                            {key_text(rec.get(b.key_column))} | {a.get(key_text(rec.get(b.key_column))) for a in (
                                _aliases(bp, regions[x]) for x in (b.region_id, reg.id) if x in regions)}):
                        fail.append(f"{loc}: FY{label} value taken from the record {rec.get(b.key_column)!r}, not "
                                    "this line's own")
    # a period label over typed values may change only over a rolled comparative or a mapped region's data
    # (formulas below a label are recomputed from current inputs and checked by the calculation checks)
    mapped = {b.region_id for b in plan.bindings}
    may = {(r.sheet, r.header_row, f.col) for r in bp.regions for f in r.fields
           if f.role == "historical" or r.id in mapped and f.role in ("input", "link", "formula")}
    for sd in ref_model.sheets:
        for (r, c), ci in sd.cells.items():
            below, fr = sd.cells.get((r + 1, c)), fmap(sd.name, r)
            oc = out_model.get(sd.name, fr, c) if fr else None
            if ci.kind == "s" and re.search(r"(?<!\d)(19|20)\d{2}(?!\d)", str(ci.value)) and below is not None and \
                    below.kind == "n" and (oc and oc.value) != ci.value and (sd.name, r, c) not in may:
                fail.append(f"{sd.name}!{cell_name(fr or r, c)}: period label {ci.value!r} became "
                            f"{oc and oc.value!r} over typed values that are neither rolled nor mapped")
    # every period label and title the blueprint recorded names the new period: its years rolled, nothing else
    years = {int(y) for y in (bp.period.years or (bp.period.reference, bp.period.prior)) if y and y.isdigit()} | \
        ({rp[1]} if rp and not bp.period.years else set())
    hist_heads = {(r.sheet, r.header_row, f.col) for r in bp.regions for f in r.fields if f.role == "historical"}
    rolled, series, last = [], defaultdict(set), -1     # Q or M -> the quarters or months the workbook's labels name
    for ref in bp.period.cells:
        sheet, a1 = ref.rsplit("!", 1)
        ci = ref_model.get(sheet, *split_cell(a1))
        for k, v, y in _subs(ci.value) if ci is not None and ci.kind == "s" else ():
            series[k].add(v)
            if y is not None and tp and tp[0] != "Y" and (k == "M" or tp[0] == "Q"):    # at the plan's grain
                last = max(last, y * 4 + (v - 1 if k == "Q" else (v - 1) // 3) if tp[0] == "Q" else y * 12 + v - 1)
    unit = {"Q": 4, "M": 12}.get(tp[0]) if tp else None
    step = tp[1] * unit + tp[2] - 1 - last if unit and last >= 0 else None     # periods from the reference's latest
    axis = not tp or any(len(v) > 1 for v in series.values())
    dated = {}                       # a date a period label names -> that date for the plan's period (None: untold)

    def roll(d):
        return _period_date(d, tp, delta, step, axis)
    for ref in bp.period.cells:
        sheet, a1 = ref.rsplit("!", 1)
        r, c = split_cell(a1)
        ci, fr = ref_model.get(sheet, r, c), fmap(sheet, r)
        if ci is None or fr is None or (sheet, r, c) in hist_heads:
            continue            # gone with its row; a comparative header: checked with its data above
        oc = out_model.get(sheet, fr, c)
        got = oc.value if oc is not None else None
        if ci.kind == "d" and moved and isinstance(ci.value, dt.date):
            n += 1                          # a period date: the plan's period's own (rule E)
            old, e = _day(ci.value), roll(_day(ci.value))
            if e is None or _day(got) != e:
                (notes if e is None and _day(got) == old else fail).append(
                    f"{sheet}!{cell_name(fr, c)}: period date {_day(got)} where {old} " + (
                        "does not mark the start or end of a period: left for review" if e is None else
                        f"should read {e} for period {tgt}"))
            else:
                rolled.append((sheet, r, c))
            continue
        if ci.kind not in ("s", "n"):
            if moved:
                notes.append(f"{ref}: a {ci.kind!r} period cell is not rolled to {tgt}: left for review")
            continue
        if not any(y in years for y in (_periods(ci.value) if ci.kind == "s" else
                                        [int(ci.value)] if float(ci.value).is_integer() else [])):
            continue
        # the dates a label names are checked as dates; its other years, quarters and months as periods
        n += 1
        dates = [d for *_s, d in _dates(ci.value)] if ci.kind == "s" else []
        was = _periods(_undate(ci.value)) if ci.kind == "s" else [int(ci.value)]
        want = [y + delta if y in years else y for y in was]
        have = _periods(_undate(got)) if ci.kind == "s" and isinstance(got, str) else \
            [int(got)] if isinstance(got, (int, float)) and not isinstance(got, bool) and float(got).is_integer() \
            else None
        below = ref_model.get(sheet, r + 1, c)
        if got != ci.value and (have is None or ci.kind == "s" and (
                not isinstance(got, str) or _unyear(got) != _unyear(ci.value))):
            fail.append(f"{sheet}!{cell_name(fr, c)}: {got!r} where the period label {ci.value!r} may change only "
                        "in its periods")
            continue
        # its quarters and months: the plan's own at the plan's granularity; finer than the plan, not established,
        # unless the workbook's labels form a series (between them they name two or more quarters or months: an
        # axis, a sheet per month, a range 'Jul 2024 - Jun 2025'), whose labels all move by the plan's step from
        # the latest period they name (under a year plan, by its years)
        subs = _subs(ci.value) if ci.kind == "s" else []
        exp = [roll(d) for d in dates] if moved else dates
        dated.update(zip(dates, exp))
        gdates = [d for *_s, d in _dates(got if isinstance(got, str) else "")]
        if None in exp:                  # a date neither a month's first nor last day under a quarter or month plan
            if got == ci.value:
                notes.append(f"{ref}: period label {ci.value!r} names a date that does not mark the start or end of a "
                             f"period: left for review")
            else:
                fail.append(f"{sheet}!{cell_name(fr, c)}: {got!r} where the date in the period label {ci.value!r} "
                            f"does not mark the start or end of a period: it may not be changed")
            continue
        if gdates != exp:
            fail.append(f"{sheet}!{cell_name(fr, c)}: {got!r} where the period label {ci.value!r} should name "
                        f"{', '.join(map(str, exp))} for period {tgt}")
            continue
        if axis and tp and tp[0] != "Y":
            shifted = _shift_subs(subs, step, tp[0])
            if shifted is None or Counter(was) - Counter(y for *_k, y in subs):    # a year outside its periods
                if got == ci.value:
                    notes.append(f"{ref}: period label {ci.value!r} is one of a series with no exact step to {tgt} "
                                 "(a year outside its quarters and months, or a reference period not told exactly at "
                                 "the plan's grain): left for review")
                else:
                    fail.append(f"{sheet}!{cell_name(fr, c)}: {got!r} where the series label {ci.value!r} has no "
                                f"exact step to {tgt}: it may not be relabelled")
            elif _subs(got if isinstance(got, str) else "") == shifted:
                rolled += [(sheet, r, c)] if (shifted, exp) != (subs, dates) else []
            else:
                fail.append(f"{sheet}!{cell_name(fr, c)}: {got!r} where the series label {ci.value!r} should name "
                            + ", ".join(f"{k}{v} {y}" for k, v, y in shifted) + f" for period {tgt}")
            continue
        subs = [(k, v) for k, v, _y in subs]
        finer = [] if axis else [k for k, _v in subs if k == "M" and tp[0] != "M" or k == "Q" and tp[0] == "Y"]
        if finer:
            what = {"Q": "quarter", "M": "month"}[finer[0]]
            if got == ci.value:
                notes.append(f"{ref}: period label {ci.value!r} names a {what}, finer than the plan's period {tgt}: "
                             "left for review")
            else:
                fail.append(f"{sheet}!{cell_name(fr, c)}: {got!r} where the period label {ci.value!r} names a {what} "
                            f"that the plan's period {tgt} does not")
            continue
        want_subs = subs if axis else [(k, tp[2] if k == tp[0] else (tp[2] - 1) // 3 + 1) for k, _v in subs]
        if have == want and [(k, v) for k, v, _y in _subs(got if isinstance(got, str) else "")] == want_subs:
            rolled += [(sheet, r, c)] if (want, want_subs, exp) != (was, subs, dates) else []
            continue
        if bp.period.confidence < 0.9 or ci.kind == "s" and below is not None and below.kind == "n" and \
                (sheet, r, c) not in may and got == ci.value:
            notes.append(f"{ref}: period label {ci.value!r} not rolled to {tgt} (the labels do not name one period "
                         "clearly, or it labels typed values that are neither rolled nor mapped): left for review")
            continue
        fail.append(f"{sheet}!{cell_name(fr, c)}: {got!r} where the period label {ci.value!r} should name "
                    f"{'/'.join(map(str, want))}" + "".join(f" {k}{v}" for k, v in want_subs) + f" for period {tgt}")
    # a typed date outside every region marking the period (a date a period label names; under a year plan the
    # reference year's first or last day) must hold the plan's period's: left as it was, last period's stands
    # a reference year's first or last day not approved either way may mark the period or not (a period end, a
    # loan's start): kept, it is left for review; it may not be changed (cell_parity: no data role)
    marks, ends = _period_marks(bp, ref_model), set()
    for (sheet, r, c), d in _loose_dates(bp, ref_model).items() if moved and rp else ():
        loc, fr = f"{sheet}!{cell_name(r, c)}", fmap(sheet, r)
        if (sheet, r, c) in marks or d not in (dt.date(rp[1], 1, 1), dt.date(rp[1], 12, 31)) or fr is None or \
                bp.rules.role_overrides.get(loc) == "assumption":
            continue
        got = _day(_value(out_model.get(sheet, fr, c)))
        (notes if got == d else fail).append(
            f"{sheet}!{cell_name(fr, c)}: {got} where {d}, the first or last day of {rp[1]}, may mark the period: "
            + ("left for review (approve it with role_overrides as 'period_date' to roll it, or 'assumption' to keep "
               "it)" if got == d else "changed without its role approved"))
        ends.add((sheet, r, c))
    for (sheet, r, c), d in marks.items():
        n, fr = n + 1, fmap(sheet, r)
        e = d if not moved else dated[d] if d in dated else roll(d)
        got = _day(_value(out_model.get(sheet, fr, c))) if fr else None
        if fr is None or e == got:
            continue
        if e is None:           # its label's date cannot be told for the plan's period
            (notes if got == d else fail).append(
                f"{sheet}!{cell_name(fr, c)}: period date {got} where {d} does not mark the start or end of a "
                "period: " + ("left for review" if got == d else "it may not be changed"))
        else:
            fail.append(f"{sheet}!{cell_name(fr, c)}: {got} where the period date {d} should read {e} for "
                        f"period {tgt}" + (" (last period's date kept)" if got == d else ""))
    notes += _kept_constants(bp, ref_model, out_model, fmap, sv, rolled, mapped, set(marks) | ends)
    return Check("historical_provenance", "Comparative columns hold data for the period they are labelled with",
                 "fail" if fail else ("warn" if notes else "pass"),
                 f"{n} comparative values checked against their labelled period" +
                 (f"; {len(fail)} problems" if fail else ""), (fail + notes)[:50])


_YEARS = re.compile(r"(?<!\d)((?:19|20)\d\d)(?!\d)(?:\s*[-/\u2013\u2014]\s*((?:19|20)?\d\d)(?![-/\u2013\u2014]?\d))?")
_SHORT = re.compile(r"(?<![a-z])(?:fy|cy|q[1-4][-']|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[-'])\s?'?(\d{2})"
                    r"(?!\s*[\d,/:])", re.I)


_NUMBERS = re.compile(r"^=?[\d\s.+\-*/^()%]+$")


def _kept_constants(bp, ref_model, out_model, fmap, sv, rolled, fed, marks=()) -> list[str]:
    """Typed numbers and dates outside every region row (or the inputs of a region no data feeds, directly or as
    the mirror of one), under a period label that now names the new period: kept as they were, last period's value
    stands for this one, which nothing establishes unless an approved rule says the cell is an assumption. A label
    heads its column (numbers below it), its row (numbers right of it), or, a title, its whole sheet. A formula of
    numbers alone (=12*6250) is a typed number too."""
    out, seen = [], set()

    def typed(ci):
        return ci.kind in ("n", "d") or ci.kind == "f" and bool(_NUMBERS.match(ci.formula or ""))

    def text(ci):
        return ci.formula if ci.kind == "f" else ci.value
    rows = {(_key(r.sheet), rr.row) for r in bp.regions for rr in r.rows}
    unfed = {(_key(r.sheet), rr.row, f.col) for r in bp.regions if r.id not in fed and r.source_region not in fed
             for rr in r.rows for f in r.fields if f.role == "input"}
    labels = set(bp.period.cells)
    for sheet, r, c in rolled:
        sd = ref_model.by_name.get(sheet)
        cells = [(rr, cc, ci) for (rr, cc), ci in sd.cells.items() if typed(ci)] if sd else []
        scope = [x for x in cells if x[1] == c and x[0] > r] or [x for x in cells if x[0] == r and x[1] > c] or cells
        for rr, cc, ci in scope:
            loc, fr = f"{sheet}!{cell_name(rr, cc)}", fmap(sheet, rr)
            oc = out_model.get(sheet, fr, cc) if fr else None
            if loc in seen or (sheet, rr, cc) in marks or (_key(sheet), rr) in rows and \
                    (_key(sheet), rr, cc) not in unfed or loc in labels or (sheet, fr, cc) in sv or oc is None or \
                    _numbering(sd, rr, cc) or \
                    oc.kind != ci.kind or text(oc) != text(ci) or bp.rules.role_overrides.get(loc) == "assumption":
                continue
            seen.add(loc)
            out.append(f"{sheet}!{cell_name(fr, cc)}: {text(ci)!r} kept from the reference under the period label "
                       f"{sheet}!{cell_name(r, c)}, now rolled; not established for the new period (approve it as an "
                       "assumption with role_overrides): left for review")
    return out


def _numbering(sd, r: int, c: int) -> bool:
    """A cell of a column numbered from 0 or 1 down consecutive rows (a schedule's year or month count, two or more
    long): it counts rows, it holds no period's value."""
    def num(row):
        ci = sd.cells.get((row, c))
        return ci.value if ci is not None and ci.kind == "n" else None
    v = num(r)
    if not isinstance(v, (int, float)) or v != int(v) or v < 0:
        return False
    for start in (0, 1):
        top = r - (int(v) - start)
        if top >= 1 and all(num(top + i) == start + i for i in range(int(v) - start + 1)) and \
                num(top - 1) != start - 1 and (top < r or num(r + 1) == v + 1):
            return True
    return False


def _unyear(text) -> str:
    """A label with its periods masked (the digits of its years and quarters, its month names): two labels alike but
    for their periods read the same."""
    chars = list(text)
    for rx in (_YEARS, _SHORT, _SUBS):
        for m in rx.finditer(text):
            chars[m.start():m.end()] = ["#" if x.isdigit() else x for x in chars[m.start():m.end()]]
            if rx is _SUBS and m.group(2):
                chars[m.start(2):m.end(2)] = ["@"] + [""] * (m.end(2) - m.start(2) - 1)
    for a, _b, _d in _dates(text):      # a date's day and year; its month, named in full or short as it was
        for p in re.finditer(r"\d+(?:st|nd|rd|th)?|[a-z]+", text[a:_b], re.I):
            w = p.group(0)
            if w[0].isdigit() or re.fullmatch(_MONTH, w, re.I):
                chars[a + p.start():a + p.end()] = ["#" if w[0].isdigit() else "@@" if w.lower() in (
                    m.lower() for m in calendar.month_name) else "@"] + [""] * (p.end() - p.start() - 1)
    return "".join(chars)


_MONTHS = ("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec")
_MONTH = r"jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|" \
         r"oct(?:ober)?|nov(?:ember)?|dec(?:ember)?"
# a quarter (Q1 2026, 2026-Q1, 2026Q1, Q1-26) or a month with its year (Dec 2026, Dec2026, Dec-26, 2026-12, 12/2026)
_SUBS = re.compile(rf"(?<![a-z])q([1-4])(?!\d)|(?<![a-z])({_MONTH})\.?(?=\s*[-/]?\s*(?:19|20)\d\d(?!\d)|[-']\d\d(?![\d/,:]))"
                   r"|(?<!\d)((?:19|20)\d\d)-(0[1-9]|1[0-2])(?![\d/-])|(?<![\d/])(0?[1-9]|1[0-2])/(?:19|20)\d\d(?!\d)", re.I)


def _subs(text) -> list[tuple[str, int, int | None]]:
    """The quarters ('Q', 1-4, year) and months ('M', 1-12, year) a label names, in order, each with the year next to
    it (None if none is). A month of a full date ('31 December 2025') is the date's, not a period; '2011-12' is a
    split year."""
    out, t = [], str(text or "")

    def year(after, before=""):
        m = re.match(r"\.?\s*[-/']?\s*((?:19|20)\d\d)(?!\d)|\.?[-'](\d\d)(?!\d)", after) or \
            re.search(r"((?:19|20)\d\d)\s*-?\s*$", before)
        return (int(m.group(1)) if m.group(1) else 2000 + int(m.group(2))) if m else None
    for m in _SUBS.finditer(t):
        if m.group(1):
            out.append(("Q", int(m.group(1)), year(t[m.end():], t[:m.start()])))
        elif m.group(2) and not re.search(r"(?<!\d)\d{1,2}(?:st|nd|rd|th)?[\s./-]*$", t[:m.start()], re.I):
            out.append(("M", _MONTHS.index(m.group(2)[:3].lower()) + 1, year(t[m.end():])))
        elif m.group(4) and int(m.group(4)) != (int(m.group(3)) + 1) % 100:
            out.append(("M", int(m.group(4)), int(m.group(3))))
        elif m.group(5):
            out.append(("M", int(m.group(5)), int(m.group(0).split("/")[1])))
    return out


_DATES = re.compile(
    rf"(?<![\d/.-])(\d{{1,2}})(?:st|nd|rd|th)?[\s./-]*({_MONTH})\.?[\s./,-]*((?:19|20)\d\d)(?!\d)"
    rf"|(?<![a-z])({_MONTH})\.?\s+(\d{{1,2}})(?:st|nd|rd|th)?,?\s+((?:19|20)\d\d)(?!\d)"
    r"|(?<!\d)((?:19|20)\d\d)-(\d{1,2})-(\d{1,2})(?!\d)"
    r"|(?<![\d/.])(\d{1,2})[/.](\d{1,2})[/.]((?:19|20)\d\d)(?!\d)", re.I)


def _loose_dates(bp, ref_model) -> dict[tuple, dt.date]:
    """The typed dates outside every region's rows and every period label: (sheet, row, col) -> the date."""
    in_rows = {(_key(rg.sheet), rr.row) for rg in bp.regions for rr in rg.rows}
    return {(sd.name, r, c): d for sd in ref_model.sheets for (r, c), ci in sd.cells.items()
            if ci.kind == "d" and (d := _day(ci.value)) and (_key(sd.name), r) not in in_rows
            and f"{sd.name}!{cell_name(r, c)}" not in bp.period.cells}


def _period_marks(bp, ref_model) -> dict[tuple, dt.date]:
    """Rule E3: the typed dates outside every region that mark the period: a date a period label names, or one
    approved as a period date (role_overrides 'period_date'). (sheet, row, col) -> the date."""
    named = set()
    for ref in bp.period.cells:
        sheet, a1 = ref.rsplit("!", 1)
        ci = ref_model.get(sheet, *split_cell(a1))
        named |= {d for *_s, d in _dates(ci.value)} if ci is not None and ci.kind == "s" else set()
    return {k: d for k, d in _loose_dates(bp, ref_model).items() if d in named or
            bp.rules.role_overrides.get(f"{k[0]}!{cell_name(k[1], k[2])}") == "period_date"}


def _dates(text) -> list[tuple[int, int, dt.date]]:
    """The full dates a label names, in order, with their spans: '30 November 2025', '30th Nov 2025', 'November 30,
    2025', '2025-11-30', '30/11/2025' (day first unless the numbers say otherwise)."""
    out = []
    for m in _DATES.finditer(str(text or "")):
        g = m.groups()
        try:
            if g[0]:
                d = dt.date(int(g[2]), _MONTHS.index(g[1][:3].lower()) + 1, int(g[0]))
            elif g[3]:
                d = dt.date(int(g[5]), _MONTHS.index(g[3][:3].lower()) + 1, int(g[4]))
            elif g[6]:
                d = dt.date(int(g[6]), int(g[7]), int(g[8]))
            else:
                a, b = int(g[9]), int(g[10])
                d = dt.date(int(g[11]), a, b) if b > 12 else dt.date(int(g[11]), b, a)
        except ValueError:
            continue
        out.append((m.start(), m.end(), d))
    return out


def _undate(text) -> str:
    """``text`` without the full dates it names."""
    text = str(text or "")
    for a, b, _d in reversed(_dates(text)):
        text = text[:a] + " " + text[b:]
    return text


def _day(v) -> dt.date | None:
    return v.date() if isinstance(v, dt.datetime) else v if isinstance(v, dt.date) else None


def _roll_date(d: dt.date, months: int) -> dt.date | None:
    """``d`` moved ``months`` months; a month's last day stays its month's last (28 Feb 2027 -> 29 Feb 2028)."""
    y, m = divmod(d.year * 12 + d.month - 1 + months, 12)
    last = calendar.monthrange(y, m + 1)[1]
    if d.day == calendar.monthrange(d.year, d.month)[1]:
        return dt.date(y, m + 1, last)
    return dt.date(y, m + 1, d.day) if d.day <= last else None


def _period_date(d: dt.date, tp, delta: int, step, series: bool) -> dt.date | None:
    """A date marking the period, for the plan's period ``tp``. A year plan moves it by the years (rule E1); under a
    quarter or month plan a month's last day becomes the period's last day and a first day its first day, or, in a
    series, both move by the plan's step (E2). Any other date cannot be told: None."""
    if not tp or tp[0] == "Y":
        return _roll_date(d, 12 * delta)
    end, first = d.day == calendar.monthrange(d.year, d.month)[1], d.day == 1
    if not (end or first):
        return None
    if series:
        return _roll_date(d, step * (3 if tp[0] == "Q" else 1)) if step is not None else None
    m1, m2 = ((tp[2] - 1) * 3 + 1, tp[2] * 3) if tp[0] == "Q" else (tp[2], tp[2])
    return dt.date(tp[1], m2, calendar.monthrange(tp[1], m2)[1]) if end else dt.date(tp[1], m1, 1)


def _shift_subs(subs, step, grain):
    """A series label's quarters and months moved ``step`` periods of ``grain`` ('Q' or 'M'), years rolling over;
    None when that cannot be told (a period without its year, or a quarter moved by months not a whole quarter)."""
    if step is None:
        return None
    out = []
    for k, v, y in subs:
        by = step if k == grain else step * 3 if k == "M" else step / 3
        if y is None or by != int(by):
            return None
        n = 4 if k == "Q" else 12
        o = y * n + v - 1 + int(by)
        out.append((k, o % n + 1, o // n))
    return out


def _period(text) -> tuple | None:
    """A plan's or reference's period: ('Y', year), ('Q', year, quarter) or ('M', year, month)."""
    t = str(text or "").strip().casefold()

    def yr(y):
        return int(y) if len(y) == 4 else 2000 + int(y)
    if m := re.fullmatch(r"(?:fy\s?)?((?:19|20)\d\d)|fy\s?(\d\d)", t):
        return "Y", yr(m.group(1) or m.group(2))
    if m := re.fullmatch(r"q([1-4])\s*[-']?\s*((?:19|20)\d\d|\d\d)", t):
        return "Q", yr(m.group(2)), int(m.group(1))
    if m := re.fullmatch(r"((?:19|20)\d\d)\s*-?\s*q([1-4])", t):
        return "Q", int(m.group(1)), int(m.group(2))
    if m := re.fullmatch(rf"({_MONTH})\.?\s*[-']?\s*((?:19|20)\d\d|\d\d)", t):
        return "M", yr(m.group(2)), _MONTHS.index(m.group(1)[:3]) + 1
    if m := re.fullmatch(r"((?:19|20)\d\d)-(0?[1-9]|1[0-2])|(0?[1-9]|1[0-2])/((?:19|20)\d\d)", t):
        return "M", int(m.group(1) or m.group(4)), int(m.group(2) or m.group(3))
    return None


def _periods(text) -> list[int]:
    """The periods a label names, in order: '2025', 'FY25', 'Jan-25', and a split year by its end ('2025/26': 2026)."""
    t, out = str(text or ""), []
    for m in _YEARS.finditer(t):
        y = int(m.group(1))
        out.append(y + 1 if m.group(2) and int(m.group(2)) % 100 == (y + 1) % 100 else y)
    return out + [2000 + int(m.group(1)) for m in _SHORT.finditer(t)]


def _relink(formula: str, target_row: int) -> str:
    """Exemplar link formula with its single reference re-pointed at ``target_row`` (spelling preserved)."""
    spans = _operand_spans(formula)
    if len(spans) != 1:
        raise ShadowUnsupported("exemplar is not a single-reference link")
    a, b, val = spans[0]
    sheet, body, _ext = split_sheet(val)
    m = re.match(r"^(\$?[A-Za-z]{1,3}\$?)(\d+)$", body)
    if not m:
        raise ShadowUnsupported(f"link operand {val!r}")
    return formula[:a] + val[: len(val) - len(body)] + m.group(1) + str(target_row) + formula[b:]


def _is_table(model, name: str) -> bool:
    return any(t["name"].lower() == name.lower() for sd in model.sheets for t in sd.tables)


def _incomplete(graph: DependencyGraph, plan: Plan) -> list[str]:
    seeds = set()
    for ref in plan.expected.get("missing_cells", []):
        sheet, a1 = ref.rsplit("!", 1)
        r, c = split_cell(a1)
        seeds.add((sheet, r, c))
    return sorted(f"{s}!{cell_name(r, c)}" for (s, r, c) in graph.downstream(seeds))
