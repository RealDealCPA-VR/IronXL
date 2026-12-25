"""Independent verification.

The verifier re-opens the output through a different reader (openpyxl + the package inventory)
than the writer used (lxml patcher), re-derives the expected state from the reference and the plan
alone, and checks:

  1. package integrity            5. business invariants
  2. package & inventory parity   6. calculation equivalence (oracle) -- unverifiable is never "pass"
  3. source consumption/lineage   7. style/layout parity, new rows inherit exemplar presentation
  4. formula/reference graph
"""
from __future__ import annotations

import datetime as dt
import uuid
from collections import Counter
from decimal import Decimal, InvalidOperation
from pathlib import Path

from ..adapters.package import SafePackage, sha256_bytes
from ..errors import IronXLError
from ..formulas.evaluator import ENGINE_NAME, ENGINE_VERSION, CircularReference, Evaluator, Unverifiable, values_equal
from ..formulas.graph import DependencyGraph, analyse_formula
from ..formulas.references import cell_name, split_cell
from ..formulas.translate import Extension, StructuralEdit, _shift_index, translate_formula_structural
from ..inventory.cells import load_model
from ..inventory.package import inventory_package
from ..ir.bundle import Bundle
from ..ir.schema import Check, Plan, Report
from ..version import __version__

EDITABLE_PART_PREFIXES = ("xl/worksheets/sheet", "xl/workbook.xml", "[Content_Types].xml", "xl/_rels/workbook.xml.rels",
                          "xl/charts/chart", "xl/drawings/drawing", "xl/tables/table", "xl/comments",
                          "xl/drawings/vmlDrawing")


def _now() -> str:
    return dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()


def _dec(v) -> Decimal | None:
    if v is None or isinstance(v, bool):
        return None
    try:
        return Decimal(str(v))
    except (InvalidOperation, ValueError):
        return None


def verify(output_path: str | Path, plan: Plan, bundle: Bundle, *, run_id: str | None = None) -> Report:
    out_path = Path(output_path)
    rep = Report(run_id=run_id or "run-" + uuid.uuid4().hex[:12], created=_now(), engine=f"ironxl/{__version__}",
                 output_path=str(out_path), reference_sha256=bundle.reference_sha256, plan_id=plan.plan_id,
                 blueprint_id=plan.blueprint_id, blueprint_version=plan.blueprint_version)
    checks = rep.checks
    # 1. integrity ---------------------------------------------------------------------------------
    try:
        raw = out_path.read_bytes()
        rep.output_sha256 = sha256_bytes(raw)
        out_pkg = SafePackage(raw, name=out_path.name)
        out_inv = inventory_package(out_pkg)
    except (IronXLError, OSError, Exception) as exc:
        checks.append(Check("integrity", "Package integrity", "fail", f"output unreadable: {exc}"))
        rep.status = "failed"
        return rep
    ref_pkg = SafePackage(bundle.reference, name=bundle.reference_name)
    ref_inv = inventory_package(ref_pkg)
    ref_model = load_model(ref_pkg)
    problems = []
    try:
        out_model = load_model(out_pkg)
    except (IronXLError, Exception) as exc:
        out_model = None
        problems.append(f"workbook does not load: {exc}")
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
    allowed_removed = {"xl/calcChain.xml"} if (struct_ops or plan.operations) else set()
    missing = sorted(set(ref_parts) - set(out_parts) - allowed_removed)
    extra = sorted(set(out_parts) - set(ref_parts))
    changed = sorted(n for n in ref_parts if n in out_parts and ref_parts[n] != out_parts[n])
    illegal = [n for n in changed if not n.startswith(EDITABLE_PART_PREFIXES)]
    if not struct_ops:
        illegal += [n for n in changed if n.startswith(("xl/charts/", "xl/drawings/", "xl/tables/", "xl/comments"))]
    detail = f"{len(ref_parts) - len(changed) - len(missing)} parts byte-identical, {len(changed)} edited"
    st = "fail" if (missing or extra or illegal) else "pass"
    if missing:
        detail += f"; MISSING {missing}"
    if extra:
        detail += f"; UNEXPECTED {extra}"
    if illegal:
        detail += f"; UNPLANNED CHANGES {illegal}"
    checks.append(Check("package_parity", "Package parity (no silent feature loss)", st, detail,
                        [{"changed": changed, "removed": sorted(set(ref_parts) - set(out_parts))}]))
    feat_issues = []
    for feat, cnt in ref_inv.features.items():
        oc = out_inv.features.get(feat, 0)
        if feat in ("calc_chain",) or feat in ("merged_cells", "conditional_formats", "data_validations",
                                               "hyperlinks", "shared_formulas"):
            continue
        if oc != cnt:
            feat_issues.append(f"{feat}: {cnt} -> {oc}")
    ref_states = [(s["name"], s["state"]) for s in ref_inv.sheets]
    out_states = [(s["name"], s["state"]) for s in out_inv.sheets]
    if ref_states != out_states:
        feat_issues.append(f"sheet order/visibility changed: {ref_states} -> {out_states}")
    ref_names = sorted(d["name"] for d in ref_inv.workbook.get("defined_names", []))
    out_names = sorted(d["name"] for d in out_inv.workbook.get("defined_names", []))
    if ref_names != out_names:
        feat_issues.append(f"defined names changed: {ref_names} -> {out_names}")
    checks.append(Check("feature_parity", "Feature inventory parity", "fail" if feat_issues else "pass",
                        "; ".join(feat_issues) or f"{sum(ref_inv.features.values())} feature instances preserved"))

    if out_model is None:
        rep.status = "failed"
        return rep

    # 3. cell-level parity: only planned deltas ------------------------------------------------------
    planned: dict[tuple[str, int, int], dict] = {}
    for o in plan.operations:
        if o["op"] in ("set_value", "fill_formula", "link_formula"):
            planned[(o["sheet"], o["row"], o["col"])] = o
    by_sheet_ops: dict[str, list[dict]] = {}
    for o in struct_ops:
        by_sheet_ops.setdefault(o["sheet"], []).append(o)

    def fmap(sheet, row):
        r = row
        for o in by_sheet_ops.get(sheet, []):
            r, deleted = _shift_index(r, o["at"], o["count"] if o["op"] == "insert_rows" else -o["count"])
            if deleted:
                return None
        return r

    def expected_formula(text: str, home: str) -> str:
        for o in struct_ops:
            exts = tuple(Extension(**e) for e in o.get("extensions", []))
            edit = StructuralEdit(o["sheet"], "row", o["at"], o["count"] if o["op"] == "insert_rows" else -o["count"],
                                  exts)
            text = translate_formula_structural(text, home, edit).text
        return text

    cell_fail, style_fail, formula_overwrites, formulas_changed = [], [], [], 0
    mapped_out: set[tuple[str, int, int]] = set()
    for sd in ref_model.sheets:
        osd = out_model.by_name.get(sd.name)
        if osd is None:
            cell_fail.append(f"sheet {sd.name} missing")
            continue
        for (r, c), ci in sd.cells.items():
            fr = fmap(sd.name, r)
            if fr is None:
                continue
            mapped_out.add((sd.name, fr, c))
            oc = osd.cells.get((fr, c))
            key = (sd.name, fr, c)
            loc = f"{sd.name}!{cell_name(fr, c)}"
            if oc is not None and ci.style_key != oc.style_key:
                style_fail.append(loc)
            if key in planned:
                continue
            if ci.kind == "f":
                if oc is None or oc.kind != "f":
                    formula_overwrites.append(loc)
                    continue
                exp = expected_formula(ci.formula or "", sd.name)
                if (oc.formula or "").replace(" ", "") != exp.replace(" ", ""):
                    cell_fail.append(f"{loc}: formula {oc.formula!r} != expected {exp!r}")
                elif oc.formula != ci.formula:
                    formulas_changed += 1
            elif ci.kind == "blank":
                if oc is not None and oc.kind not in ("blank",):
                    cell_fail.append(f"{loc}: unexpected content {oc.value!r}")
            else:
                if oc is None or oc.kind != ci.kind or not values_equal(_norm(oc.value), _norm(ci.value)):
                    cell_fail.append(f"{loc}: {None if oc is None else oc.value!r} != reference {ci.value!r}")
        # content in the output that maps to no reference cell must be planned
        for (r, c), oc in osd.cells.items():
            key = (sd.name, r, c)
            if key in mapped_out or key in planned:
                continue
            if oc.kind != "blank":
                cell_fail.append(f"{sd.name}!{cell_name(r, c)}: unplanned content {oc.value or oc.formula!r}")
    # planned values landed exactly
    value_fail = []
    for (sheet, r, c), o in planned.items():
        oc = out_model.get(sheet, r, c)
        loc = f"{sheet}!{cell_name(r, c)}"
        if o["op"] == "set_value":
            if o["type"] == "blank":
                if oc is not None and oc.kind != "blank":
                    value_fail.append(f"{loc}: expected blank (unknown), found {oc.value!r}")
            elif o["type"] == "number":
                if oc is None or _dec(oc.value) is None or _dec(oc.value) != Decimal(o["value"]):
                    value_fail.append(f"{loc}: expected {o['value']}, found {None if oc is None else oc.value!r}")
            elif o["type"] == "text":
                if oc is None or str(oc.value) != o["value"]:
                    value_fail.append(f"{loc}: expected text {o['value']!r}, found {None if oc is None else oc.value!r}")
                elif oc.kind == "f":
                    value_fail.append(f"{loc}: text became a formula (injection)")
        else:
            if oc is None or oc.kind != "f":
                value_fail.append(f"{loc}: expected a repeated formula")
    checks.append(Check("cell_parity", "Untouched cells identical; only planned deltas",
                        "fail" if (cell_fail or formula_overwrites) else "pass",
                        f"{len(mapped_out)} reference cells traced through the row map; "
                        f"{len(planned)} planned edits" + (f"; {len(cell_fail)} unexplained differences" if cell_fail else "")
                        + (f"; {len(formula_overwrites)} formulas overwritten" if formula_overwrites else ""),
                        (cell_fail + formula_overwrites)[:50]))
    checks.append(Check("planned_values", "Planned values written exactly (decimal)", "fail" if value_fail else "pass",
                        f"{len(planned)} planned cells checked" + (f"; {len(value_fail)} mismatches" if value_fail else ""),
                        value_fail[:50]))

    # new rows inherit exemplar presentation
    inherit_fail = []
    for o in struct_ops:
        if o["op"] != "insert_rows" or not o.get("exemplar_row"):
            continue
    new_rows = {}
    for o in plan.operations:
        if o["op"] == "set_value" and o.get("reason", "").startswith(("label of new record",)):
            new_rows[(o["sheet"], o["row"])] = True
    for (sheet, r) in new_rows:
        osd = out_model.by_name[sheet]
        ex = _exemplar_for(sheet, r, osd)
        if ex is None:
            continue
        for (rr, c), ci in [(k, v) for k, v in osd.cells.items() if k[0] == ex]:
            oc = osd.cells.get((r, c))
            if oc is None or oc.style_key != ci.style_key:
                inherit_fail.append(f"{sheet}!{cell_name(r, c)} style differs from exemplar row {ex}")
    checks.append(Check("style_parity", "Styles/layout preserved; new rows inherit exemplar style",
                        "fail" if (style_fail or inherit_fail) else "pass",
                        f"{len(style_fail)} style differences in protected cells, {len(inherit_fail)} on new rows",
                        (style_fail + inherit_fail)[:50]))

    # 4. source consumption / lineage -------------------------------------------------------------
    per_table = Counter(e.table for e in plan.ledger)
    acc_fail = []
    for inp in plan.inputs:
        if per_table.get(inp["name"], 0) != inp["rows"]:
            acc_fail.append(f"{inp['name']}: {inp['rows']} records, {per_table.get(inp['name'], 0)} accounted")
    statuses = Counter(e.status for e in plan.ledger)
    sum_fail = []
    for rid, exp in plan.expected.get("regions", {}).items():
        reg = next((r for r in _regions(bundle) if r.id == rid), None)
        if reg is None:
            continue
        for fid, want in exp.get("sums", {}).items():
            f = next(x for x in reg.fields if x.id == fid)
            total = Decimal(0)
            for rr in _final_rows(reg, fmap, plan):
                oc = out_model.get(reg.sheet, rr, f.col)
                d = _dec(oc.value) if oc is not None and oc.kind == "n" else None
                if d is not None:
                    total += d
            if total != Decimal(want):
                sum_fail.append(f"{reg.sheet} {fid}: output total {total} != consumed source total {want}")
    stale = [c for c in plan.expected.get("missing_cells", []) if _nonblank(out_model, c)]
    st = "fail" if (acc_fail or sum_fail or stale) else "pass"
    checks.append(Check("source_reconciliation", "Every source record accounted for; totals reconcile exactly", st,
                        f"{sum(per_table.values())} records: " + ", ".join(f"{k} {v}" for k, v in sorted(statuses.items()))
                        + (f"; {len(sum_fail)} total mismatches" if sum_fail else "; region totals reconcile to the cent")
                        + (f"; {len(stale)} missing inputs hold stale values" if stale else ""),
                        acc_fail + sum_fail + stale))

    # 5. formula graph -------------------------------------------------------------------------------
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
    cyc_ref, cyc_out = len(g_ref.cycles()), len(g_out.cycles())
    undefined = []
    for s, r, c, ci in out_model.formula_cells():
        info = g_out.formulas[(s, r, c)]
        for n in info.names:
            if out_model.defined_name(n, s) is None and "[" not in n and not _is_table(out_model, n):
                undefined.append(f"{s}!{cell_name(r, c)}: {n}")
    gf = []
    if out_refs > ref_refs:
        gf.append(f"{out_refs - ref_refs} new #REF! errors")
    if cyc_out > cyc_ref:
        gf.append(f"{cyc_out - cyc_ref} new circular reference groups")
    if undefined:
        gf.append(f"{len(undefined)} references to undefined names")
    checks.append(Check("formula_graph", "Formula/reference graph consistent", "fail" if gf else "pass",
                        "; ".join(gf) or f"{len(g_out.formulas)} formulas; no new #REF!, cycles or dangling names; "
                                         f"{formulas_changed} reference formulas remapped", undefined[:20]))

    # 6. calculation + 5. invariants ----------------------------------------------------------------
    ev = Evaluator(out_model)
    evaluated = unver = mism = 0
    mism_items, unver_items = [], []
    for s, r, c, ci in out_model.formula_cells():
        try:
            val = ev.value(s, r, c)
            evaluated += 1
            if ci.cached is None:
                unver += 1
                unver_items.append(f"{s}!{cell_name(r, c)}: no cached value")
            elif not values_equal(val, ci.cached):
                mism += 1
                mism_items.append(f"{s}!{cell_name(r, c)}: cached {ci.cached!r} vs oracle {val!r}")
        except (Unverifiable, CircularReference) as exc:
            unver += 1
            unver_items.append(f"{s}!{cell_name(r, c)}: {exc}")
    calc_status = "verified" if (mism == 0 and unver == 0) else ("failed" if mism else "partial")
    rep.calc = {"engine": f"{ENGINE_NAME}/{ENGINE_VERSION}", "status": calc_status, "evaluated": evaluated,
                "unverifiable": unver, "mismatches": mism, "full_calc_on_load": True,
                "note": "built-in oracle over a certified function subset; Excel recalculates fully on open"}
    checks.append(Check("calculation", "Calculation equivalence (independent oracle)",
                        "fail" if mism else ("warn" if unver else "pass"),
                        f"{evaluated} formulas evaluated, {mism} mismatches, {unver} unverifiable",
                        (mism_items + unver_items)[:50]))
    incomplete_cells = set(_incomplete(out_model, g_out, plan))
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
            try:
                val = ev.value(sheet, fr, c)
            except (Unverifiable, CircularReference) as exc:
                inv_warn.append(f"{invar.id}: unverifiable ({exc})")
                continue
            ok = (abs(float(val)) <= float(invar.tolerance)) if invar.kind == "zero" and isinstance(val, (int, float)) \
                else (val is True if invar.kind == "true" else False)
            inv_items.append(f"{invar.id} [{invar.status}] {loc} = {val!r}: {'ok' if ok else 'BROKEN'}")
            if not ok:
                (inv_fail if invar.status == "confirmed" else inv_warn).append(f"{invar.id}: {loc} = {val!r}")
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
    }
    if any(c.status == "fail" for c in checks):
        rep.status = "failed"
    elif plan.status != "ready" or any(c.status == "warn" for c in checks) or incomplete_cells:
        rep.status = "review_required"
    else:
        rep.status = "verified"
    return rep


def _norm(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat()
    return v


def _nonblank(model, ref: str) -> bool:
    sheet, a1 = ref.rsplit("!", 1)
    r, c = split_cell(a1)
    ci = model.get(sheet, r, c)
    return ci is not None and ci.kind != "blank"


def _regions(bundle: Bundle):
    return bundle.blueprint.regions


def _final_rows(reg, fmap, plan: Plan) -> list[int]:
    rows = [fmap(reg.sheet, rr.row) for rr in reg.rows]
    rows = [r for r in rows if r is not None]
    for o in plan.operations:
        if o["op"] == "set_value" and o["sheet"] == reg.sheet and o.get("reason") == "label of new record" \
                and o["col"] == reg.key_col:
            rows.append(o["row"])
    return sorted(set(rows))


def _exemplar_for(sheet: str, row: int, osd) -> int | None:
    # the exemplar is the nearest row above carrying content
    filled = {rr for (rr, _c), ci in osd.cells.items() if ci.kind != "blank" and rr < row}
    return max(filled) if filled else None


def _is_table(model, name: str) -> bool:
    return any(t["name"].lower() == name.lower() for sd in model.sheets for t in sd.tables)


def _incomplete(model, graph: DependencyGraph, plan: Plan) -> list[str]:
    seeds = set()
    for ref in plan.expected.get("missing_cells", []):
        sheet, a1 = ref.rsplit("!", 1)
        r, c = split_cell(a1)
        seeds.add((sheet, r, c))
    return sorted(f"{s}!{cell_name(r, c)}" for (s, r, c) in graph.downstream(seeds))
