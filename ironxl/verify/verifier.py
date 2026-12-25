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
numerical    cached results recomputed by an independent engine (``formulas`` package and/or LibreOffice);
             new Excel errors; the built-in oracle is reported only as a self-consistency check.

A run is ``verified`` only if all three are verified. Anything not independently established is
``review_required``; anything contradicted is ``failed``.
"""
from __future__ import annotations

import datetime as dt
import math
import re
import uuid
from collections import Counter
from decimal import Decimal, InvalidOperation
from pathlib import Path

from ..adapters.package import SafePackage, sha256_bytes
from ..errors import IronXLError
from ..formulas.evaluator import ENGINE_NAME, ENGINE_VERSION, CircularReference, Evaluator, Unverifiable
from ..formulas.graph import UNREPEATABLE_FUNCS, DependencyGraph, analyse_formula
from ..formulas.references import cell_name, split_cell
from ..inventory.cells import load_model
from ..inventory.package import inventory_package
from ..ir.bundle import Bundle
from ..ir.plan_integrity import PlanIntegrityError, check_seal
from ..ir.schema import Check, Plan, Report
from ..version import __version__
from . import backends as B
from . import objects as O
from .reconcile import load_inputs, reconcile
from .shadow import Edit, ShadowUnsupported, _operand_spans, _shift, single_link, split_sheet, translate_copy, \
    translate_structural
from .sources import key_text, to_decimal

EDITABLE_PART_PREFIXES = ("xl/worksheets/sheet", "xl/workbook.xml", "[Content_Types].xml", "xl/_rels/workbook.xml.rels",
                          "xl/charts/chart", "xl/drawings/drawing", "xl/tables/table", "xl/comments",
                          "xl/drawings/vmlDrawing")
STRUCTURAL = ("plan_integrity", "integrity", "package_parity", "feature_parity", "deletions", "cell_parity",
              "objects", "style_parity", "formula_graph")
SEMANTIC = ("planned_values", "generated_formulas", "link_semantics", "source_reconciliation",
            "historical_provenance", "invariants")
NUMERICAL = ("calculation", "calc_selfcheck", "new_errors")
_VIS = re.compile(r"\b(?:_xlfn\.)?(SUBTOTAL|AGGREGATE)\s*\(", re.I)


def _now() -> str:
    return dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()


def _dec(v) -> Decimal | None:
    if v is None or isinstance(v, bool):
        return None
    try:
        return Decimal(repr(v)) if isinstance(v, float) else Decimal(str(v))
    except (InvalidOperation, ValueError):
        return None


def _same(a, b) -> bool:
    """Independent value equality (numbers to 1e-9 relative / 1e-9 absolute, text exact, errors by code)."""
    if isinstance(a, dt.datetime) or isinstance(b, dt.datetime):
        return a == b
    na = isinstance(a, (int, float)) and not isinstance(a, bool)
    nb = isinstance(b, (int, float)) and not isinstance(b, bool)
    if na and nb:
        return math.isclose(float(a), float(b), rel_tol=1e-9, abs_tol=1e-9)
    if a in (None, "") and b in (None, ""):
        return True
    ea, eb = B.is_error(str(a)) if a is not None else False, B.is_error(str(b)) if b is not None else False
    if ea or eb:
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
    checks.append(Check("plan_integrity", "Plan sealed and bound to this blueprint", "fail" if pi else "pass",
                        "; ".join(pi) or f"seal {plan.content_sha256[:16]} verified"))

    # 1. integrity ---------------------------------------------------------------------------------
    try:
        raw = out_path.read_bytes()
        rep.output_sha256 = sha256_bytes(raw)
        out_pkg = SafePackage(raw, name=out_path.name)
        out_inv = inventory_package(out_pkg)
    except (IronXLError, OSError, Exception) as exc:
        checks.append(Check("integrity", "Package integrity", "fail", f"output unreadable: {exc}"))
        return _finish(rep, plan, set())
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
    allowed_removed = {"xl/calcChain.xml"} if plan.operations else set()
    missing = sorted(set(ref_parts) - set(out_parts) - allowed_removed)
    extra = sorted(set(out_parts) - set(ref_parts))
    changed = sorted(n for n in ref_parts if n in out_parts and ref_parts[n] != out_parts[n])
    illegal = [n for n in changed if not n.startswith(EDITABLE_PART_PREFIXES)]
    if not struct_ops:
        illegal += [n for n in changed if n.startswith(("xl/charts/", "xl/drawings/", "xl/tables/", "xl/comments"))]
    detail = f"{len(ref_parts) - len(changed) - len(missing)} parts byte-identical, {len(changed)} edited"
    if missing:
        detail += f"; MISSING {missing}"
    if extra:
        detail += f"; UNEXPECTED {extra}"
    if illegal:
        detail += f"; UNPLANNED CHANGES {illegal}"
    checks.append(Check("package_parity", "Package parity (no silent feature loss)",
                        "fail" if (missing or extra or illegal) else "pass", detail,
                        [{"changed": changed, "removed": sorted(set(ref_parts) - set(out_parts))}]))
    feat_issues = []
    for feat, cnt in ref_inv.features.items():
        if feat in ("calc_chain", "merged_cells", "conditional_formats", "data_validations", "hyperlinks",
                    "shared_formulas", "comments"):
            continue            # these are compared object-by-object below
        oc = out_inv.features.get(feat, 0)
        if oc != cnt:
            feat_issues.append(f"{feat}: {cnt} -> {oc}")
    ref_states = [(s["name"], s["state"]) for s in ref_inv.sheets]
    out_states = [(s["name"], s["state"]) for s in out_inv.sheets]
    if ref_states != out_states:
        feat_issues.append(f"sheet order/visibility changed: {ref_states} -> {out_states}")
    checks.append(Check("feature_parity", "Feature inventory parity", "fail" if feat_issues else "pass",
                        "; ".join(feat_issues) or f"{sum(ref_inv.features.values())} feature instances preserved"))
    if out_model is None:
        return _finish(rep, plan, set())

    # row map: replayed independently from the plan's structural operations ---------------------------
    edits = [Edit(o["sheet"], o["at"], o["count"] if o["op"] == "insert_rows" else -o["count"],
                  tuple(o.get("extensions", []) or ())) for o in struct_ops]

    def fmap(sheet, row, start=0):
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
    tables, _tp, _tu = load_inputs(plan, in_memory)
    del_fail = []
    authorised = {}
    for o in struct_ops:
        if o["op"] != "delete_rows":
            continue
        for c in o.get("authorized_cells", []):
            authorised[c["cell"]] = (c, o)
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
        for r in range(o["at"], o["at"] + o["count"]):
            if r not in rows_in_region:
                del_fail.append(f"{o['sheet']} row {r} deleted but is not a row of region {reg.id}")
        if owner is not None and reg.kind == "records":
            b = next((x for x in plan.bindings if x.region_id == owner.id and x.table in tables), None)
            if b is not None:
                present = {key_text(rec.get(b.key_column)) for _l, rec in tables[b.table]}
                aliases = {key_text(k): key_text(v) for sc in ("*", owner.id)
                           for k, v in bundle.blueprint.rules.aliases.get(sc, {}).items()}
                present |= {aliases[p] for p in present if p in aliases}
                for rr in reg.rows:
                    if o["at"] <= rr.row < o["at"] + o["count"] and key_text(rr.key) in present:
                        del_fail.append(f"{reg.sheet} row {rr.row} ('{rr.key}') deleted although the source still "
                                        "contains that record")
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
            if oc is not None and ci.style_key != oc.style_key:
                style_fail.append(f"{loc}: style changed")
            if key in planned:
                continue
            if ci.kind == "f":
                if oc is None or oc.kind != "f":
                    cell_fail.append(f"{loc}: formula {ci.formula!r} overwritten by {None if oc is None else oc.value!r}")
                    continue
                try:
                    exp = translate_structural("=" + (ci.formula or ""), sd.name, edits)[1:]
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
                if oc is None or oc.kind != ci.kind or not _same(_norm(oc.value), _norm(ci.value)):
                    cell_fail.append(f"{loc}: {None if oc is None else oc.value!r} != reference {ci.value!r}")
        for (r, c), oc in osd.cells.items():
            key = (sd.name, r, c)
            if key in mapped_out or key in planned:
                continue
            if oc.kind != "blank":
                cell_fail.append(f"{sd.name}!{cell_name(r, c)}: unplanned content {oc.value or oc.formula!r}")
    checks.append(Check("cell_parity", "Untouched cells identical; only planned deltas",
                        "fail" if cell_fail else ("warn" if unsupported else "pass"),
                        f"{len(mapped_out)} reference cells traced through the row map (independent translator); "
                        f"{len(planned)} planned edits" + (f"; {len(cell_fail)} unexplained differences" if cell_fail
                                                         else "") +
                        (f"; {len(unsupported)} formulas outside the independent translator" if unsupported else ""),
                        (cell_fail + unsupported)[:50]))

    # 5. planned values, generated formulas, link semantics ------------------------------------------
    value_fail, gen_fail, link_fail = [], [], []
    for (sheet, r, c), o in planned.items():
        oc = out_model.get(sheet, r, c)
        loc = f"{sheet}!{cell_name(r, c)}"
        if o["op"] == "set_value":
            t = o["type"]
            if t == "blank":
                if oc is not None and oc.kind != "blank":
                    value_fail.append(f"{loc}: expected blank (unknown), found {oc.value!r}")
            elif t == "number":
                if oc is None or oc.kind != "n" or _dec(oc.value) != Decimal(o["value"]):
                    value_fail.append(f"{loc}: expected {o['value']}, found {None if oc is None else oc.value!r}")
            elif t == "text":
                if oc is None or oc.kind == "f":
                    value_fail.append(f"{loc}: expected text {o['value']!r}, found "
                                      f"{'a formula (injection)' if oc is not None else None}")
                elif str(oc.value) != o["value"]:
                    value_fail.append(f"{loc}: expected text {o['value']!r}, found {oc.value!r}")
            elif t == "bool":
                if oc is None or oc.value is not (o["value"] == "true"):
                    value_fail.append(f"{loc}: expected {o['value']}, found {None if oc is None else oc.value!r}")
            continue
        ex = out_model.get(sheet, o["from_row"], c)
        if oc is None or oc.kind != "f":
            gen_fail.append(f"{loc}: expected a generated formula, found {None if oc is None else oc.value!r}")
            continue
        if ex is None or ex.kind != "f":
            gen_fail.append(f"{loc}: exemplar {sheet}!{cell_name(o['from_row'], c)} holds no formula")
            continue
        if _region_of(regions, sheet, o["from_row"], fmap) is None:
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
    n_links = 0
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
            ts, trow, tcol, _sg = tgt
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
    checks.append(Check("planned_values", "Planned values written exactly (decimal)", "fail" if value_fail else "pass",
                        f"{sum(1 for o in planned.values() if o['op'] == 'set_value')} planned cells checked",
                        value_fail[:50]))
    checks.append(Check("generated_formulas", "Generated formulas exactly as derived independently",
                        "fail" if gen_fail else "pass",
                        f"{sum(1 for o in planned.values() if o['op'] != 'set_value')} generated formulas checked",
                        gen_fail[:50]))
    checks.append(Check("link_semantics", "Every statement line links to its own record", "fail" if link_fail else
                        "pass", f"{n_links} mirror links checked", link_fail[:50]))

    # 6. styles: new rows inherit their *planned* exemplar, which must be a row of the same region ---------
    inherit_fail = []
    for k, o in enumerate(struct_ops):
        if o["op"] != "insert_rows":
            continue
        reg = regions.get(o.get("region_id") or "")
        ex = o.get("exemplar_row")
        if reg is None or ex is None or ex not in {rr.row for rr in reg.rows}:
            inherit_fail.append(f"insert at {o['sheet']}!{o['at']}: exemplar row {ex} is not a row of its region")
            continue
        ex_final = fmap(o["sheet"], ex, k)
        osd = out_model.by_name[o["sheet"]]
        ex_cells = {c: ci for (rr, c), ci in osd.cells.items() if rr == ex_final}
        for nr in inserted[k]:
            for c, eci in ex_cells.items():
                nci = osd.cells.get((nr, c))
                if nci is None or nci.style_key != eci.style_key:
                    inherit_fail.append(f"{o['sheet']}!{cell_name(nr, c)}: style differs from exemplar row {ex_final}")
    checks.append(Check("style_parity", "Styles preserved; new rows match their planned exemplar",
                        "fail" if (style_fail or inherit_fail) else "pass",
                        f"{len(style_fail)} style differences in existing cells, {len(inherit_fail)} on new rows",
                        (style_fail + inherit_fail)[:50]))

    # 7. positional objects compared exactly --------------------------------------------------------
    try:
        expected, obj_unsup = O.predict(O.collect(ref_pkg), edits)
        obj_fail = O.diff(expected, O.collect(out_pkg))
    except Exception as exc:
        obj_fail, obj_unsup, expected = [f"object inspection failed: {exc}"], [], []
    checks.append(Check("objects", "Names, tables, charts, validation, formats, merges, notes point exactly where "
                        "expected", "fail" if obj_fail else ("warn" if obj_unsup else "pass"),
                        f"{len(expected)} positional objects compared" + (f"; {len(obj_fail)} differences" if obj_fail
                                                                         else ""), (obj_fail + obj_unsup)[:50]))

    # 8. independent source reconciliation ------------------------------------------------------------
    rc, stats = reconcile(plan, bundle, out_model, ref_model, region_rows, in_memory)
    checks.append(rc)

    # 9. comparative-period provenance ---------------------------------------------------------------
    checks.append(_historical(plan, bundle, out_model, ref_model, fmap, region_rows, tables))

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
    incomplete_cells = set(_incomplete(out_model, g_out, plan))
    indep = _numerical(rep, out_path, out_model, ref_model, fmap, backends, incomplete_cells, g_out,
                       reference=bundle.reference)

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
    return _finish(rep, plan, incomplete_cells)


def _finish(rep: Report, plan: Plan, incomplete: set) -> Report:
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
    # results that depend on when or where the workbook is calculated: the stored value is a snapshot
    unrepeatable = {k for k, info in graph.formulas.items() if UNREPEATABLE_FUNCS.intersection(info.functions)}
    if unrepeatable:
        unrepeatable |= graph.downstream(unrepeatable)
    mismatch, uncovered, new_err, excel_only, arrays = [], set(), [], [], []
    agreed: dict = {}
    ref_errs = _ref_errors(ref_model, fmap)
    for (s, r, c), ci in formula_cells.items():
        loc = f"{s}!{cell_name(r, c)}"
        if (s, r, c) in unrepeatable:
            continue
        if ci.formula_type == "array" and ci.array_ref and ":" in ci.array_ref and \
                ci.array_ref.split(":")[0] != ci.array_ref.split(":")[1]:
            uncovered.add(loc)             # only the first cell of an array result is recomputed: the rest of
            arrays.append(loc)             # its range (and the range's size) is not checked
        vals = [(res.name, res.values[(s, r, c)]) for res in good if (s, r, c) in res.values]
        if not vals:
            uncovered.add(loc)
            continue
        for name, v in vals:
            if ci.cached is None:
                uncovered.add(loc)
            elif not _same(v, ci.cached):
                mismatch.append(f"{loc}: cached {ci.cached!r} but {name} computes {v!r}")
        if (s, r, c) in outside and all(name == "excel" for name, _v in vals):
            uncovered.add(loc)             # Excel may have supplied this result: it cannot also certify it
            excel_only.append(loc)
        agreed[(s, r, c)] = vals[0][1]
        errs = [str(v).upper() for _n, v in vals if isinstance(v, str) and B.is_error(v)]
        if errs and ref_errs.get((s, r, c)) != errs[0]:
            new_err.append(f"{loc}: evaluates to {errs[0]} (not an error in the reference)")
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
    if arrays:
        detail += (f"; {len(arrays)} array formulas fill more than one cell: only their first cell is "
                   "recomputed, so they are not certified")
    if unrepeatable:
        detail += (f"; {len(unrepeatable)} depend on TODAY/NOW/RAND/CELL/INFO: their result is set when the "
                   "workbook is calculated, so it is not compared (the formulas themselves are checked exactly)")
    rep.checks.append(Check("calculation", "Calculation equivalence (independent engine)", status, detail,
                            (mismatch + sorted(uncovered) + bad_engine)[:50]))
    rep.checks.append(Check("new_errors", "No new Excel errors", "fail" if new_err else ("pass" if good else "warn"),
                            f"{len(new_err)} formulas newly evaluate to an error" if good else
                            "not established (no independent engine)", new_err[:30]))
    rep.calc = {"engines": [{"name": r.name, "available": r.available, "failed": r.failed, "mode": r.mode,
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
                "mismatches": len(mismatch), "full_calc_on_load": True}
    return agreed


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
        if isinstance(ci.cached, str) and B.is_error(ci.cached):
            fr = fmap(s, r)
            if fr is not None:
                out[(s, fr, c)] = ci.cached.upper()
    return out


def _historical(plan, bundle, out_model, ref_model, fmap, region_rows, tables) -> Check:
    """Each comparative column's label period must equal the period of the data under it."""
    bp = bundle.blueprint
    ref_p = int(bp.period.reference) if (bp.period.reference or "").isdigit() else None
    tgt = plan.params.get("period")
    delta = (int(tgt) - ref_p) if (tgt and str(tgt).isdigit() and ref_p is not None) else 0
    prov = {(o["sheet"], o["row"], o["col"]): o for o in plan.operations
            if o["op"] == "set_value" and o.get("provenance")}
    fail, notes, n = [], [], 0
    ref_eval = None
    for reg in bp.regions:
        for f in reg.fields:
            if f.role != "historical":
                continue
            fy = int(f.period) if (f.period or "").isdigit() else None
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
                    if g is None or g.period != str(label):
                        fail.append(f"{loc}: reference column {pv['cell']} is not FY{label}")
                        continue
                    rci = ref_model.get(s2, rr, cc)
                    want = None
                    if rci is not None and rci.kind == "n":
                        want = float(rci.value)
                    elif rci is not None and rci.kind == "f":
                        if isinstance(rci.cached, (int, float)) and not isinstance(rci.cached, bool):
                            want = float(rci.cached)
                        else:
                            ref_eval = ref_eval or Evaluator(ref_model)
                            try:
                                v = ref_eval.value(s2, rr, cc)
                                want = float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None
                            except Exception:
                                want = None
                    if want is None or got is None or not _same(float(got), want):
                        fail.append(f"{loc}: {ci.value!r} != reference FY{label} value {want!r} at {pv['cell']}")
                else:
                    recs = dict(tables.get(pv.get("table"), []))
                    rec = recs.get(pv.get("line"))
                    if rec is None:
                        fail.append(f"{loc}: FY{label} source record {pv.get('table')}:{pv.get('line')} not found")
                        continue
                    b = next((x for x in plan.bindings if x.table == pv.get("table")), None)
                    col = b.field_map.get(pv.get("field")) if b else None
                    v, ok = to_decimal(rec.get(col)) if col else (None, False)
                    if not ok or v is None or got is None or got != v * int(pv.get("sign", 1)):
                        fail.append(f"{loc}: {ci.value!r} != FY{label} source value {v} "
                                    f"({pv.get('table')}:{pv.get('line')})")
                    elif key_text(rec.get(b.key_column)) != key_text(pv.get("key")):
                        fail.append(f"{loc}: FY{label} value taken from the wrong record")
    return Check("historical_provenance", "Comparative columns hold data for the period they are labelled with",
                 "fail" if fail else ("warn" if notes else "pass"),
                 f"{n} comparative values checked against their labelled period" +
                 (f"; {len(fail)} problems" if fail else ""), (fail + notes)[:50])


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


def _region_of(regions, sheet, final_row, fmap):
    for reg in regions.values():
        if reg.sheet == sheet and any(fmap(sheet, rr.row) == final_row for rr in reg.rows):
            return reg
    return None


def _norm(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat()
    return v


def _is_table(model, name: str) -> bool:
    return any(t["name"].lower() == name.lower() for sd in model.sheets for t in sd.tables)


def _incomplete(model, graph: DependencyGraph, plan: Plan) -> list[str]:
    seeds = set()
    for ref in plan.expected.get("missing_cells", []):
        sheet, a1 = ref.rsplit("!", 1)
        r, c = split_cell(a1)
        seeds.add((sheet, r, c))
    return sorted(f"{s}!{cell_name(r, c)}" for (s, r, c) in graph.downstream(seeds))
