"""Blueprint compiler: inventory -> structure -> semantics -> formulas -> versioned IR."""
from __future__ import annotations

import datetime as dt
from collections import Counter
from pathlib import Path

from ..adapters.package import SafePackage, require_supported_workbook
from ..formulas.evaluator import (ENGINE_NAME, SUPPORTED_FUNCTIONS, CircularReference, Evaluator,
                                  Unverifiable, values_equal)
from ..formulas.graph import VOLATILE_FUNCS, DependencyGraph, analyse_formula
from ..inventory.capability import capabilities_from_inventory
from ..inventory.cells import load_model
from ..inventory.package import inventory_package
from ..ir.schema import (Blueprint, DefinedName, Rules, SheetModel, SourceInfo, VersionEntry)
from ..limits import CancelToken, Limits, default_limits
from ..version import __version__
from .regions import detect_regions
from .roles import classify, detect_period, infer_invariants, tag_region_semantics


def now_iso() -> str:
    return dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat()


def apply_rules(bp: Blueprint) -> None:
    """Fold approved rules into the IR (rules win over inference; provenance recorded)."""
    rules = bp.rules
    for reg in bp.regions:
        pol = rules.region_policies.get(reg.id, {})
        for k in ("expansion", "absence"):
            if k in pol:
                setattr(reg, k, pol[k])
        for f in reg.fields:
            fp = pol.get("fields", {}).get(f.id, {})
            for k in ("required", "null_policy", "default", "role"):
                if k in fp:
                    setattr(f, k, fp[k])
    for rec in bp.cells:
        key = f"{rec.sheet}!{rec.ref}"
        if key in rules.role_overrides:
            rec.role, rec.confidence, rec.reason, rec.provenance = rules.role_overrides[key], 1.0, "approved rule", "rule"
    confirmed = {i.id for i in rules.invariants}
    bp.invariants = [i for i in bp.invariants if i.id not in confirmed] + list(rules.invariants)


def compile_blueprint(path: str | Path, *, policy: str = "strict", examples: list[str] | None = None,
                      rules: Rules | None = None, limits: Limits | None = None,
                      cancel: CancelToken | None = None) -> tuple[Blueprint, bytes]:
    limits = limits or default_limits()
    cancel = cancel or CancelToken(limits.max_seconds)
    p = Path(path)
    fmt = require_supported_workbook(p)
    pkg = SafePackage.open(p, limits=limits)
    inv = inventory_package(pkg)
    cancel.check()
    model = load_model(pkg)
    total_cells = sum(len(s.cells) for s in model.sheets)
    if total_cells > limits.max_cells:
        from ..errors import UnsafeInputError
        raise UnsafeInputError(f"workbook has {total_cells} relevant cells (> max_cells {limits.max_cells})")
    cancel.check()
    regions = detect_regions(model)
    period = detect_period(model, regions)
    tag_region_semantics(regions, period)
    cells = classify(model, regions, period, (rules or Rules()).role_overrides)
    cancel.check()
    ev = Evaluator(model)
    invariants = infer_invariants(model, cells, ev)

    # formula intelligence ------------------------------------------------------------------
    graph = DependencyGraph()
    fn_counter: Counter = Counter()
    patterns: Counter = Counter()
    stats = Counter()
    unsupported_fns: Counter = Counter()
    oracle = Counter()
    mismatches = []
    for sheet, r, c, ci in model.formula_cells():
        info = analyse_formula((sheet, r, c), ci.formula or "", model.defined_name)
        graph.add(info)
        for fname in info.functions:
            fn_counter[fname] += 1
            if fname not in SUPPORTED_FUNCTIONS:
                unsupported_fns[fname] += 1
            if fname in VOLATILE_FUNCS:
                stats["volatile"] += 1
        stats["formulas"] += 1
        stats["external"] += int(info.external)
        stats["dynamic"] += int(info.dynamic)
        stats["three_d"] += int(info.three_d)
        stats["ref_errors"] += info.ref_errors
        stats["parse_errors"] += int(info.parse_error is not None)
        stats[f"type_{ci.formula_type}"] += 1
        if ci.cached is not None and ci.formula_type == "normal":
            try:
                got = ev.value(sheet, r, c)
                if values_equal(got, ci.cached):
                    oracle["match"] += 1
                else:
                    oracle["mismatch"] += 1
                    if len(mismatches) < 20:
                        mismatches.append({"cell": f"{sheet}!{r}:{c}", "cached": ci.cached, "oracle": got})
            except (Unverifiable, CircularReference, Exception):
                oracle["unverifiable"] += 1
    for rec in cells:
        if rec.pattern:
            patterns[rec.pattern] += 1
    cycles = graph.cycles()
    formula_stats = {
        **dict(stats),
        "functions": dict(fn_counter.most_common()),
        "unsupported_functions": dict(unsupported_fns),
        "repeated_patterns": {k: v for k, v in patterns.most_common(25) if v > 1},
        "cycles": [[f"{s}!{r}:{c}" for (s, r, c) in cyc] for cyc in cycles],
        "iterative_calc_enabled": inv.workbook.get("calc", {}).get("iterate") in ("1", "true"),
        "oracle_self_check": {"engine": ENGINE_NAME, **dict(oracle), "mismatches": mismatches},
    }

    # assemble ------------------------------------------------------------------------------
    sheets = []
    for sh in inv.sheets:
        sd = model.by_name.get(sh["name"])
        sheets.append(SheetModel(
            name=sh["name"], index=sh["index"], state=sh["state"], part=sh["part"], kind=sh["kind"],
            max_row=sd.max_row if sd else 0, max_col=sd.max_col if sd else 0,
            cell_count=len(sd.cells) if sd else 0,
            formula_count=sum(1 for c in sd.cells.values() if c.kind == "f") if sd else 0,
            merged=list(sd.merged) if sd else [], protected=sd.protected if sd else False,
            has_comments=any(c.has_comment for c in sd.cells.values()) if sd else False,
            has_drawing=bool(inv.sheet_features.get(sh["name"], {}).get("drawing_refs"))))
    names = []
    sheet_by_local = {str(s["index"]): s["name"] for s in inv.sheets}
    for dn in inv.workbook.get("defined_names", []):
        names.append(DefinedName(dn["name"], dn["text"], sheet_by_local.get(dn["local_sheet_id"]) if
                                 dn["local_sheet_id"] is not None else None, dn["hidden"]))
    exceptions = []
    for br in inv.broken_relationships:
        exceptions.append({"severity": "review", "kind": "broken_relationship", "message":
                           f"relationship {br['id']} in {br['from']} targets missing part {br['target']}"})
    if unsupported_fns:
        exceptions.append({"severity": "info", "kind": "calc_coverage", "message":
                           f"functions outside the built-in oracle: {', '.join(sorted(unsupported_fns))} "
                           "(their results will be reported unverifiable)"})
    if cycles and not formula_stats["iterative_calc_enabled"]:
        exceptions.append({"severity": "review", "kind": "circular_reference",
                           "message": f"{len(cycles)} circular reference group(s) without iterative calculation"})
    for rec in cells:
        if rec.role == "ambiguous" and rec.kind in ("n", "d"):
            exceptions.append({"severity": "info", "kind": "ambiguous_cell", "message":
                               f"{rec.sheet}!{rec.ref}: constant outside any region and unreferenced",
                               "refs": [f"{rec.sheet}!{rec.ref}"]})
    bp = Blueprint(
        created=now_iso(), engine=f"ironxl/{__version__}", policy=policy, exportable=False,
        sensitivity={"data_bearing": True, "reason": "blueprint retains reference cell values, cached results "
                     "and the reference package; sanitised portable export is not certified (P1)"},
        source=SourceInfo(p.name, pkg.sha256, fmt, len(pkg.raw), len(inv.parts)),
        capabilities=capabilities_from_inventory(inv.features, inv.feature_parts, inv.unknown_parts),
        sheets=sheets, names=names, cells=cells, regions=regions, period=period, invariants=invariants,
        rules=rules or Rules(), formula_stats=formula_stats, exceptions=exceptions)
    if examples:
        _learn_from_examples(bp, examples, limits)
    apply_rules(bp)
    bp.semantic_hash = bp.compute_semantic_hash()
    bp.blueprint_id = "bp-" + bp.semantic_hash[:16]
    bp.history = [VersionEntry(1, bp.semantic_hash, "compiled from reference", bp.created)]
    return bp, pkg.raw


def _learn_from_examples(bp: Blueprint, examples: list[str], limits: Limits) -> None:
    """Cells that change across period examples are inputs; cells that never change are constants."""
    others = []
    for ex in examples:
        require_supported_workbook(ex)
        others.append(load_model(SafePackage.open(ex, limits=limits)))
    for rec in bp.cells:
        if rec.kind not in ("n", "d") or rec.role not in ("ambiguous", "assumption", "input"):
            continue
        vals = []
        for m in others:
            ci = m.get(rec.sheet, rec.row, rec.col)
            vals.append(ci.value if ci is not None else None)
        if all(v == rec.value for v in vals):
            if rec.role != "input":
                rec.role, rec.reason = "constant", f"unchanged across {len(others) + 1} examples"
                rec.confidence = 0.85
            rec.tags.append("stable_across_examples")
        else:
            rec.tags.append("varies_across_examples")
            if rec.role in ("ambiguous", "assumption"):
                rec.role, rec.reason, rec.confidence = "input", f"varies across {len(others) + 1} examples", 0.8
    bp.exceptions = [e for e in bp.exceptions if not (e.get("kind") == "ambiguous_cell" and any(
        r.role != "ambiguous" and f"{r.sheet}!{r.ref}" in e.get("refs", []) for r in bp.cells))]
