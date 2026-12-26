"""Workbook diff: package parts and cells (values, formulas, styles), positional."""
from __future__ import annotations

from pathlib import Path

from ..adapters.package import SafePackage, require_supported_workbook
from ..formulas.references import cell_name
from ..inventory.cells import load_model
from ..inventory.package import inventory_package


def _shown(ci):
    """A cell's content as Excel shows it in the formula bar: a formula with its "=", else the value."""
    return "=" + ci.formula if ci.formula else ci.value


def diff_workbooks(a: str | Path, b: str | Path, *, max_items: int = 500) -> dict:
    require_supported_workbook(a)
    require_supported_workbook(b)
    pa, pb = SafePackage.open(a), SafePackage.open(b)
    ia, ib = inventory_package(pa), inventory_package(pb)
    parts_a = {p["name"]: p["sha256"] for p in ia.parts}
    parts_b = {p["name"]: p["sha256"] for p in ib.parts}
    ma, mb = load_model(pa), load_model(pb)
    cells = []
    for sd in ma.sheets:
        od = mb.by_name.get(sd.name)
        if od is None:
            cells.append({"sheet": sd.name, "change": "sheet_removed"})
            continue
        for key in sorted(set(sd.cells) | set(od.cells)):
            x, y = sd.cells.get(key), od.cells.get(key)
            ref = f"{sd.name}!{cell_name(*key)}"
            if x is None:
                if y.kind != "blank":
                    cells.append({"cell": ref, "change": "added", "new": _shown(y)})
                continue
            if y is None:
                if x.kind != "blank":
                    cells.append({"cell": ref, "change": "removed", "old": _shown(x)})
                continue
            if x.kind != y.kind or x.value != y.value or x.formula != y.formula:
                cells.append({"cell": ref, "change": "modified", "old": _shown(x), "new": _shown(y)})
            elif x.style_key != y.style_key:
                cells.append({"cell": ref, "change": "style"})
    for sd in mb.sheets:
        if sd.name not in ma.by_name:
            cells.append({"sheet": sd.name, "change": "sheet_added"})
    return {
        "a": str(a), "b": str(b), "a_sha256": pa.sha256, "b_sha256": pb.sha256,
        "parts": {"added": sorted(set(parts_b) - set(parts_a)), "removed": sorted(set(parts_a) - set(parts_b)),
                  "changed": sorted(n for n in parts_a if n in parts_b and parts_a[n] != parts_b[n])},
        "features": {k: [ia.features.get(k, 0), ib.features.get(k, 0)] for k in sorted(set(ia.features) | set(ib.features))
                     if ia.features.get(k, 0) != ib.features.get(k, 0)},
        "cell_changes": len(cells), "cells": cells[:max_items], "truncated": len(cells) > max_items,
    }
