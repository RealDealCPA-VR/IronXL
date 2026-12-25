"""Two-dimensional occupancy analysis for structural (row) edits.

The writer inserts and deletes *entire worksheet rows*. That is only safe when nothing else lives in those
rows. This module maps every non-blank cell, merged range and table on a sheet to an *owner* (a learned
region, or ``foreign``) and runs a preflight collision analysis for each structural operation:

* delete rows R of region X: every data-bearing cell in R must belong to X's column band. Any foreign cell,
  any merged range crossing the band boundary, any table that is not X's own -> collision (blocked).
* insert a row at r for region X: a foreign block that straddles the boundary (content in both r-1 and r
  outside X's columns), a merged range spanning r-1..r, or a table whose rows straddle r but whose columns
  are disjoint from X's band would be split -> collision (blocked).

Collisions are blocking exceptions: IronXL fails closed rather than damaging a neighbouring table.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from ..formulas.references import cell_name, idx_to_col, split_cell
from ..ir.schema import Region


@dataclass
class Collision:
    sheet: str
    op: str
    rows: tuple[int, int]
    cells: list[str] = field(default_factory=list)
    reason: str = ""


def parse_range_bounds(ref: str) -> tuple[int, int, int, int]:
    a, _, b = ref.replace("$", "").partition(":")
    r1, c1 = split_cell(a)
    r2, c2 = split_cell(b) if b else (r1, c1)
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def _band(reg: Region) -> tuple[int, int]:
    return reg.col_lo, reg.col_hi


def _data_bearing(ci) -> bool:
    return ci is not None and (ci.kind != "blank" or ci.has_comment or bool(ci.hyperlink))


def region_footprints(regions: list[Region]) -> dict[str, list[tuple[str, int, int, int, int]]]:
    """sheet -> [(region id, r1, c1, r2, c2)] including header and summary rows."""
    out: dict[str, list] = {}
    for reg in regions:
        r1 = min([reg.first_row] + ([reg.header_row] if reg.header_row else []))
        r2 = max([reg.last_row] + [s.row for s in reg.summaries])
        out.setdefault(reg.sheet, []).append((reg.id, r1, reg.col_lo, r2, reg.col_hi))
    return out


def check_delete(model, reg: Region, rows: set[int]) -> tuple[list[dict], Collision | None]:
    """Return (authorized cells, collision). Authorized cells are every data-bearing cell being removed."""
    sd = model.by_name[reg.sheet]
    lo, hi = _band(reg)
    authorized, foreign = [], []
    for (r, c), ci in sorted(sd.cells.items()):
        if r not in rows or not _data_bearing(ci):
            continue
        loc = f"{reg.sheet}!{cell_name(r, c)}"
        if lo <= c <= hi:
            authorized.append({"cell": loc, "kind": ci.kind,
                               "value": ci.formula if ci.kind == "f" else (None if ci.value is None else str(ci.value))})
        else:
            foreign.append(loc)
    for m in sd.merged:
        r1, c1, r2, c2 = parse_range_bounds(m)
        if any(r1 <= r <= r2 for r in rows):
            inside_rows = all(r in rows for r in range(r1, r2 + 1))
            inside_cols = lo <= c1 and c2 <= hi
            if not (inside_rows and inside_cols):
                foreign.append(f"{reg.sheet}!{m} (merged)")
    for t in sd.tables:
        r1, c1, r2, c2 = parse_range_bounds(t["ref"])
        if any(r1 <= r <= r2 for r in rows) and not (lo <= c1 and c2 <= hi):
            foreign.append(f"{reg.sheet}!{t['ref']} (table {t['name']})")
    col = None
    if foreign:
        col = Collision(reg.sheet, "delete", (min(rows), max(rows)), foreign[:50],
                        "deleting these worksheet rows would also delete content outside region "
                        f"'{reg.title or reg.id}' (columns {idx_to_col(lo)}:{idx_to_col(hi)})")
    return authorized, col


def check_insert(model, reg: Region, at: int) -> Collision | None:
    """Would inserting a full row before ``at`` split anything that does not belong to ``reg``?"""
    sd = model.by_name[reg.sheet]
    lo, hi = _band(reg)
    split = []
    above = {c for (r, c), ci in sd.cells.items() if r == at - 1 and _data_bearing(ci) and not lo <= c <= hi}
    below = {c for (r, c), ci in sd.cells.items() if r == at and _data_bearing(ci) and not lo <= c <= hi}
    for c in sorted(above & below):
        split.append(f"{reg.sheet}!{cell_name(at - 1, c)}:{cell_name(at, c)}")
    for m in sd.merged:
        r1, c1, r2, c2 = parse_range_bounds(m)
        if r1 <= at - 1 and r2 >= at:
            split.append(f"{reg.sheet}!{m} (merged)")
    for t in sd.tables:
        r1, c1, r2, c2 = parse_range_bounds(t["ref"])
        if r1 < at <= r2 and (c2 < lo or c1 > hi):
            split.append(f"{reg.sheet}!{t['ref']} (table {t['name']})")
    if split:
        return Collision(reg.sheet, "insert", (at, at), split[:50],
                         f"inserting a worksheet row at {at} for region '{reg.title or reg.id}' would split content "
                         "beside it")
    return None


def occupancy_summary(model, regions: list[Region]) -> dict:
    """Per sheet: region footprints and foreign data-bearing cells (for inspection and evidence)."""
    fp = region_footprints(regions)
    out = {}
    for sd in model.sheets:
        rects = fp.get(sd.name, [])
        foreign = 0
        for (r, c), ci in sd.cells.items():
            if not _data_bearing(ci):
                continue
            if not any(r1 <= r <= r2 and c1 <= c <= c2 for (_i, r1, c1, r2, c2) in rects):
                foreign += 1
        overlaps = []
        for i, a in enumerate(rects):
            for b in rects[i + 1:]:
                rows_meet = a[1] <= b[3] and b[1] <= a[3]
                cols_meet = a[2] <= b[4] and b[2] <= a[4]
                if rows_meet and cols_meet:
                    overlaps.append([a[0], b[0], "intersecting"])
                elif rows_meet and (a[4] + 1 >= b[2] and b[4] + 1 >= a[2]):
                    overlaps.append([a[0], b[0], "adjacent"])
                elif rows_meet:
                    overlaps.append([a[0], b[0], "side-by-side"])
        out[sd.name] = {"regions": [list(x) for x in rects], "unowned_cells": foreign, "relations": overlaps}
    return out


__all__ = ["check_delete", "check_insert", "occupancy_summary", "region_footprints", "Collision"]
