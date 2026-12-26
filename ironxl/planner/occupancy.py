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


def cells_by_row(sd) -> dict[int, list]:
    """{row: [(column, cell)] in column order}: built once per sheet, so each check reads only its own rows."""
    out: dict[int, list] = {}
    for (r, c), ci in sorted(sd.cells.items(), key=lambda kv: kv[0]):
        out.setdefault(r, []).append((c, ci))
    return out


def check_delete(model, reg: Region, rows: set[int], by_row: dict) -> tuple[list[dict], Collision | None]:
    """Return (authorized cells, collision). Authorized cells are every data-bearing cell being removed.
    ``by_row``: ``cells_by_row`` of the region's sheet."""
    sd = model.by_name[reg.sheet]
    lo, hi = _band(reg)
    authorized, foreign = [], []
    for r, c, ci in ((r, c, ci) for r in sorted(rows) for c, ci in by_row.get(r, ())):
        if not _data_bearing(ci):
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


def check_insert(model, reg: Region, at: int, by_row: dict) -> Collision | None:
    """Would inserting a full row before ``at`` split anything that does not belong to ``reg``?"""
    sd = model.by_name[reg.sheet]
    lo, hi = _band(reg)
    split = []
    above, below = ({c for c, ci in by_row.get(r, ()) if _data_bearing(ci) and not lo <= c <= hi} for r in (at - 1, at))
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


__all__ = ["cells_by_row", "check_delete", "check_insert", "Collision"]
