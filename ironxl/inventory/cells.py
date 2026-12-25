"""Sparse cell-level workbook model (read path shared by inference and the independent verifier).

Only materialised, styled or formula-referenced cells are represented; the implicit empty grid is
never enumerated. The model is built with openpyxl, deliberately a *different* XML reader from the
OOXML patch writer, so that verification re-reads outputs through an independent code path.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import io
from dataclasses import dataclass, field

import openpyxl
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

from ..adapters.package import SafePackage
from ..errors import InvalidInputError, UnsafeInputError
from ..formulas.evaluator import Cell, ExcelError
from ..formulas.references import cell_name, parse_ref


@dataclass
class CellInfo:
    row: int
    col: int
    kind: str                       # n s b e d f blank
    value: object = None
    formula: str | None = None      # without leading "="
    formula_type: str = "normal"    # normal | array | dataTable
    array_ref: str | None = None
    cached: object = None
    number_format: str = "General"
    style_key: str = ""
    bold: bool = False
    italic: bool = False
    indent: int = 0
    fill: str | None = None
    border_top: str | None = None
    border_bottom: str | None = None
    locked: bool = True
    has_comment: bool = False
    hyperlink: str | None = None
    font_size: float | None = None


@dataclass
class SheetData:
    name: str
    index: int
    state: str
    cells: dict[tuple[int, int], CellInfo] = field(default_factory=dict)
    merged: list[str] = field(default_factory=list)
    row_dims: dict[int, dict] = field(default_factory=dict)
    col_dims: dict[str, dict] = field(default_factory=dict)
    protected: bool = False
    data_validations: list[dict] = field(default_factory=list)
    conditional_formats: list[dict] = field(default_factory=list)
    tables: list[dict] = field(default_factory=list)
    max_row: int = 0
    max_col: int = 0
    is_chartsheet: bool = False
    autofilter: bool = False      # sheet or table autofilter present (hidden rows may be filtered rows)


class WorkbookModel:
    """Read-only sparse model. Also implements the evaluator's CellSource protocol."""

    def __init__(self, sheets: list[SheetData], names: dict[tuple[str, str | None], str], date1904: bool):
        self.sheets = sheets
        self.by_name = {s.name: s for s in sheets}
        self.names = names           # (lower name, scope sheet or None) -> text
        self.date1904 = date1904
        self.use_cached_for_inputs = True

    # CellSource -------------------------------------------------------------------------------
    def cell(self, sheet: str, row: int, col: int) -> Cell:
        sd = self.by_name.get(sheet)
        if sd is None:
            return Cell(None, None)
        ci = sd.cells.get((row, col))
        if ci is None:
            return Cell(None, None)
        if ci.kind == "f" and ci.formula_type == "normal":
            return Cell(ci.cached, ci.formula)
        if ci.kind == "f":
            return Cell(ci.cached, "__UNSUPPORTED_ARRAY__()")
        v = ci.value
        if isinstance(v, (dt.datetime, dt.date)):
            v = to_serial(v, self.date1904)
        if isinstance(v, dt.time):
            v = (v.hour * 3600 + v.minute * 60 + v.second) / 86400.0
        if isinstance(v, str) and ci.kind == "e":
            v = ExcelError(v)
        return Cell(v, None)

    def sheet_names(self) -> list[str]:
        return [s.name for s in self.sheets]

    def defined_name(self, name: str, sheet: str | None) -> str | None:
        key = name.lower()
        return self.names.get((key, sheet)) or self.names.get((key, None))

    def used_bounds(self, sheet: str) -> tuple[int, int]:
        sd = self.by_name.get(sheet)
        return (sd.max_row, sd.max_col) if sd else (0, 0)

    def row_hidden(self, sheet: str, row: int) -> bool:
        sd = self.by_name.get(sheet)
        return bool(sd and (sd.row_dims.get(row) or {}).get("hidden"))

    def has_filter(self, sheet: str) -> bool:
        sd = self.by_name.get(sheet)
        return bool(sd and sd.autofilter)

    # helpers ----------------------------------------------------------------------------------
    def get(self, sheet: str, row: int, col: int) -> CellInfo | None:
        sd = self.by_name.get(sheet)
        return sd.cells.get((row, col)) if sd else None

    def formula_cells(self):
        for sd in self.sheets:
            for (r, c), ci in sd.cells.items():
                if ci.kind == "f":
                    yield sd.name, r, c, ci


def to_serial(v, date1904: bool) -> float:
    base = dt.datetime(1904, 1, 1) if date1904 else dt.datetime(1899, 12, 30)
    if isinstance(v, dt.date) and not isinstance(v, dt.datetime):
        v = dt.datetime(v.year, v.month, v.day)
    delta = v - base
    return delta.days + delta.seconds / 86400.0


def scan_xml_safety(pkg: SafePackage) -> None:
    """Reject packages whose XML parts declare DTDs/entities before any third-party parser sees them."""
    for name in pkg.order:
        low = name.lower()
        if low.endswith((".xml", ".rels", ".vml")):
            data = pkg.read(name)
            head = data[:65536].lower()
            if b"<!doctype" in head or b"<!entity" in head:
                raise UnsafeInputError(f"part {name} declares a DTD/entities; refusing to load",
                                       details={"part": name})


def _style_key(c, cache: dict | None = None) -> str:
    """Content hash of a cell's effective style. Cells sharing an identical style array share the computed
    key (the content, not the index, is hashed, so keys compare across workbooks)."""
    if cache is not None:
        try:
            sid = tuple(c._style)
        except Exception:
            sid = None
        if sid is not None:
            k = cache.get(sid)
            if k is None:
                k = cache[sid] = _style_key(c)
            return k
    try:
        parts = (repr(c.font), repr(c.fill), repr(c.border), c.number_format, repr(c.alignment),
                 repr(c.protection))
    except Exception:  # pragma: no cover - defensive
        return ""
    return hashlib.sha1("|".join(parts).encode()).hexdigest()[:16]


def _color(fill) -> str | None:
    try:
        if fill is None or fill.fill_type in (None, "none"):
            return None
        fg = fill.fgColor
        return str(fg.rgb if fg.type == "rgb" else f"{fg.type}:{fg.value}")
    except Exception:
        return None


def load_model(pkg: SafePackage) -> WorkbookModel:
    scan_xml_safety(pkg)
    try:
        wb = openpyxl.load_workbook(io.BytesIO(pkg.raw), data_only=False, keep_links=True, rich_text=False)
        wbv = openpyxl.load_workbook(io.BytesIO(pkg.raw), data_only=True, keep_links=True, rich_text=False)
    except Exception as exc:
        raise InvalidInputError(f"{pkg.name}: workbook could not be read: {exc}") from exc
    sheets: list[SheetData] = []
    style_cache: dict = {}
    for idx, ws in enumerate(wb.worksheets + list(getattr(wb, "chartsheets", []))):
        is_chart = ws.__class__.__name__ == "Chartsheet"
        sd = SheetData(ws.title, wb.sheetnames.index(ws.title) if ws.title in wb.sheetnames else idx,
                       getattr(ws, "sheet_state", "visible"), is_chartsheet=is_chart)
        if is_chart:
            sheets.append(sd)
            continue
        wsv = wbv[ws.title]
        sd.protected = bool(ws.protection.sheet)
        sd.merged = [str(r) for r in ws.merged_cells.ranges]
        for (r, c), cell in ws._cells.items():
            v = cell.value
            ci = CellInfo(r, c, "blank")
            if isinstance(v, ArrayFormula):
                ci.kind, ci.formula, ci.formula_type, ci.array_ref = "f", (v.text or "").lstrip("="), "array", v.ref
            elif isinstance(v, DataTableFormula):
                ci.kind, ci.formula, ci.formula_type = "f", "", "dataTable"
            elif cell.data_type == "f" and isinstance(v, str):
                ci.kind, ci.formula = "f", v[1:] if v.startswith("=") else v
            elif v is None:
                ci.kind = "blank"
            elif cell.data_type == "b" or isinstance(v, bool):
                ci.kind, ci.value = "b", bool(v)
            elif cell.data_type == "e":
                ci.kind, ci.value = "e", str(v)
            elif isinstance(v, (int, float)):
                ci.kind, ci.value = "n", v
            elif isinstance(v, (dt.datetime, dt.date, dt.time)):
                ci.kind, ci.value = "d", v
            else:
                ci.kind, ci.value = "s", str(v)
            if ci.kind == "f":
                cv = wsv._cells.get((r, c))
                cached = cv.value if cv is not None else None
                if isinstance(cached, (dt.datetime, dt.date)):
                    cached = to_serial(cached, wb.epoch == openpyxl.utils.datetime.CALENDAR_MAC_1904)
                if cv is not None and cv.data_type == "e" and isinstance(cached, str):
                    cached = ExcelError(cached)
                ci.cached = cached
            ci.number_format = cell.number_format or "General"
            ci.style_key = _style_key(cell, style_cache)
            f = cell.font
            ci.bold = bool(f and f.b)
            ci.italic = bool(f and f.i)
            ci.font_size = float(f.sz) if f and f.sz else None
            ci.indent = int(cell.alignment.indent or 0) if cell.alignment else 0
            ci.fill = _color(cell.fill)
            b = cell.border
            ci.border_top = b.top.style if b and b.top else None
            ci.border_bottom = b.bottom.style if b and b.bottom else None
            ci.locked = bool(cell.protection.locked) if cell.protection else True
            ci.has_comment = cell.comment is not None
            ci.hyperlink = cell.hyperlink.target if cell.hyperlink is not None and cell.hyperlink.target else (
                cell.hyperlink.location if cell.hyperlink is not None else None)
            sd.cells[(r, c)] = ci
            sd.max_row = max(sd.max_row, r)
            sd.max_col = max(sd.max_col, c)
        for r, rd in ws.row_dimensions.items():
            attrs = {k: v for k, v in (("ht", rd.ht), ("hidden", rd.hidden), ("outline", rd.outlineLevel))
                     if v not in (None, False, 0)}
            if attrs:
                sd.row_dims[r] = attrs
        for k, cd in ws.column_dimensions.items():
            attrs = {kk: v for kk, v in (("width", cd.width), ("hidden", cd.hidden),
                                         ("outline", cd.outlineLevel)) if v not in (None, False, 0)}
            if attrs:
                sd.col_dims[k] = attrs
        for dv in ws.data_validations.dataValidation:
            sd.data_validations.append({"sqref": str(dv.sqref), "type": dv.type, "formula1": dv.formula1,
                                        "formula2": dv.formula2})
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                sd.conditional_formats.append({"sqref": str(cf.sqref), "type": rule.type,
                                               "formula": list(rule.formula or [])})
        for t in ws.tables.values():
            sd.tables.append({"name": t.name, "ref": t.ref})
            if getattr(t, "autoFilter", None) is not None:
                sd.autofilter = True
        if getattr(ws.auto_filter, "ref", None):
            sd.autofilter = True
        sheets.append(sd)
    names: dict[tuple[str, str | None], str] = {}
    for n, dn in wb.defined_names.items():
        names[(n.lower(), None)] = dn.attr_text
    for ws in wb.worksheets:
        for n, dn in ws.defined_names.items():
            names[(n.lower(), ws.title)] = dn.attr_text
    model = WorkbookModel(sheets, names, wb.epoch == openpyxl.utils.datetime.CALENDAR_MAC_1904)
    _add_referenced_blanks(model)
    return model


def _add_referenced_blanks(model: WorkbookModel) -> None:
    """Single-cell references to unmaterialised cells are inventoried as 'blank' (referenced)."""
    from ..formulas.translate import references_in
    for sheet, r, c, ci in list(model.formula_cells()):
        for ref in references_in(ci.formula or ""):
            if ref.is_range or ref.is_external or ref.is_error or ref.is_3d:
                continue
            sh = ref.resolved_sheet(sheet)
            sd = model.by_name.get(sh)
            if sd is None or ref.start.row is None or ref.start.col is None:
                continue
            key = (ref.start.row, ref.start.col)
            if key not in sd.cells:
                sd.cells[key] = CellInfo(key[0], key[1], "blank")


def describe_cell(sheet: str, ci: CellInfo) -> str:
    return f"{sheet}!{cell_name(ci.row, ci.col)}"


__all__ = ["CellInfo", "SheetData", "WorkbookModel", "load_model", "to_serial", "parse_ref"]
