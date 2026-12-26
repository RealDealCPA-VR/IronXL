"""Sparse cell-level workbook model (read path shared by inference and the independent verifier).

Only materialised, styled or formula-referenced cells are represented; the implicit empty grid is
never enumerated. The model is built with openpyxl, deliberately a *different* XML reader from the
OOXML patch writer, so that verification re-reads outputs through an independent code path.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import io
import types
from dataclasses import dataclass, field

import openpyxl
import openpyxl.reader.excel as _xl_excel
from openpyxl.worksheet._reader import WorksheetReader, WorkSheetParser
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

from ..adapters.package import SafePackage, declares_dtd
from ..runtime.resources import building
from ..errors import InvalidInputError, UnsafeInputError
from ..formulas.evaluator import Cell, ExcelError
from ..formulas.engine_form import TableDef
from ..formulas.references import parse_ref, split_cell


STYLE_ATTRS = ("number_format", "style_key", "bold", "italic", "font_size", "indent", "fill", "border_top",
               "border_bottom", "locked")
_DEFAULT_STYLE = ("General", "", False, False, None, 0, None, None, None, True)


@dataclass(slots=True)
class CellInfo:
    row: int
    col: int
    kind: str                       # n s b e d f blank
    value: object = None
    formula: str | None = None      # without leading "="
    formula_type: str = "normal"    # normal | array | dataTable
    array_ref: str | None = None
    cached: object = None
    has_comment: bool = False
    hyperlink: str | None = None
    # the style-derived attributes (STYLE_ATTRS, readable and settable as properties): one tuple shared by every
    # cell with the same style, instead of ten slots per cell
    style: tuple = _DEFAULT_STYLE


def _style_property(i: int, name: str) -> property:
    def get(self):
        return self.style[i]

    def set_(self, v):
        st = list(self.style)
        st[i] = v
        self.style = tuple(st)
    return property(get, set_, doc=f"style attribute {name!r}")


for _i, _n in enumerate(STYLE_ATTRS):
    setattr(CellInfo, _n, _style_property(_i, _n))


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
    dynamic: set = field(default_factory=set)   # (row, col) of dynamic-array anchors (Excel's spilling formulas)


class WorkbookModel:
    """Read-only sparse model. Also implements the evaluator's CellSource protocol."""

    def __init__(self, sheets: list[SheetData], names: dict[tuple[str, str | None], str], date1904: bool):
        self.sheets = sheets
        self.by_name = {s.name: s for s in sheets}
        self.names = names           # (lower name, scope sheet or None) -> text
        self.date1904 = date1904
        self.tables: dict[str, TableDef] = {}       # upper-case table name -> definition

    def table_defs(self) -> dict[str, TableDef]:
        return self.tables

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

    def array_anchors(self) -> dict:
        """(sheet, row, col) of every array formula -> ((r1, c1, r2, c2) of its result range, dynamic).

        A dynamic array (Excel 365's spilling formula) sizes its range from its result; a legacy (Ctrl+Shift+
        Enter) array formula has a fixed range. Every other cell of the range holds a stored result only."""
        out = {}
        for sd in self.sheets:
            for (r, c), ci in sd.cells.items():
                if ci.kind == "f" and ci.formula_type == "array":
                    out[(sd.name, r, c)] = (array_bounds(ci.array_ref, r, c), (r, c) in sd.dynamic)
        return out


def array_bounds(ref: str | None, row: int, col: int) -> tuple[int, int, int, int]:
    """(r1, c1, r2, c2) of an array formula's ``ref`` (the anchor alone when it has none)."""
    from ..formulas.references import split_cell
    if not ref:
        return row, col, row, col
    a, _, b = ref.replace("$", "").partition(":")
    r1, c1 = split_cell(a)
    r2, c2 = split_cell(b) if b else (r1, c1)
    return r1, c1, r2, c2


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
            if declares_dtd(pkg.read(name)):
                raise UnsafeInputError(f"part {name} declares a DTD/entities; refusing to load",
                                       details={"part": name})


def _style_key(c) -> str:
    """Content hash of a cell's effective style (the content, not the index, is hashed, so keys compare across
    workbooks)."""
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


# --- single-pass openpyxl read ------------------------------------------------------------------
# openpyxl's own parser and binding are used unchanged; the only addition is that each formula cell's
# cached result (exactly what a separate data_only load would read) is captured in the same pass.
class _CachedValueParser(WorkSheetParser):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.cached: dict[tuple[int, int], tuple[object, str]] = {}
        self.dynamic: set[tuple[int, int]] = set()

    def parse_cell(self, element):
        cell = super().parse_cell(element)
        if cell["data_type"] == "f":
            if element.get("cm") is not None:          # cell metadata on a formula: Excel's dynamic array
                self.dynamic.add((cell["row"], cell["column"]))
            col = self.col_counter
            self.data_only = True
            try:
                cv = super().parse_cell(element)
            finally:
                self.data_only = False
                self.col_counter = col
            self.cached[(cell["row"], cell["column"])] = (cv["value"], cv["data_type"])
        return cell


class _CachedValueWorksheetReader(WorksheetReader):
    def __init__(self, ws, xml_source, shared_strings, data_only, rich_text):
        self.ws = ws
        self.parser = _CachedValueParser(xml_source, shared_strings, data_only, ws.parent.epoch,
                                         ws.parent._date_formats, ws.parent._timedelta_formats, rich_text)
        self.tables = []
        ws._ironxl_cached = self.parser.cached
        ws._ironxl_dynamic = self.parser.dynamic


class _ModelReader(_xl_excel.ExcelReader):
    pass


# openpyxl 3.1.5's read_worksheets, verbatim, resolved against a namespace in which WorksheetReader is the
# capturing reader (no module state is mutated, so concurrent loads stay independent).
_ModelReader.read_worksheets = types.FunctionType(
    _xl_excel.ExcelReader.read_worksheets.__code__,
    {**vars(_xl_excel), "WorksheetReader": _CachedValueWorksheetReader},
    "read_worksheets")


def _read_workbook(raw: bytes):
    reader = _ModelReader(io.BytesIO(raw), read_only=False, keep_vba=_xl_excel.KEEP_VBA, data_only=False, keep_links=True,
                          rich_text=False)
    reader.read()
    return reader.wb


def _style_attrs(cell, cache: dict) -> tuple:
    """Every CellInfo attribute that depends only on the cell's style, computed once per style array."""
    try:
        sid = tuple(cell._style)
    except Exception:
        sid = None
    hit = cache.get(sid) if sid is not None else None
    if hit is not None:
        return hit
    f = cell.font
    b = cell.border
    attrs = (cell.number_format or "General", _style_key(cell), bool(f and f.b), bool(f and f.i),
             float(f.sz) if f and f.sz else None,
             int(cell.alignment.indent or 0) if cell.alignment else 0, _color(cell.fill),
             b.top.style if b and b.top else None, b.bottom.style if b and b.bottom else None,
             bool(cell.protection.locked) if cell.protection else True)
    if sid is not None:
        cache[sid] = attrs
    return attrs


def load_model(pkg: SafePackage) -> WorkbookModel:
    with building():
        return _load_model(pkg)


def _load_model(pkg: SafePackage) -> WorkbookModel:
    scan_xml_safety(pkg)
    try:
        wb = _read_workbook(pkg.raw)
    except Exception as exc:
        raise InvalidInputError(f"{pkg.name}: workbook could not be read: {exc}") from exc
    date1904 = wb.epoch == openpyxl.utils.datetime.CALENDAR_MAC_1904
    sheets: list[SheetData] = []
    style_cache: dict = {}
    for idx, ws in enumerate(wb.worksheets + list(getattr(wb, "chartsheets", []))):
        is_chart = ws.__class__.__name__ == "Chartsheet"
        sd = SheetData(ws.title, wb.sheetnames.index(ws.title) if ws.title in wb.sheetnames else idx,
                       getattr(ws, "sheet_state", "visible"), is_chartsheet=is_chart)
        if is_chart:
            sheets.append(sd)
            continue
        cached_values = getattr(ws, "_ironxl_cached", {})
        dynamic = getattr(ws, "_ironxl_dynamic", set())
        sd.protected = bool(ws.protection.sheet)
        sd.merged = [str(r) for r in ws.merged_cells.ranges]
        cells = sd.cells
        max_row = max_col = 0
        for (r, c), cell in ws._cells.items():
            v = cell._value
            dtype = cell.data_type
            ci = CellInfo(r, c, "blank")
            if isinstance(v, ArrayFormula):
                ci.kind, ci.formula, ci.formula_type, ci.array_ref = "f", (v.text or "").lstrip("="), "array", v.ref
                if (r, c) in dynamic:
                    sd.dynamic.add((r, c))
            elif isinstance(v, DataTableFormula):
                ci.kind, ci.formula, ci.formula_type = "f", "", "dataTable"
            elif dtype == "f" and isinstance(v, str):
                ci.kind, ci.formula = "f", v[1:] if v.startswith("=") else v
            elif v is None:
                ci.kind = "blank"
            elif dtype == "b" or isinstance(v, bool):
                ci.kind, ci.value = "b", bool(v)
            elif dtype == "e":
                ci.kind, ci.value = "e", str(v)
            elif isinstance(v, (int, float)):
                ci.kind, ci.value = "n", v
            elif isinstance(v, (dt.datetime, dt.date, dt.time)):
                ci.kind, ci.value = "d", v
            else:
                ci.kind, ci.value = "s", str(v)
            if ci.kind == "f":
                cached, cdt = cached_values.get((r, c), (None, None))
                if isinstance(cached, (dt.datetime, dt.date)):
                    cached = to_serial(cached, date1904)
                if cdt == "e" and isinstance(cached, str):
                    cached = ExcelError(cached)
                ci.cached = cached
            ci.style = _style_attrs(cell, style_cache)
            ci.has_comment = cell.comment is not None
            hl = cell.hyperlink
            if hl is not None:
                ci.hyperlink = hl.target if hl.target else hl.location
            cells[(r, c)] = ci
            if r > max_row:
                max_row = r
            if c > max_col:
                max_col = c
        sd.max_row, sd.max_col = max_row, max_col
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
    model = WorkbookModel(sheets, names, date1904)
    model.tables = {t.displayName.upper(): _table_def(ws.title, t) for ws in wb.worksheets for t in ws.tables.values()
                    if t.displayName and t.ref}
    _dispose(wb)
    _add_referenced_blanks(model)
    return model


def _table_def(sheet: str, t) -> TableDef:
    a, _, b = t.ref.replace("$", "").partition(":")
    (r1, c1), (r2, c2) = split_cell(a), split_cell(b or a)
    return TableDef(t.displayName, sheet, r1, c1, r2, c2, 1 if t.headerRowCount is None else int(t.headerRowCount),
                    int(t.totalsRowCount or 0), tuple(c.name for c in t.tableColumns))


def _dispose(wb) -> None:
    """Free openpyxl's cell objects now. Cells and worksheets reference each other, so without this the whole
    workbook graph (a million cells at scale) lingers until the next full garbage collection."""
    for ws in wb.worksheets:
        cells = getattr(ws, "_cells", None)
        if cells is not None:
            cells.clear()
        if hasattr(ws, "_ironxl_cached"):
            ws._ironxl_cached = {}
            ws._ironxl_dynamic = set()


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


__all__ = ["CellInfo", "SheetData", "WorkbookModel", "load_model", "to_serial", "parse_ref"]
