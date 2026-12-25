"""The single-pass reader must produce exactly the model the original two-load reader produced.

The oracle below is the previous ``load_model`` implementation (two full openpyxl loads: formulas, then
cached values). Every CellInfo field, every sheet attribute and the order of cells must match.
"""
from __future__ import annotations

import datetime as dt
import io
import random
import re
import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

from ironxl.adapters.package import SafePackage
from ironxl.formulas.evaluator import ExcelError
from ironxl.inventory import cells as C
from tests.fixtures import generator as G

ROOT = Path(__file__).resolve().parents[1]


def _oracle(raw: bytes) -> C.WorkbookModel:
    wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=False, keep_links=True, rich_text=False)
    wbv = openpyxl.load_workbook(io.BytesIO(raw), data_only=True, keep_links=True, rich_text=False)
    sheets = []
    for idx, ws in enumerate(wb.worksheets + list(getattr(wb, "chartsheets", []))):
        is_chart = ws.__class__.__name__ == "Chartsheet"
        sd = C.SheetData(ws.title, wb.sheetnames.index(ws.title) if ws.title in wb.sheetnames else idx,
                         getattr(ws, "sheet_state", "visible"), is_chartsheet=is_chart)
        if is_chart:
            sheets.append(sd)
            continue
        wsv = wbv[ws.title]
        sd.protected = bool(ws.protection.sheet)
        sd.merged = [str(r) for r in ws.merged_cells.ranges]
        for (r, c), cell in ws._cells.items():
            v = cell.value
            ci = C.CellInfo(r, c, "blank")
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
                    cached = C.to_serial(cached, wb.epoch == openpyxl.utils.datetime.CALENDAR_MAC_1904)
                if cv is not None and cv.data_type == "e" and isinstance(cached, str):
                    cached = ExcelError(cached)
                ci.cached = cached
            ci.number_format = cell.number_format or "General"
            ci.style_key = C._style_key(cell)
            f = cell.font
            ci.bold = bool(f and f.b)
            ci.italic = bool(f and f.i)
            ci.font_size = float(f.sz) if f and f.sz else None
            ci.indent = int(cell.alignment.indent or 0) if cell.alignment else 0
            ci.fill = C._color(cell.fill)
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
    names = {}
    for n, dn in wb.defined_names.items():
        names[(n.lower(), None)] = dn.attr_text
    for ws in wb.worksheets:
        for n, dn in ws.defined_names.items():
            names[(n.lower(), ws.title)] = dn.attr_text
    model = C.WorkbookModel(sheets, names, wb.epoch == openpyxl.utils.datetime.CALENDAR_MAC_1904)
    C._add_referenced_blanks(model)
    return model


def _norm(v):
    # ExcelError compares by identity in some versions; compare by type and text
    return ("#ERR", str(v)) if isinstance(v, ExcelError) else (type(v).__name__, v)


def _assert_same(raw: bytes) -> None:
    new = C.load_model(SafePackage(raw, name="w.xlsx"))
    old = _oracle(raw)
    assert new.names == old.names and new.date1904 == old.date1904
    assert [s.name for s in new.sheets] == [s.name for s in old.sheets]
    for a, b in zip(new.sheets, old.sheets):
        for f in ("index", "state", "merged", "row_dims", "col_dims", "protected", "data_validations",
                  "conditional_formats", "tables", "max_row", "max_col", "is_chartsheet", "autofilter"):
            assert getattr(a, f) == getattr(b, f), (a.name, f)
        assert list(a.cells) == list(b.cells), (a.name, "cell order")
        for k, ca in a.cells.items():
            cb = b.cells[k]
            for f in tuple(C.CellInfo.__dataclass_fields__) + C.STYLE_ATTRS:   # each style attribute too
                va, vb = getattr(ca, f), getattr(cb, f)
                assert _norm(va) == _norm(vb), (a.name, k, f, va, vb)


def _edge_workbook(epoch1904: bool = False) -> bytes:
    wb = openpyxl.Workbook()
    if epoch1904:
        wb.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904
    ws = wb.active
    ws.title = "Edge"
    ws["A1"] = "Title"
    ws["A1"].font = Font(b=True, sz=14)
    ws["A1"].border = Border(top=Side(style="thick"), bottom=Side(style="double"), left=Side(style="thin"))
    ws["B1"] = "inside merge"          # discarded by the merge, in both readers
    ws.merge_cells("A1:C2")
    ws["A4"] = dt.datetime(2026, 3, 31, 12, 30)
    ws["B4"] = dt.date(2026, 1, 1)
    ws["C4"] = dt.time(6, 0)
    ws["D4"] = dt.timedelta(hours=30)
    ws["D4"].number_format = "[h]:mm"
    ws["A5"] = True
    ws["B5"] = "#N/A"
    ws["B5"].data_type = "e"
    ws["C5"] = 3
    ws["D5"] = 2.5
    ws["E5"] = "=not a formula?"       # text that starts with = but is stored as a string
    ws["E5"].data_type = "s"
    for r in range(6, 12):
        ws.cell(r, 1, r * 1.5)
        ws.cell(r, 2, f"=A{r}*2")
        ws.cell(r, 2).fill = PatternFill("solid", fgColor="FFFF00")
        ws.cell(r, 2).alignment = Alignment(indent=2)
        ws.cell(r, 2).protection = Protection(locked=False)
    ws["C6"] = ArrayFormula("C6:C8", "=A6:A8*3")
    ws["D6"] = "=SUM(B6:B11)"
    ws["D7"] = '=IF(A6>1,"big","small")'
    ws["D8"] = "=1/0"
    ws["D9"] = "=A5"
    ws["D10"] = "=DATE(2026,1,1)"
    ws["D10"].number_format = "yyyy-mm-dd"
    ws["D11"] = "=Z99+1"               # references an unmaterialised cell
    ws["F1"] = "link"
    ws["F1"].hyperlink = "https://example.invalid/x"
    ws["F2"].hyperlink = "#Edge!A1"     # hyperlink on an otherwise empty cell
    ws["F3"] = "noted"
    ws["F3"].comment = Comment("a note", "me")
    ws["G20"].comment = Comment("note on an empty cell", "me")
    ws.row_dimensions[7].hidden = True
    ws.row_dimensions[8].height = 30
    ws.column_dimensions["B"].width = 18
    ws.auto_filter.ref = "A5:D11"
    ws.protection.sheet = True
    from openpyxl.workbook.defined_name import DefinedName
    wb.defined_names["Inputs"] = DefinedName("Inputs", attr_text="Edge!$A$6:$A$11")
    s2 = wb.create_sheet("Second sheet")
    s2["A1"] = "='Edge'!D6+1"
    s2.sheet_state = "hidden"
    buf = io.BytesIO()
    wb.save(buf)
    return _with_cached_values(buf.getvalue())


def _with_cached_values(raw: bytes) -> bytes:
    """openpyxl writes no cached results; add typed ones (number, string, error, bool) so the cached-value path
    is exercised, and drop r= attributes on some rows/cells so positional counting is exercised too."""
    zin = zipfile.ZipFile(io.BytesIO(raw))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename.startswith("xl/worksheets/sheet"):
                text = data.decode("utf-8")
                kinds = iter([("n", "42.5"), ("str", "big"), ("e", "#DIV/0!"), ("b", "1"), ("n", "46023")] * 50)

                def add(m):
                    t, v = next(kinds)
                    tag = m.group(1)
                    tag = re.sub(r'\st="[^"]*"', "", tag)
                    attr = "" if t == "n" else f' t="{t}"'
                    return f"{tag[:-1]}{attr}>{m.group(2)}<v>{v}</v></c>"

                text = re.sub(r"(<c [^>]*>)(<f>[^<]*</f>)(?:<v>[^<]*</v>|<v/>)?</c>", add, text)
                # positional cells: strip r= from the cells of row 10 (columns are then counted)
                text = re.sub(r'(<row r="10"[^>]*>)(.*?)(</row>)',
                              lambda m: m.group(1) + re.sub(r'<c r="[A-Z]+10"', "<c", m.group(2)) + m.group(3),
                              text, flags=re.S)
                data = text.encode("utf-8")
            zout.writestr(info, data)
    return out.getvalue()


def _random_workbook(seed: int) -> bytes:
    rnd = random.Random(seed)
    wb = openpyxl.Workbook()
    fonts = [Font(), Font(b=True), Font(i=True, sz=9), Font(b=True, i=True, sz=12)]
    fills = [PatternFill(), PatternFill("solid", fgColor="DDEEFF"), PatternFill("solid", fgColor="FFC7CE")]
    borders = [Border(), Border(top=Side(style="thin")), Border(bottom=Side(style="double"))]
    fmts = ["General", "0.00", "#,##0", "0%", "yyyy-mm-dd", "@"]
    for si in range(rnd.randint(1, 3)):
        ws = wb.active if si == 0 else wb.create_sheet(f"S{si}")
        for _ in range(rnd.randint(20, 120)):
            r, c = rnd.randint(1, 40), rnd.randint(1, 8)
            k = rnd.random()
            if k < 0.3:
                v = rnd.choice([rnd.randint(-999, 999), round(rnd.uniform(-1e6, 1e6), 4)])
            elif k < 0.5:
                v = rnd.choice(["Revenue", "Cost of sales", "Total", "  spaced ", "Ünïcode", ""])
            elif k < 0.75:
                rr, cc = rnd.randint(1, 40), rnd.randint(1, 8)
                v = rnd.choice([f"={openpyxl.utils.get_column_letter(cc)}{rr}*2",
                                f"=SUM({openpyxl.utils.get_column_letter(cc)}1:{openpyxl.utils.get_column_letter(cc)}{rr})",
                                "=1+1", '="a"&"b"'])
            elif k < 0.85:
                v = rnd.choice([True, False])
            else:
                v = None
            cell = ws.cell(r, c, v)
            cell.font = rnd.choice(fonts)
            cell.fill = rnd.choice(fills)
            cell.border = rnd.choice(borders)
            cell.number_format = rnd.choice(fmts)
        if rnd.random() < 0.5:
            ws.merge_cells(start_row=41, start_column=1, end_row=42, end_column=rnd.randint(2, 4))
        for r in rnd.sample(range(1, 41), 3):
            ws.row_dimensions[r].hidden = rnd.random() < 0.5
    buf = io.BytesIO()
    wb.save(buf)
    return _with_cached_values(buf.getvalue())


def test_edge_workbook_identical():
    _assert_same(_edge_workbook())


def test_edge_workbook_1904_identical():
    _assert_same(_edge_workbook(epoch1904=True))


@pytest.mark.parametrize("seed", range(12))
def test_random_workbooks_identical(seed):
    _assert_same(_random_workbook(seed))


def test_fixture_and_example_workbooks_identical(tmp_path):
    paths = [G.annual_report(tmp_path / "ar.xlsx"), G.flat_table(tmp_path / "flat.xlsx"),
             G.side_by_side(tmp_path / "sbs.xlsx"), G.side_by_side(tmp_path / "sbs2.xlsx", side_below=True)]
    paths += sorted((ROOT / "examples" / "annual_report").glob("*.xlsx"))
    for p in paths:
        _assert_same(Path(p).read_bytes())


def test_edge_workbook_exercises_the_cached_paths():
    """Guard against the equivalence test going vacuous: the edge workbook really has typed cached results."""
    m = C.load_model(SafePackage(_edge_workbook(), name="w.xlsx"))
    cached = [ci.cached for _, _, _, ci in m.formula_cells()]
    assert any(isinstance(v, ExcelError) for v in cached)
    assert any(isinstance(v, str) and not isinstance(v, ExcelError) for v in cached)
    assert any(isinstance(v, bool) for v in cached)
    assert any(isinstance(v, float) for v in cached)
    edge = m.by_name["Edge"]
    assert edge.cells[(1, 2)].kind == "blank"          # merged away in both readers
    assert edge.cells[(2, 6)].hyperlink                # hyperlink-only cell present
    assert edge.cells[(20, 7)].has_comment


def _sheet_features_oracle(pkg, part):
    """The previous implementation (QName for every element), kept as the oracle."""
    import io as _io
    from collections import Counter
    from lxml import etree
    from ironxl.inventory.package import _SHEET_ELEMENTS
    counts, kinds = Counter(), Counter()
    for _ev, el in etree.iterparse(_io.BytesIO(pkg.read(part)), events=("end",), resolve_entities=False,
                                   no_network=True, huge_tree=False):
        q = etree.QName(el)
        name = q.localname
        if name == "f":
            kinds[el.get("t", "normal")] += 1
            if el.get("cm") is not None:
                counts["dynamic_array_formulas"] += 1
        elif name in ("c", "row"):
            el.clear(keep_tail=True)
            continue
        key = name
        if q.namespace and "x14" in (q.namespace or "") and name in ("conditionalFormatting", "dataValidation"):
            key = "x14:" + name
        feat = _SHEET_ELEMENTS.get(key)
        if feat:
            counts[feat] += 1
    for k, feat in (("shared", "shared_formulas"), ("array", "array_formulas"), ("dataTable", "data_table_formulas")):
        if kinds.get(k):
            counts[feat] += kinds[k]
    return dict(counts)


def test_sheet_feature_counts_match_the_previous_scanner(tmp_path):
    from ironxl.inventory.package import _sheet_features
    paths = [G.annual_report(tmp_path / "ar.xlsx"), G.flat_table(tmp_path / "flat.xlsx"),
             G.side_by_side(tmp_path / "sbs.xlsx"), G.side_by_side(tmp_path / "sbs2.xlsx", side_below=True)]
    paths += sorted((ROOT / "examples" / "annual_report").glob("*.xlsx"))
    raws = [Path(p).read_bytes() for p in paths]
    raws += [_edge_workbook(), _edge_workbook(True)] + [_random_workbook(seed) for seed in range(12)]
    seen, kinds = 0, set()
    for i, raw in enumerate(raws):
        name = f"w{i}.xlsx"
        pkg = SafePackage(raw, name=name)
        for part in pkg.infos:
            if part.startswith("xl/worksheets/sheet") and part.endswith(".xml"):
                got = _sheet_features(pkg, part)
                assert got == _sheet_features_oracle(pkg, part), (name, part)
                kinds.update(k for k, v in got.items() if v)
                seen += 1
    assert seen > 10
    assert {"merged_cells", "array_formulas", "hyperlinks"} <= kinds     # the comparison covered real features


def test_style_attributes_read_and_write_like_fields():
    a, b = C.CellInfo(1, 1, "n"), C.CellInfo(2, 1, "n")
    assert (a.number_format, a.style_key, a.bold, a.locked, a.font_size, a.indent) == ("General", "", False, True,
                                                                                       None, 0)
    a.bold = True
    a.fill = "FFFF0000"
    assert a.bold and a.fill == "FFFF0000" and not b.bold and b.fill is None   # no sharing through the default
    assert a != b and C.CellInfo(1, 1, "n") != a
    b.style = a.style
    b.row = 1
    assert a == b
