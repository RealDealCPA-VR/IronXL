"""The patch writer refuses (or does correctly) what would otherwise give a wrong or repaired workbook."""
import io
import re
import zipfile
from decimal import Decimal

import pytest
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.table import Table, TableFormula

from ironxl.adapters.package import SafePackage, parse_xml
from ironxl.errors import UnsafeInputError, UnsupportedOperationError
from ironxl.formulas.evaluator import Evaluator, Unverifiable
from ironxl.formulas.translate import Extension
from ironxl.inventory.cells import scan_xml_safety
from ironxl.inventory.package import inventory_package
from ironxl.writer.ooxml import PatchedSource, Patcher

SHEET1 = "xl/worksheets/sheet1.xml"


def _bytes(wb) -> bytes:
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def _patch(raw: bytes, edits: dict, extra: dict | None = None) -> bytes:
    """Apply ``{part: fn(text) -> text}`` to a package and add ``extra`` parts."""
    zin, out = zipfile.ZipFile(io.BytesIO(raw)), io.BytesIO()
    with zipfile.ZipFile(out, "w") as z:
        for i in zin.infolist():
            d = zin.read(i.filename)
            if i.filename in edits:
                d = edits[i.filename](d.decode()).encode()
            z.writestr(i, d)
        for k, v in (extra or {}).items():
            z.writestr(k, v)
    return out.getvalue()


def _add_part(raw: bytes, name: str, content: str, ctype: str, rel_owner: str, rel_type: str, target: str) -> bytes:
    rels = rel_owner.rsplit("/", 1)
    rels = f"{rels[0]}/_rels/{rels[1]}.rels"
    return _patch(raw, {
        "[Content_Types].xml": lambda x: x.replace("</Types>", f'<Override PartName="/{name}" ContentType="{ctype}"/>'
                                                              "</Types>"),
        rels: lambda x: x.replace("</Relationships>", f'<Relationship Id="rIdX" Type="{rel_type}" Target="{target}"/>'
                                                      "</Relationships>")}, {name: content})


def _part(raw: bytes, name: str) -> str:
    return zipfile.ZipFile(io.BytesIO(raw)).read(name).decode()


def _cell(raw: bytes, ref: str, part: str = SHEET1) -> str:
    return re.search(rf'<c r="{ref}"(?:[^>]*/>|[^>]*>.*?</c>)', _part(raw, part)).group(0)


def _numbers(n=10, title="D"):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    for r in range(1, n + 1):
        ws.cell(r, 1, r)
    return wb, ws


def test_threaded_comments_are_detected_and_block_row_edits():
    wb, ws = _numbers()
    ws["A5"].comment = Comment("[Threaded comment] hi", "me")
    tc = ('<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
          '<threadedComment ref="A5" dT="2024-01-01T00:00:00.00" personId="{0}" id="{1}"><text>hi</text>'
          '</threadedComment></ThreadedComments>')
    raw = _add_part(_bytes(wb), "xl/threadedComments/threadedComment1.xml", tc,
                    "application/vnd.ms-excel.threadedcomments+xml", SHEET1,
                    "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment",
                    "../threadedComments/threadedComment1.xml")
    inv = inventory_package(SafePackage(raw))
    assert inv.feature_parts["threaded_comments"] == ["xl/threadedComments/threadedComment1.xml"]
    with pytest.raises(UnsupportedOperationError, match="threaded"):
        Patcher(raw).insert_rows("D", 2, 1, None)


def _shared():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    for r in range(1, 5):
        ws.cell(r, 1, r)
        ws.cell(r, 2, f"=A{r}*2")

    def share(x):
        x = re.sub(r'<c r="B1"([^>]*)><f>A1\*2</f>(<v>[^<]*</v>|<v\s*/>)?',
                   r'<c r="B1"\1><f t="shared" ref="B1:B4" si="0">A1*2</f><v>2</v>', x)
        for r in (2, 3, 4):
            x = re.sub(rf'<c r="B{r}"([^>]*)><f>A{r}\*2</f>(<v>[^<]*</v>|<v\s*/>)?',
                       rf'<c r="B{r}"\1><f t="shared" si="0"/><v>{2 * r}</v>', x)
        return x
    raw = _patch(_bytes(wb), {SHEET1: share})
    assert 'si="0"/>' in _part(raw, SHEET1)
    return raw


def test_shared_formula_children_are_recomputed():
    p = Patcher(_shared())
    p.set_value("S", 3, 1, 100, "number")
    p.refresh_caches()
    out = p.save_bytes()
    assert re.search(r"<v>200</v>", _cell(out, "B3"))
    assert '<f t="shared" si="0"/><v>200</v>' in _cell(out, "B3")     # the group is left shared


def test_overwriting_a_shared_master_keeps_its_group_valid():
    p = Patcher(_shared())
    p.set_value("S", 1, 2, 5, "number")
    x = _part(p.save_bytes(), SHEET1)
    assert 't="shared"' not in x and "<f>A4*2</f>" in x


def test_an_unrelated_edit_leaves_shared_formulas_alone():
    p = Patcher(_shared())
    p.set_value("S", 20, 5, 1, "number")
    assert 't="shared"' in _part(p.save_bytes(), SHEET1)


def test_phonetic_runs_are_not_string_text():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"], ws["B1"], ws["C1"] = "Tokyo", "=LEN(A1)", 1
    sst = ('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">'
           '<si><t>Tokyo</t><rPh sb="0" eb="2"><t>TOUKYOU</t></rPh></si></sst>')
    raw = _patch(_bytes(wb), {SHEET1: lambda x: re.sub(r'<c r="A1" t="inlineStr"><is><t>Tokyo</t></is></c>',
                                                       '<c r="A1" t="s"><v>0</v></c>', x)})
    raw = _add_part(raw, "xl/sharedStrings.xml", sst,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml", "xl/workbook.xml",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
                    "sharedStrings.xml")
    p = Patcher(raw)
    assert p.sst == ["Tokyo"]
    assert Evaluator(PatchedSource(p)).value("S", 1, 2) == 5


def test_legacy_note_shape_follows_repeated_inserts():
    wb, ws = _numbers()
    ws["A5"].comment = Comment("note", "me")
    raw = _bytes(wb)
    vml = next(n for n in zipfile.ZipFile(io.BytesIO(raw)).namelist() if n.endswith(".vml"))
    p = Patcher(raw)
    p.insert_rows("D", 2, 1, None)
    p.insert_rows("D", 2, 1, None)
    assert re.findall(r"Row>(\d+)<", _part(p.save_bytes(), vml)) == ["6"]      # 0-based: A7


def test_hyperlink_targets_follow_inserted_rows():
    wb, ws = _numbers()
    ws["B1"] = "go"
    ws["B1"].hyperlink = Hyperlink(ref="B1", location="A10")
    idx = wb.create_sheet("Idx")
    idx["A1"] = "go"
    idx["A1"].hyperlink = Hyperlink(ref="A1", location="D!A10")
    p = Patcher(_bytes(wb))
    p.insert_rows("D", 3, 2, None)
    out = p.save_bytes()
    assert 'location="A12"' in _part(out, SHEET1) and 'location="D!A12"' in _part(out, "xl/worksheets/sheet2.xml")
    p = Patcher(_bytes(wb))
    with pytest.raises(UnsupportedOperationError, match="hyperlink"):
        p.delete_rows("D", 10, 1)
    ws["B1"].hyperlink = Hyperlink(ref="B1", location="'Bad sheet!A1")
    with pytest.raises(UnsupportedOperationError, match="hyperlink"):
        Patcher(_bytes(wb)).insert_rows("D", 3, 1, None)


def test_drawing_wholly_in_deleted_rows_is_refused():
    wb, ws = _numbers(20)
    ch = BarChart()
    ch.add_data(Reference(ws, min_col=1, min_row=1, max_row=3))
    ch.anchor = TwoCellAnchor(_from=AnchorMarker(col=2, row=5), to=AnchorMarker(col=5, row=6))
    ws.add_chart(ch)
    with pytest.raises(UnsupportedOperationError, match="drawing"):
        Patcher(_bytes(wb)).delete_rows("D", 5, 3)


def _table():
    wb = Workbook()
    ws = wb.active
    ws.title = "T"
    ws.append(["H1", "H2"])
    for r in range(2, 5):
        ws.append([r, f"=A{r}+$F$1"])
    ws["F1"] = 100
    t = Table(displayName="Tb", ref="A1:B4")
    t._initialise_columns()
    t.tableColumns[0].name, t.tableColumns[1].name = "H1", "H2"
    t.tableColumns[1].calculatedColumnFormula = TableFormula(attr_text="A2+$F$1")
    ws.add_table(t)
    return _bytes(wb)


@pytest.mark.parametrize("at,count", [(1, 1), (2, 3)])
def test_deleting_table_header_or_all_data_rows_is_refused(at, count):
    with pytest.raises(UnsupportedOperationError, match="table Tb"):
        Patcher(_table()).delete_rows("T", at, count)


@pytest.mark.parametrize("edit,want", [(("insert_rows", 1, 2, None), "A4+$F$3"),     # table moved down
                                       (("insert_rows", 2, 1, None), "A2+$F$1"),     # new first data row
                                       (("delete_rows", 2, 1), "A2+$F$1")])          # first data row deleted
def test_calculated_column_formula_stays_on_the_first_data_row(edit, want):
    raw = _table()
    assert "<t>H1</t>" in _cell(raw, "A1") and "<f>A2+$F$1</f>" in _cell(raw, "B2")      # header on row 1
    p = Patcher(raw)
    getattr(p, edit[0])("T", *edit[1:])
    out = _part(p.save_bytes(), "xl/tables/table1.xml")
    assert f"<calculatedColumnFormula>{want}</calculatedColumnFormula>" in out


def _array():
    wb, ws = _numbers(3, "S")
    ws["B1"] = ArrayFormula("B1:B3", "=A1:A3*10")
    raw = _bytes(wb)
    return _patch(raw, {SHEET1: lambda x: x.replace('<c r="B2"/>', "").replace('<c r="B3"/>', "")})


@pytest.mark.parametrize("row", [1, 2])
def test_writing_into_an_array_formula_is_refused(row):
    p = Patcher(_array())
    with pytest.raises(UnsupportedOperationError, match="array"):
        p.set_value("S", row, 2, 99, "number")


def test_calc_chain_dropped_after_a_formula_is_replaced():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"], ws["B1"] = 1, "=A1+1"
    cc = ('<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B1" i="1"/>'
          '</calcChain>')
    raw = _add_part(_bytes(wb), "xl/calcChain.xml", cc,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml", "xl/workbook.xml",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain", "calcChain.xml")
    p = Patcher(raw)
    p.set_value("S", 1, 2, 7, "number")
    out = p.save_bytes()
    assert "xl/calcChain.xml" not in zipfile.ZipFile(io.BytesIO(out)).namelist()
    assert "calcChain" not in _part(out, "[Content_Types].xml") + _part(out, "xl/_rels/workbook.xml.rels")


def test_merge_shrunk_to_one_cell_is_dropped():
    wb, ws = _numbers()
    ws.merge_cells("D5:D6")
    p = Patcher(_bytes(wb))
    p.delete_rows("D", 6, 1)
    assert "mergeCell" not in _part(p.save_bytes(), SHEET1)


def test_text_spelled_like_an_escape_is_refused_and_not_evaluated():
    wb, ws = _numbers(1, "S")
    ws["B1"], ws["C1"] = "_x0041_", "=LEN(B1)"
    raw = _bytes(wb)
    with pytest.raises(UnsupportedOperationError, match="cannot be stored exactly"):
        Patcher(raw).set_value("S", 1, 4, "_x0041_", "text")
    with pytest.raises(Unverifiable):
        Evaluator(PatchedSource(Patcher(raw))).value("S", 1, 3)


@pytest.mark.parametrize("v", [float("nan"), float("inf"), Decimal("NaN"), Decimal("-Infinity"), Decimal("1e400"),
                               10 ** 400])
def test_numbers_excel_cannot_store_are_refused(v):
    wb, _ = _numbers(1, "S")
    with pytest.raises(UnsupportedOperationError, match="cannot be stored"):
        Patcher(_bytes(wb)).set_value("S", 1, 3, v, "number")


def test_x14_conditional_formats_are_detected():
    wb, _ = _numbers(1, "S")
    x14 = ('<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" '
           'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings>'
           '<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
           '<x14:cfRule type="dataBar" id="{0}"><x14:dataBar><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>'
           '</x14:dataBar></x14:cfRule><xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting>'
           '</x14:conditionalFormattings></ext></extLst>')
    raw = _patch(_bytes(wb), {SHEET1: lambda x: x.replace("</worksheet>", x14 + "</worksheet>")})
    assert inventory_package(SafePackage(raw)).sheet_features["S"] == {"x14_conditional_formats": 1}


@pytest.mark.parametrize("old,new", [('<c r="A1"', "<c"), ('<row r="1"', "<row")])
def test_rows_or_cells_without_a_reference_are_refused(old, new):
    wb, _ = _numbers(2, "S")
    raw = _patch(_bytes(wb), {SHEET1: lambda x: x.replace(old, new)})
    with pytest.raises(UnsupportedOperationError, match="without a cell reference"):
        Patcher(raw).set_value("S", 1, 3, 5, "number")


def test_iso_date_cells_are_not_evaluated():
    wb, ws = _numbers(1, "S")
    ws["B1"] = "=A1+1"
    raw = _patch(_bytes(wb), {SHEET1: lambda x: re.sub(r'<c r="A1"[^>]*><v>1</v></c>',
                                                       '<c r="A1" t="d"><v>2024-01-02T00:00:00</v></c>', x)})
    p = Patcher(raw)
    p.set_value("S", 1, 3, 6, "number")
    assert p.refresh_caches(extra_dirty={("S", 1, 2)})["unverifiable"] == 1


def test_doctype_found_whatever_the_encoding_or_preamble():
    doc = '<?xml version="1.0" encoding="UTF-16"?><!DOCTYPE r [<!ENTITY e "boom">]><r>&e;</r>'.encode("utf-16")
    with pytest.raises(UnsafeInputError):
        parse_xml(doc)
    ents = '<!ENTITY a0 "xx">' + "".join(f'<!ENTITY a{i} "{f"&a{i - 1};" * 10}">' for i in range(1, 10))
    for bad in (f"<!DOCTYPE r [{ents}]><r>&a9;</r>", '<!DOCTYPE r [<!ENTITY e "x" >< ]><r/>'):
        with pytest.raises(UnsafeInputError):            # an entity bomb or a broken DTD, not just malformed
            parse_xml(bad.encode())
    wb, _ = _numbers(1, "S")
    late = b"<!--" + b"x" * 70000 + b'--><!DOCTYPE r [<!ENTITY e "boom">]><r>&e;</r>'
    raw = _patch(_bytes(wb), {}, {"customXml/item9.xml": late})
    with pytest.raises(UnsafeInputError):
        scan_xml_safety(SafePackage(raw))


def test_used_range_covers_values_written_outside_it():
    wb = Workbook()
    wb.active["A1"] = 1
    buf = io.BytesIO()
    wb.save(buf)
    p = Patcher(buf.getvalue(), name="d.xlsx")
    p.set_value("Sheet", 7, 3, 5, "number")
    xml = zipfile.ZipFile(io.BytesIO(p.save_bytes())).read("xl/worksheets/sheet1.xml").decode()
    assert '<dimension ref="A1:C7"/>' in xml


def _rules():
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    for r in range(1, 12):
        ws.cell(r, 1, r)
        ws.cell(r, 2, r)
    ws.conditional_formatting.add("A2:A10", FormulaRule(formula=["A2>5"]))
    dv = DataValidation(type="custom", formula1="B2>0")
    dv.add("B2:B10")
    ws.add_data_validation(dv)
    return wb, ws


@pytest.mark.parametrize("edit,cf,dv", [(("delete_rows", 2, 1), ("A2:A9", "A2>5"), ("B2:B9", "B2&gt;0")),
                                        (("insert_rows", 1, 2, None), ("A4:A12", "A4>5"), ("B4:B12", "B4&gt;0"))])
def test_rule_formulas_stay_relative_to_the_first_cell(edit, cf, dv):
    p = Patcher(_bytes(_rules()[0]))
    getattr(p, edit[0])("S", *edit[1:])
    x = _part(p.save_bytes(), SHEET1)
    assert f'sqref="{cf[0]}"><cfRule type="expression" priority="1"><formula>{cf[1].replace(">", "&gt;")}' in x
    assert f'sqref="{dv[0]}"' in x and f"<formula1>{dv[1]}</formula1>" in x


def test_filters_and_ignored_errors_on_wholly_deleted_rows():
    wb, ws = _numbers()
    ws.auto_filter.ref = "D5:E6"
    with pytest.raises(UnsupportedOperationError, match="autoFilter"):
        Patcher(_bytes(wb)).delete_rows("D", 5, 2)
    wb, _ = _numbers()
    raw = _patch(_bytes(wb), {SHEET1: lambda x: x.replace(
        "</worksheet>", '<ignoredErrors><ignoredError sqref="A5" numberStoredAsText="1"/></ignoredErrors></worksheet>')})
    p = Patcher(raw)
    p.delete_rows("D", 5, 1)
    assert "ignoredError" not in _part(p.save_bytes(), SHEET1)      # Excel forgets it with its cells


def test_row_edits_on_a_sheet_with_a_pivot_table_are_refused():
    wb, _ = _numbers()
    pt = ('<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="P" '
          'cacheId="1"><location ref="A20:B25" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>'
          '</pivotTableDefinition>')
    raw = _patch(_bytes(wb), {}, {"xl/pivotTables/pivotTable1.xml": pt, "xl/worksheets/_rels/sheet1.xml.rels": (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" '
        'Target="../pivotTables/pivotTable1.xml"/></Relationships>')})
    with pytest.raises(UnsupportedOperationError, match="pivot"):
        Patcher(raw).insert_rows("D", 5, 1, None)


def test_table_sort_state_follows_row_edits():
    from openpyxl.worksheet.filters import SortCondition, SortState
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws.append(["h1", "h2"])
    for r in range(2, 12):
        ws.append([r, r * 2])
    t = Table(displayName="T1", ref="A1:B11")
    t.sortState = SortState(ref="A2:B11", sortCondition=[SortCondition(ref="A2:A11")])
    ws.add_table(t)
    p = Patcher(_bytes(wb))
    p.insert_rows("S", 5, 3, None)
    x = _part(p.save_bytes(), "xl/tables/table1.xml")
    assert '<sortState ref="A2:B14">' in x and '<sortCondition ref="A2:A14"/>' in x


def _drawing(edit_as):
    wb, ws = _numbers(20)
    ch = BarChart()
    ch.add_data(Reference(ws, min_col=1, min_row=1, max_row=3))
    ws.add_chart(ch, "D3")
    two = (f'<twoCellAnchor{edit_as}><from><col>3</col><colOff>0</colOff><row>4</row><rowOff>0</rowOff></from>'
           '<to><col>8</col><colOff>0</colOff><row>9</row><rowOff>0</rowOff></to>')

    def rewrite(x):
        x = re.sub(r"<oneCellAnchor>.*?<ext [^>]*/>", two, x, flags=re.S).replace("</oneCellAnchor>", "</twoCellAnchor>")
        body = re.search(r"<twoCellAnchor.*</twoCellAnchor>", x, re.S).group(0)
        return x.replace(body, '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-'
                               f'compatibility/2006"><mc:Choice Requires="cx1">{body}</mc:Choice>'
                               '</mc:AlternateContent>')
    return _patch(_bytes(wb), {"xl/drawings/drawing1.xml": rewrite})


def _anchor_rows(raw):
    return re.findall(r"<row>(\d+)</row>", _part(raw, "xl/drawings/drawing1.xml"))


def test_wrapped_anchor_moves_and_one_cell_anchor_is_not_sized():
    p = Patcher(_drawing(""))
    p.insert_rows("D", 7, 2, None)                     # inside the object: it grows
    assert _anchor_rows(p.save_bytes()) == ["4", "11"]
    p = Patcher(_drawing(' editAs="oneCell"'))
    p.insert_rows("D", 2, 2, None)                     # above it: both ends move alike
    assert _anchor_rows(p.save_bytes()) == ["6", "11"]
    with pytest.raises(UnsupportedOperationError, match="without sizing"):
        Patcher(_drawing(' editAs="oneCell"')).insert_rows("D", 7, 2, None)


def test_chartex_series_references_follow_row_edits():
    wb, _ = _numbers()
    cx = ('<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData>'
          '<cx:data id="0"><cx:numDim type="val"><cx:f>D!$A$2:$A$10</cx:f></cx:numDim></cx:data></cx:chartData>'
          '</cx:chartSpace>')
    raw = _patch(_bytes(wb), {"[Content_Types].xml": lambda x: x.replace(
        "</Types>", '<Override PartName="/xl/charts/chartEx1.xml" ContentType="application/vnd.ms-office.chartex+xml"/>'
                    "</Types>")}, {"xl/charts/chartEx1.xml": cx})
    p = Patcher(raw)
    p.insert_rows("D", 1, 2, None)
    assert "<cx:f>D!$A$4:$A$12</cx:f>" in _part(p.save_bytes(), "xl/charts/chartEx1.xml")


@pytest.mark.parametrize("at,count", [(2, 1), (1, 1), (3, 2)])
def test_deleting_part_of_an_array_formula_is_refused(at, count):
    with pytest.raises(UnsupportedOperationError, match="split array"):
        Patcher(_array()).delete_rows("S", at, count)
    p = Patcher(_array())
    p.delete_rows("S", 1, 3)                         # the whole array goes with its rows
    assert 't="array"' not in _part(p.save_bytes(), SHEET1)


def test_extension_rules_elsewhere_that_reach_the_edit_are_refused():
    wb, _ = _numbers()
    wb.create_sheet("S2")["A1"] = "x"
    ext = ('<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" '
           'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations '
           'count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list">'
           '<x14:formula1><xm:f>D!$A$2:$A$5</xm:f></x14:formula1><xm:sqref>B1:B10</xm:sqref></x14:dataValidation>'
           '</x14:dataValidations></ext></extLst>')
    raw = _patch(_bytes(wb), {"xl/worksheets/sheet2.xml": lambda x: x.replace("</worksheet>", ext + "</worksheet>")})
    Patcher(raw).insert_rows("D", 8, 1, None)            # below what it reads: nothing to remap
    with pytest.raises(UnsupportedOperationError, match="extension-list rule"):
        Patcher(raw).insert_rows("D", 1, 3, None)


def test_formula_text_that_cannot_be_parsed_is_refused():
    wb, _ = _numbers()
    name = "<definedNames><definedName name='X'>'Bad sheet!A1</definedName></definedNames>"
    raw = _patch(_bytes(wb), {"xl/workbook.xml": lambda x: x.replace("</sheets>", "</sheets>" + name)})
    assert "Bad sheet" in _part(raw, "xl/workbook.xml")
    with pytest.raises(UnsupportedOperationError, match="cannot be parsed"):
        Patcher(raw).insert_rows("D", 1, 1, None)
    with pytest.raises(UnsupportedOperationError, match="cannot be parsed"):
        Patcher(raw).set_formula("D", 1, 2, "'oops")


def test_a_result_spelled_like_an_escape_is_left_unverified_not_half_written():
    wb, ws = _numbers(1, "S")
    ws["B1"], ws["C1"] = '="_x00"&"41_"', "=A1+1"
    p = Patcher(_bytes(wb))
    p.set_value("S", 1, 1, 5, "number")
    st = p.refresh_caches(extra_dirty={("S", 1, 2)})
    out = p.save_bytes()
    assert st["unverifiable"] == 1 and "<v>" not in _cell(out, "B1") and "<v>6</v>" in _cell(out, "C1")


def _row_groups(n=3):
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    for r in range(1, n + 1):
        ws.cell(r, 1, r)
        for c in (2, 3):
            ws.cell(r, c, "=1")

    def share(x):          # one shared group per row: B{r}:C{r}, master in B
        x = re.sub(r'<c r="B(\d+)"([^>]*)><f>1</f>(<v>[^<]*</v>|<v\s*/>)?',
                   lambda m: f'<c r="B{m[1]}"{m[2]}><f t="shared" ref="B{m[1]}:C{m[1]}" si="{m[1]}">A{m[1]}</f>', x)
        return re.sub(r'<c r="C(\d+)"([^>]*)><f>1</f>(<v>[^<]*</v>|<v\s*/>)?',
                      lambda m: f'<c r="C{m[1]}"{m[2]}><f t="shared" si="{m[1]}"/>', x)
    return _patch(_bytes(wb), {SHEET1: share})


def test_writes_into_shared_groups_expand_the_sheet_once():
    p = Patcher(_row_groups())
    for r in (1, 2, 3):
        p.set_formula("S", r, 3, f"A{r}*3")
    assert len([n for n in p.log.notes if "shared formulas expanded" in n]) == 1
    from ironxl.writer.recreate import _formula_at
    assert _formula_at(Patcher(_row_groups()), "S", 2, 3) == "B2"       # a shared child's own text


@pytest.mark.parametrize("text", ["a" * 40000, "a\ud800b", "a\x01b"], ids=["long", "surrogate", "control"])
def test_text_excel_cannot_hold_exactly_is_refused(text):
    wb, _ = _numbers(1, "S")
    with pytest.raises(UnsupportedOperationError, match="cannot be stored exactly"):
        Patcher(_bytes(wb)).set_value("S", 1, 3, text, "text")
    with pytest.raises(UnsupportedOperationError, match="cannot be stored exactly"):
        Patcher(_bytes(wb)).set_formula("S", 1, 3, f'LEN("{text[:5]}")' if len(text) < 10 else "1+" * 20000 + "1")


def test_sheet_names_only_full_case_folding_separates_are_refused():
    wb, _ = _numbers()
    wb.create_sheet("Strasse")
    wb.create_sheet("Straße")
    with pytest.raises(UnsupportedOperationError, match="case folding"):
        Patcher(_bytes(wb))


def test_pivot_source_named_in_another_case_still_guards_the_sheet():
    wb, _ = _numbers()
    cache = ('<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource '
             'type="worksheet"><worksheetSource ref="A1:A5" sheet="d"/></cacheSource></pivotCacheDefinition>')
    raw = _patch(_bytes(wb), {}, {"xl/pivotCache/pivotCacheDefinition1.xml": cache})
    with pytest.raises(UnsupportedOperationError, match="pivot cache"):
        Patcher(raw).insert_rows("D", 3, 1, None)


def test_rule_whose_first_range_is_deleted_is_refused():
    from openpyxl.formatting.rule import FormulaRule
    wb, ws = _numbers(30)
    ws.conditional_formatting.add("A5:A6 C20:C30", FormulaRule(formula=["B5>0"]))
    with pytest.raises(UnsupportedOperationError, match="loses the cell"):
        Patcher(_bytes(wb)).delete_rows("D", 5, 2)
    p = Patcher(_bytes(wb))
    p.delete_rows("D", 2, 1)                       # the first range only moves: B5>0 follows it to B4>0
    assert "<formula>B4&gt;0</formula>" in _part(p.save_bytes(), SHEET1)


@pytest.mark.parametrize("collapsed", [False, True], ids=["lasthidden", "collapsed"])
def test_appended_row_is_hidden_only_inside_a_collapsed_group(collapsed):
    wb, _ = _numbers(8, "D")
    ws = wb.active
    for r in range(4, 8):
        ws.row_dimensions[r].outlineLevel = 1
        ws.row_dimensions[r].hidden = collapsed or r == 7
    ws.row_dimensions[8].collapsed = collapsed
    p = Patcher(_bytes(wb))
    p.insert_rows("D", 8, 1, 7)
    row = re.search(r'<row [^>]*\br="8"[^>]*>', _part(p.save_bytes(), SHEET1))[0]
    assert ('hidden="1"' in row) == collapsed and 'outlineLevel="1"' in row


def test_preflight_reports_the_refusal_recreate_would_raise():
    from ironxl.writer.recreate import preflight
    wb, ws = _numbers(13, "Assets")
    ws["B15"], ws["B16"] = "=SUM(B5:B13)", "=SUM(B12:B13)"
    raw = _bytes(wb)
    grow = {"op": "insert_rows", "sheet": "Assets", "at": 14, "count": 1, "exemplar_row": 13,
            "extensions": [{"sheet": "Assets", "first": 11, "last": 13, "col_lo": 1, "col_hi": 3, "count": 1}]}
    assert preflight(raw, [grow]) == ["B12:B13 ends at the last row of a region that grows but starts inside it: "
                                      "whether it should grow is unknown"]
    assert preflight(raw, [{**grow, "extensions": []}, {"op": "set_value", "sheet": "Assets", "row": 14, "col": 1,
                                                       "value": "x", "type": "text"}]) == []


def test_preflight_reaches_the_refusals_of_the_cache_refresh():
    from ironxl.writer.recreate import preflight
    wb, _ = _numbers(3, "D")
    raw = _patch(_bytes(wb), {SHEET1: lambda x: re.sub(r'(<c r="A3".*?</c>)', r'\1<c r="B3"><f t="shared" si="7"/></c>', x)})
    assert preflight(raw, [{"op": "set_value", "sheet": "D", "row": 1, "col": 1, "value": "5", "type": "number"}]) \
        == ["D: shared formula group 7 has no master"]


_RUNS = [(36, 2), (35, 1), (20, 3), (12, 1), (7, 1), (6, 1), (5, 1), (30, 1)]    # the last starts a second run


def _deletion_workbook():
    from openpyxl.workbook.defined_name import DefinedName
    wb, ws = _rules()
    for r in range(1, 41):
        ws.cell(r, 1, r)
        ws.cell(r, 3, f"=A{r}*2")
    for c, f in enumerate(["=SUM(A1:A40)", "=SUM(A5:A7)", "=A12", "=SUM(B30:B20)", "=A$36+$A37"], start=1):
        ws.cell(42, c, f)
    x = wb.create_sheet("X")
    x["A1"], x["A2"] = "=S!A30", "=SUM(S!A10:A35)"
    wb.defined_names["nm"] = DefinedName("nm", attr_text="S!$A$3:$A$38")
    ch = BarChart()
    ch.add_data(Reference(ws, min_col=1, min_row=1, max_row=40))
    x.add_chart(ch, "D3")
    return _bytes(wb)


def test_a_run_of_deletions_equals_deleting_edit_by_edit(monkeypatch):
    raw = _deletion_workbook()                  # built once: openpyxl stamps the time of building into core.xml
    p = Patcher(raw)
    p.delete_row_runs("S", _RUNS)
    p.refresh_caches()
    batched = zipfile.ZipFile(io.BytesIO(p.save_bytes()))

    def per_edit(self, text, home, row, *, rows, where):     # translate_formula_structural, one edit at a time
        for e in rows.edits:
            text = self._translate_formula_text(text, home, e, where)
        return text
    monkeypatch.setattr(Patcher, "_deleted_in_formula", per_edit)
    q = Patcher(raw)
    for at, count in _RUNS:
        q.delete_rows("S", at, count)
    q.refresh_caches()
    single = zipfile.ZipFile(io.BytesIO(q.save_bytes()))
    assert batched.namelist() == single.namelist()
    assert all(batched.read(n) == single.read(n) for n in batched.namelist())
    assert "#REF!" in _cell(p.save_bytes(), "B31") and p.log.rows_deleted == q.log.rows_deleted == 11


def test_deletions_move_every_reference_as_edit_by_edit():
    import random
    from ironxl.formulas.references import parse_ref
    from ironxl.formulas.translate import StructuralEdit, _shift_index, translate_ref_structural
    from ironxl.writer.ooxml import _Deletions
    rnd = random.Random(5)
    for _ in range(3000):
        edits, top = [], 60
        while top > 2 and len(edits) < 6:
            n = rnd.randint(1, 3)
            at = rnd.randint(max(1, top - 12), top - 1)
            edits.append(StructuralEdit("S", "row", at, -min(n, top - at)))
            top = at
        a, b = rnd.randint(1, 60), rnd.randint(1, 60)
        for text in (f"A{a}", f"A{a}:B{b}", f"{a}:{b}", "A:A", f"A{a}:A1048576"):
            want = parse_ref(text)
            for e in edits:
                want = translate_ref_structural(want, "S", e)[0]
            assert _Deletions(edits).ref(parse_ref(text)).text() == want.text(), (text, edits)
        for r in range(1, 62):
            want = (r, False)
            for e in edits:
                want = _shift_index(want[0], e.at, e.count) if not want[1] else want
            assert _Deletions(edits)(r) == want, (r, edits)


def test_cells_changed_by_an_earlier_row_edit_are_still_recalculated():
    wb, ws = _numbers(3, "D")
    ws["A12"] = "=SUM(A1:A3)"
    p = Patcher(_bytes(wb))
    p.delete_rows("D", 2, 1)           # A12 becomes A11 =SUM(A1:A2) ...
    p.delete_rows("D", 5, 1)           # ... then moves to A10 unchanged: its result must still be refreshed
    p.refresh_caches()
    assert "<v>4</v>" in _cell(p.save_bytes(), "A10")


def test_results_that_depend_on_where_cells_sit_are_refreshed_after_a_row_edit():
    wb, ws = _numbers(5, "S")
    for r in range(1, 6):
        ws.cell(r, 1, r * 10)
    ws["B1"], ws["C8"], ws["D1"], ws["E1"] = "=SUM(A:A)", "=ROW()", "=INDEX(A:A,5)", "=SUM(A1:A1)"
    cached = {"SUM(A:A)": 150, "ROW()": 8, "INDEX(A:A,5)": 50, "SUM(A1:A1)": 10}
    raw = _patch(_bytes(wb), {SHEET1: lambda x: re.sub(r"<f>([^<]*)</f><v\s*/?>(</v>)?",
                                                       lambda m: f"<f>{m[1]}</f><v>{cached[m[1]]}</v>", x)})
    p = Patcher(raw)
    p.delete_rows("S", 2, 1)
    p.refresh_caches()
    out = p.save_bytes()
    assert "<v>130</v>" in _cell(out, "B1") and "<v>0</v>" in _cell(out, "D1") and "<v>8</v>" not in _cell(out, "C7")
    assert p.log.calc["kept_original_cache"] == 1          # SUM(A1:A1) reads nothing that moved


@pytest.mark.parametrize("cell,formula,want", [("C6", "=SUM($B$4:B6)", "SUM($B$4:B6)"),
                                               ("C6", "=SUM($B$4:B$6)", "SUM($B$4:B$7)"),
                                               ("C5", "=SUM($B$4:B6)", None)], ids=["own-row", "absolute", "other-row"])
def test_a_formula_inside_a_growing_region_grows_only_when_its_end_is_absolute(cell, formula, want):
    from ironxl.writer.recreate import preflight
    wb, ws = _numbers(6, "S")
    ws[cell] = formula
    grow = {"op": "insert_rows", "sheet": "S", "at": 7, "count": 1, "exemplar_row": 6,
            "extensions": [{"sheet": "S", "first": 4, "last": 6, "col_lo": 1, "col_hi": 3, "count": 1}]}
    refusals = preflight(_bytes(wb), [grow])
    if want is None:
        assert len(refusals) == 1 and "in row 5 ends at the last row" in refusals[0]
    else:
        p = Patcher(_bytes(wb))
        p.insert_rows("S", 7, 1, 6, [Extension(**grow["extensions"][0])])
        assert refusals == [] and f"<f>{want}</f>" in _cell(p.save_bytes(), cell)


def test_an_array_range_does_not_grow_with_a_region():
    wb, ws = _numbers(3, "S")
    ws["B1"] = ArrayFormula("B1:B3", "=C1:C3*10")
    raw = _patch(_bytes(wb), {SHEET1: lambda x: x.replace('<c r="B2"/>', "").replace('<c r="B3"/>', "")})
    p = Patcher(raw)
    p.insert_rows("S", 4, 1, 3, [Extension("S", 1, 3, 1, 2, 1)])
    assert 'ref="B1:B3"' in _cell(p.save_bytes(), "B1")


def test_preflight_turns_a_writer_crash_into_a_refusal():
    from ironxl.writer.recreate import preflight
    wb, _ = _numbers(3, "S")
    bad = {"op": "set_value", "sheet": "S", "row": None, "col": 1, "value": "x", "type": "text"}
    [msg] = preflight(_bytes(wb), [bad])
    assert msg.startswith("the writer failed: TypeError: ")


@pytest.mark.parametrize("total,at,refused", [("=B4+B5+B6+B7+B8+B9", 10, True), ("=SUM(B4,B5,B6,B7,B8,B9)", 10, True),
                                              ("=SUM(B4:B6)+SUM(B7:B9)", 10, True), ("=B4+B5+B6+B7+B8+B9", 7, True),
                                              ("=B9*2", 10, False)],
                         ids=["plus-chain", "sum-of-cells", "two-ranges", "chain-across-insert", "lone-cell"])
def test_a_chain_of_single_cells_into_an_inserted_row_is_refused(total, at, refused):
    # Excel leaves a row inserted after (or inside) B4+...+B9 out of the chain: a total that silently omits it
    from ironxl.writer.recreate import preflight
    wb, ws = _numbers(9, "S")
    ws["B11"] = total
    grow = {"op": "insert_rows", "sheet": "S", "at": at, "count": 1, "exemplar_row": at - 1, "extensions": [
        {"sheet": "S", "first": 4, "last": 9, "col_lo": 1, "col_hi": 2, "count": 1}] if at == 10 else []}
    refusals = preflight(_bytes(wb), [grow])
    assert len(refusals) == refused, refusals


def test_a_formula_never_calculated_gets_its_result_when_its_inputs_are_untouched():
    wb, ws = _numbers(3, "S")
    ws["B1"], ws["C1"] = "=SUM(A1:A3)", "=B5"             # openpyxl stores no results; C1 reads what changes
    p = Patcher(_bytes(wb))
    p.set_value("S", 5, 2, 7, "number")
    p.refresh_caches()
    out = p.save_bytes()
    assert "<v>6</v>" in _cell(out, "B1") and "<v>7</v>" in _cell(out, "C1")


def test_a_list_replaced_whole_takes_its_formulas_from_a_deleted_row():
    from openpyxl.styles import Font
    from ironxl.writer.recreate import apply_operations
    wb = Workbook()
    ws = wb.active
    ws.title = "V"
    ws.append(["Item", "Net", "Rate", "VAT"])
    for r, (k, net) in enumerate([("a", 100), ("b", 200), ("c", 300)], start=2):
        ws.append([k, net, 0.2, f"=B{r}*C{r}"])
        ws.cell(r, 4).font = Font(bold=True)
    ws["D6"] = "=SUM(D2:D4)"
    ext = {"sheet": "V", "first": 2, "last": 4, "col_lo": 1, "col_hi": 4, "count": 2}
    ops = [{"op": "insert_rows", "sheet": "V", "at": 5, "count": 2, "exemplar_row": 4, "extensions": [ext]},
           {"op": "delete_rows", "sheet": "V", "at": 2, "count": 3}]
    ops += [{"op": "fill_formula", "sheet": "V", "row": r, "col": 4, "from_reference_row": 3} for r in (2, 3)]
    p = Patcher(_bytes(wb))
    apply_operations(p, ops)
    out = p.save_bytes()
    style = re.search(r' s="(\d+)"', _cell(_bytes(wb), "D3"))[1]
    for r in (2, 3):
        assert f"<f>B{r}*C{r}</f>" in _cell(out, f"D{r}") and f' s="{style}"' in _cell(out, f"D{r}")
    assert "<f>SUM(D2:D3)</f>" in _cell(out, "D5")
    with pytest.raises(UnsupportedOperationError, match="deleted before"):    # gone before its row is made
        apply_operations(Patcher(_bytes(wb)), [ops[1], {"op": "insert_rows", "sheet": "V", "at": 2, "count": 2,
                                                        "exemplar_row": 1}] + ops[2:])
