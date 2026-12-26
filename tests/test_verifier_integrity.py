"""The verifier must never certify a wrong workbook, and must not fail a correct one.

Each test plants one defect the verifier once let through (or one correct output it once failed) and checks
the named check catches it (or that the run is left for review instead of failed).
"""
from __future__ import annotations

import importlib
import json
import re
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET
from decimal import Decimal

import openpyxl
import pytest
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Border, PatternFill, Side
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.table import Table, TableStyleInfo

import generator as G
from ironxl.errors import VerificationError
from ironxl.formulas.references import split_cell
import ironxl
from conftest import section10_rules
from test_excel_semantics import _checks, _reference, _run
from test_verifier_mutations import _mutate
import test_spills as S
from ironxl.verify import objects as O
from ironxl.verify.sources import key_text, to_decimal
from ironxl.verify.shadow import Edit, ShadowUnsupported, translate_structural
from ironxl.verify.verifier import _same

CONTROLS = "xl/worksheets/sheet4.xml"
X14 = ('<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/'
       'spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidations '
       'count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>TB!$A$4:$A$5</xm:f></x14:formula1>'
       '<xm:sqref>A3:A4</xm:sqref></x14:dataValidation></x14:dataValidations><x14:conditionalFormattings>'
       '<x14:conditionalFormatting><x14:cfRule type="cellIs" priority="2" operator="notEqual" id="{00000000-0000-0000-'
       '0000-000000000001}"><xm:f>0</xm:f></x14:cfRule><xm:sqref>B3:B4</xm:sqref></x14:conditionalFormatting>'
       '</x14:conditionalFormattings></ext></extLst>')            # extension rules, compared as written
HAS_FORMULAS = "formulas" in __import__("ironxl.verify.backends", fromlist=["x"]).available()


# --- the independent translator --------------------------------------------------------------------------

def test_only_a_range_covering_the_whole_region_grows():
    ext = {"sheet": "TB", "first": 4, "last": 12, "col_lo": 3, "col_hi": 3, "count": 1}
    e = Edit("TB", 13, 1, (ext,))
    assert translate_structural("SUM(TB!C4:C12)", "X", [e]) == "SUM(TB!C4:C13)"
    assert translate_structural("SUM(TB!C3:C12)", "X", [e]) == "SUM(TB!C3:C13)"     # from the header row
    with pytest.raises(ShadowUnsupported):                      # a sub-range ending with it: section or part?
        translate_structural("SUM(TB!C10:C12)", "X", [e])
    lower = {"sheet": "S", "first": 11, "last": 13, "col_lo": 2, "col_hi": 2, "count": 1}
    assert translate_structural("SUM(S!B5:B13)", "X", [Edit("S", 14, 1, (lower,))]) == "SUM(S!B5:B14)"  # two sections
    assert translate_structural("S!B13+S!B13:B13", "X", [Edit("S", 14, 1, (lower,))]) == "S!B13+S!B13:B13"  # one row


def test_ranges_stop_at_the_sheet_edge():
    e = [Edit("S", 5, 1)]
    assert translate_structural("COUNTA(S!A4:A1048576)+COUNTA(S!A1:A1048576)", "X", e) == \
        "COUNTA(S!A4:A1048576)+COUNTA(S!A1:A1048576)"           # clamped; a whole column stays whole
    assert translate_structural("S!A1048570:A1048576+S!A1048576", "X", e) == "S!A1048571:A1048576+S!#REF!"


def test_sheet_names_match_case_insensitively():
    assert translate_structural("tb!C12+'Tb'!C3", "X", [Edit("TB", 5, 1)]) == "tb!C13+'Tb'!C3"
    assert translate_structural("Strasse!A5", "X", [Edit("Straße", 3, 1)]) == "Strasse!A5"   # as Excel: not equal


def test_booleans_equal_only_booleans():
    assert not _same(0, False) and not _same(True, 1) and not _same(1.0, True)
    assert _same(True, True) and _same(1, 1.0)


# --- a reference with a large constant, a styled blank, a hyperlink, a protected sheet and a numeric code ----

@pytest.fixture(scope="module")
def rich(tmp_path_factory):
    d = tmp_path_factory.mktemp("rich")
    wb = openpyxl.load_workbook(G.annual_report(d / "ref0.xlsx"))
    ws = wb["Controls"]
    ws["D1"] = 5000000000
    ws["E5"].fill = PatternFill("solid", fgColor="FFFF00")
    ws["E5"].border = Border(top=Side(style="thick"))
    ws["A6"] = "Go to TB"
    ws["A6"].hyperlink = Hyperlink(ref="A6", location="'TB'!A1")
    ws.protection.sheet = True
    ws.protection.formatColumns = False
    ws.conditional_formatting.add("B3:B4", ColorScaleRule(start_type="min", start_color="FF0000",
                                                          end_type="max", end_color="00FF00"))
    for r in range(4, 12):                      # the TB records; the inserted row takes its exemplar's height
        wb["TB"].row_dimensions[r].height = 18
    wb["TB"]["A12"].comment = Comment("Total of all accounts", "fixture")      # moves with the inserted row
    ws["G2"], ws["H2"], ws["G3"], ws["H3"] = "Key", "Value", "a", 1
    ws.add_table(Table(displayName="Keys", ref="G2:H3",
                       tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)))
    chart = BarChart()
    chart.add_data(Reference(wb["TB"], min_col=3, min_row=3, max_row=11), titles_from_data=True)
    wb.create_chartsheet("TB chart").add_chart(chart)                           # its series grows with the TB
    wb.save(d / "ref1.xlsx")
    _mutate(d / "ref1.xlsx", d / "reference.xlsx", CONTROLS, "</worksheet>", X14 + "</worksheet>")
    bp = d / "report.ixl"
    ironxl.learn(d / "reference.xlsx", out=bp)
    (d / "rules.json").write_text(json.dumps(section10_rules(bp)))
    ironxl.amend(bp, d / "rules.json")
    h, rows = G.tb_2026_rows(include_insurance=True)
    rows[-1][1] = "4100"                        # a new account labelled with a numeric-looking code
    tbf = G.write_csv(d / "tb.csv", h, rows)
    mon = G.write_csv(d / "monthly.csv", *G.monthly_2026_rows())
    ironxl.plan(bp, [tbf, mon], period="2026", out=d / "plan.json")
    res = ironxl.recreate(ironxl.load_plan(d / "plan.json"), d / "out.xlsx")
    assert res.report.status == "verified", res.report.human()        # the passing direction
    return d


def _rich_verify(d, name, part, old, new):
    _mutate(d / "out.xlsx", d / f"m_{name}.xlsx", part, old, new)
    return ironxl.verify(d / f"m_{name}.xlsx", plan=d / "plan.json", backends=[])


RICH = [
    ("constant_off_by_4", CONTROLS, "<v>5000000000</v>", "<v>5000000004</v>", "cell_parity"),
    ("text_code_became_number", "xl/worksheets/sheet1.xml", '<c r="A12" t="inlineStr"><is><t>4100</t></is></c>',
     '<c r="A12"><v>4100</v></c>', "planned_values"),
    ("hyperlink_location", CONTROLS, "location=\"'TB'!A1\"", "location=\"'Monthly'!A1\"", "objects"),
    ("protection_weakened", CONTROLS, 'formatColumns="0"', 'formatColumns="1"', "objects"),
    ("color_scale_changed", CONTROLS, '<color rgb="0000FF00"/>', '<color rgb="000000FF"/>', "objects"),
    ("inserted_row_lost_height", "xl/worksheets/sheet1.xml", '<row ht="18" customHeight="1" r="12">',
     '<row r="12">', "objects"),
    ("table_stripes_off", "xl/tables/table1.xml", 'showRowStripes="1"', 'showRowStripes="0"', "objects"),
    ("chartsheet_series_short", "xl/charts/chart2.xml", "$C$12</", "$C$11</", "objects"),
    ("x14_validation_list", CONTROLS, "TB!$A$4:$A$5", "TB!$A$4:$A$4", "objects"),
    ("x14_format_operator", CONTROLS, 'operator="notEqual"', 'operator="equal"', "objects"),
    ("note_not_moved", "xl/drawings/commentsDrawing1.vml", "<ns2:Row>12</ns2:Row>", "<ns2:Row>11</ns2:Row>", "objects"),
]


@pytest.mark.parametrize("name,part,old,new,check", RICH, ids=[m[0] for m in RICH])
def test_rich_mutation_is_caught(rich, name, part, old, new, check):
    rep = _rich_verify(rich, name, part, old, new)
    assert {c.id: c.status for c in rep.checks}.get(check) == "fail", rep.human()
    assert rep.status == "failed"


def test_styled_blank_cell_removed_is_caught(rich):
    with zipfile.ZipFile(rich / "out.xlsx") as z:
        e5 = re.search(r'<c r="E5"[^>]*/>', z.read(CONTROLS).decode()).group(0)
    rep = _rich_verify(rich, "styled_blank_removed", CONTROLS, e5, "")
    assert _checks(rep)["style_parity"].status == "fail" and rep.status == "failed"


# --- what an engine cannot compute is not evidence ---------------------------------------------------------

@pytest.mark.skipif(not HAS_FORMULAS, reason="independent engine not installed")
def test_a_function_the_engine_lacks_is_review_not_a_new_error(tmp_path):
    ref = _reference(tmp_path, {"A1": '=HYPERLINK("http://example.com",5)'}, {"A1": "5"})
    _p, res = _run(tmp_path, ref, backends=["formulas"])
    c = _checks(res.report)
    assert res.report.status == "review_required", res.report.human()
    assert c["new_errors"].status == "pass" and c["calculation"].status == "warn" and "Calc!A1" in c["calculation"].items


def test_structured_references_are_not_undefined_names(tmp_path):
    ref = _reference(tmp_path, {"A1": "=SUM(Items[Qty])"}, {"A1": "60"})
    _p, res = _run(tmp_path, ref, backends=[])
    assert _checks(res.report)["formula_graph"].status == "pass", _checks(res.report)["formula_graph"].items


# --- source values the planner rightly leaves out ------------------------------------------------------------

def test_source_parsing_follows_the_documented_rules():
    for bad in ("1,5", "1.234,56", "1 234,56", "1010000,00", "1e400", float("inf"), "€5", "$5 EUR", 10 ** 400):
        assert to_decimal(bad, "USD") == (None, False), bad
    assert to_decimal("$1,234.50", "USD") == (Decimal("1234.50"), True)
    assert to_decimal("$5") == (Decimal(5), True)             # region currency unknown: one marked currency is fine
    assert to_decimal("$5", False) == (None, False)          # ... but not in a column that mixes currencies
    assert to_decimal("1.100", "USD", ",") == to_decimal("1.100", "USD", None) == (None, False)  # thousands?
    assert to_decimal("1.100", "USD", ".") == (Decimal("1.100"), True)
    assert key_text("2024-01", "2026") == "month:2024-01" and key_text("Jan 2026", "2026") == "month:01"
    assert key_text("2025-01", "2026") == "month:@p-01"
    assert key_text("2026-01") == "month:2026-01" != key_text("Jan")


@pytest.mark.parametrize("raw", ["1e400", "1,5", "€1,010,000"])
def test_an_invalid_source_value_left_blank_is_not_a_failure(tmp_path, raw):
    ref = G.annual_report(tmp_path / "reference.xlsx")
    bp = tmp_path / "report.ixl"
    ironxl.learn(ref, out=bp)
    (tmp_path / "rules.json").write_text(json.dumps(section10_rules(bp)))
    ironxl.amend(bp, tmp_path / "rules.json")
    h, rows = G.tb_2026_rows(include_insurance=True)
    rows[0][0] = raw                                          # Sales Revenue, TB!C4
    tbf = G.write_csv(tmp_path / "tb.csv", h, rows)
    mon = G.write_csv(tmp_path / "monthly.csv", *G.monthly_2026_rows())
    p = ironxl.plan(bp, [tbf, mon], period="2026", out=tmp_path / "plan.json")
    res = ironxl.recreate(p, tmp_path / "out.xlsx", allow_partial=True)
    assert _checks(res.report)["source_reconciliation"].status != "fail", res.report.human()
    assert res.report.status == "review_required"
    with zipfile.ZipFile(res.output_path) as z:
        c4 = re.search(r'<c r="C4"[^>]*?(/>|>.*?</c>)', z.read("xl/worksheets/sheet1.xml").decode()).group(0)
    _mutate(res.output_path, tmp_path / "wrong.xlsx", "xl/worksheets/sheet1.xml", c4, '<c r="C4" s="3"><v>5</v></c>')
    rep = ironxl.verify(tmp_path / "wrong.xlsx", plan=tmp_path / "plan.json", backends=[])
    assert _checks(rep)["source_reconciliation"].status == "fail" and rep.status == "failed"


# --- drawing anchors partly in deleted rows: the writer's rule --------------------------------------------------

def test_anchor_ends_in_deleted_rows_follow_the_writer_rule():
    def rows(xml, edits=(Edit("S", 4, -3),)):                   # rows 4-6 (0-based 3-5) deleted
        ra = ET.fromstring(xml)
        O._expect("drawing", ra, ET.fromstring(xml), "S", list(edits), set(), "d.xml", [], [])
        return [int(r.text) for r in ra.iter(f"{{{O.XDR}}}row")]
    two = f'<wsDr xmlns="{O.XDR}"><twoCellAnchor{{}}><from><row>{{}}</row></from><to><row>{{}}</row></to>' \
          '</twoCellAnchor></wsDr>'
    assert rows(two.format("", 4, 9)) == [3, 6]                 # from moves to the deletion
    assert rows(two.format("", 1, 4)) == [1, 2]                 # to moves to the row above it
    assert rows(f'<wsDr xmlns="{O.XDR}"><oneCellAnchor><from><row>4</row></from></oneCellAnchor></wsDr>') == [3]
    assert rows(two.format(' editAs="absolute"', 0, 4)) == [0, 4]
    with pytest.raises(ShadowUnsupported):                      # wholly deleted: the writer refuses
        rows(two.format("", 3, 5))
    ac = (f'<wsDr xmlns="{O.XDR}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
          '<mc:AlternateContent><mc:Choice Requires="a14"><oneCellAnchor><from><row>9</row></from></oneCellAnchor>'
          '</mc:Choice></mc:AlternateContent></wsDr>')
    assert rows(ac) == [6]                                      # wrapped anchors move too


def test_extension_rules_that_would_move_are_left_for_review():
    xm = "http://schemas.microsoft.com/office/excel/2006/main"
    xml = f'<worksheet xmlns="{O.M}" xmlns:xm="{xm}"><extLst><xm:f>TB!$A$4:$A$11</xm:f></extLst></worksheet>'
    with pytest.raises(ShadowUnsupported):                      # on Controls, pointing into the edited TB
        O._expect("worksheet", ET.fromstring(xml), ET.fromstring(xml), "Controls", [Edit("TB", 5, 1)], set(), "s.xml",
                  [], [])
    O._expect("worksheet", ET.fromstring(xml), ET.fromstring(xml), "Controls", [Edit("TB", 13, 1)], set(), "s.xml",
              [], [])                                           # rows it does not cover: nothing moves


def test_chart_formulas_are_translated_where_they_stand():
    c, c15 = "http://schemas.openxmlformats.org/drawingml/2006/chart", "http://schemas.microsoft.com/office/drawing/2012/chart"
    xml = f'<chartSpace xmlns="{c}" xmlns:c15="{c15}"><cat><f>S!A2:A5</f></cat><val><f>S!B2:B5</f></val>' \
          '<c15:datalabelsRange><c15:f>S!C2:C5</c15:f></c15:datalabelsRange></chartSpace>'
    ra = ET.fromstring(xml)
    O._expect("chart", ra, ET.fromstring(xml), "\x00", [Edit("S", 3, 1)], set(), "c.xml", [], [])
    assert [f.text for f in ra.iter() if f.tag.endswith("}f")] == ["S!A2:A6", "S!B2:B6", "S!C2:C6"]


# --- the report keeps what the array check found -----------------------------------------------------------------

def test_arrays_no_engine_computed_are_listed_in_the_report(tmp_path, monkeypatch):
    header = ("F1", "F1:I1", "=TRANSPOSE(TRANSPOSE(Data!A1:D1))", [["SKU", "Qty", "Price", "Amount"]], True)
    ref = S._reference(tmp_path, [header])
    monkeypatch.setattr(S.B, "run_formulas_arrays", lambda *a: S.B.BackendResult("formulas", True))
    _p, res = _run(tmp_path, ref, backends=["formulas"])
    assert res.report.status == "review_required" and "Calc!F1" in res.report.calc["array_not_covered"]


# --- what the writer does to links and views when rows move ------------------------------------------------------

def _detail(tmp_path, edit, accounts, policy):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Detail"
    ws["A1"] = "Opex detail FY2025"
    ws.append([])
    ws.append(["Account", "FY2025"])
    for a in [("Salaries", 300), ("Rent", 60), ("Travel", 25), ("Software", 40)]:
        ws.append(list(a))
    ws.append(["Total opex", "=SUM(B4:B7)"])
    edit(wb, ws)
    wb.save(tmp_path / "ref.xlsx")
    data = tmp_path / "s.csv"
    data.write_text("Account,FY2026\n" + "".join(f"{a},{v}\n" for a, v in accounts))
    rid = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint.regions[0].id
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl", rules={"region_policies": {rid: {policy[0]: policy[1]}}})
    p = ironxl.plan(tmp_path / "b.ixl", [data], period="2026")
    return ironxl.recreate(p, tmp_path / "out.xlsx", allow_partial=True, backends=[]).report


def test_a_link_into_moved_rows_moves_with_them(tmp_path):
    def link(wb, ws):
        s = wb.create_sheet("Summary")
        s["D3"] = "go to total"
        s["D3"].hyperlink = Hyperlink(ref="D3", location="Detail!A8")
    rep = _detail(tmp_path, link, [("Salaries", 310), ("Rent", 60), ("Travel", 30), ("Software", 45), ("Insurance", 12)],
                  ("expansion", "authorized"))
    assert _checks(rep)["objects"].status == "pass", _checks(rep)["objects"].items


def test_a_selection_in_deleted_rows_goes_with_them(tmp_path):
    def select(wb, ws):
        ws.sheet_view.selection[0].activeCell = ws.sheet_view.selection[0].sqref = "B6"
    rep = _detail(tmp_path, select, [("Salaries", 310), ("Rent", 60), ("Software", 45)], ("absence", "remove"))
    assert _checks(rep)["objects"].status == "pass", _checks(rep)["objects"].items


def test_rules_and_merges_follow_the_writer_when_their_first_row_goes():
    cut = [Edit("S", 5, -1)]
    assert O._move_rule("S", "A5:A10", ["A5>0", "$B$9"], cut) == ("A5:A9", ["A5>0", "$B$8"])   # rebased, not #REF!
    assert O._move_rule("S", "A5", ["A5>0"], cut)[0] == ""                       # the rule goes with its cells
    assert O.predict([("merge", "S", "A4:A5"), ("merge", "S", "A6:B6")], cut)[0] == [("merge", "S", "A5:B5")]
    assert O.predict([("merge", "T", "B2")], cut)[0] == [("merge", "T", "B2")]      # sheets without edits: as they are
    with pytest.raises(ShadowUnsupported):                      # the formula would have to move to another column
        O._move_rule("S", "A5 C20:C30", ["B5>0"], cut)


def test_a_period_label_relabelled_over_unrolled_values_is_caught(tmp_path):
    from ironxl.ir.bundle import load_bundle
    from ironxl.verify import verifier as V
    wb = openpyxl.Workbook()
    m = wb.active
    m.title = "Monthly"
    m["A1"] = "Monthly revenue FY2025"
    m.append([])
    m.append(["Month", "Revenue"])
    for i, mo in enumerate(["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]):
        m.append([mo, 1000 + i])
    m["A16"], m["B16"] = "Total", "=SUM(B4:B15)"
    q = wb.create_sheet("Quarters")
    q["B3"], q["C3"] = "FY2025", "FY2024"
    for i in range(4):                                          # FY2024 typed in: not a comparative the plan rolls
        q.cell(4 + i, 1, f"Q{i + 1}"), q.cell(4 + i, 2, f"=SUM(Monthly!B{4 + 3 * i}:B{6 + 3 * i})"), q.cell(4 + i, 3, 900 + i)
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "r.ixl")
    (tmp_path / "m.csv").write_text("month,revenue\n" + "".join(f"2026-{i:02d},{2000 + i}\n" for i in range(1, 13)))
    p = ironxl.plan(tmp_path / "r.ixl", [tmp_path / "m.csv"], period="2026")
    out = ironxl.recreate(p, tmp_path / "o.xlsx", allow_partial=True, backends=[]).output_path
    with zipfile.ZipFile(out) as z:                               # the plan relabels C3 and the output follows it
        c3 = re.search(r'<c r="C3"[^>]*?(/>|>.*?</c>)', z.read("xl/worksheets/sheet2.xml").decode()).group(0)
    _mutate(out, tmp_path / "bad.xlsx", "xl/worksheets/sheet2.xml", c3, '<c r="C3" t="inlineStr"><is><t>FY2025</t></is></c>')
    p.operations.append({"op": "set_value", "sheet": "Quarters", "row": 3, "col": 3, "cell": "C3", "type": "text",
                         "value": "FY2025", "reason": "period 2025->2026"})
    rep = V.verify(tmp_path / "bad.xlsx", p, load_bundle(tmp_path / "r.ixl"), backends=[])
    assert _checks(rep)["historical_provenance"].status == "fail", _checks(rep)["historical_provenance"].items


@pytest.mark.parametrize("mode", ["last_row_hidden", "folded", "nested"])
def test_an_appended_row_is_hidden_only_inside_a_folded_group(tmp_path, mode):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Exp"
    ws["A1"] = "Expenses FY2025"
    ws.append([])
    ws.append(["Account", "Amount"])
    for i, (a, v) in enumerate([("Rent", 200), ("Wages", 500), ("Utilities", 60), ("Insurance", 40)], start=4):
        ws.cell(i, 1, a), ws.cell(i, 2, v)
        ws.row_dimensions[i].outlineLevel = 2 if mode == "nested" and i > 4 else 1
        ws.row_dimensions[i].hidden = mode != "last_row_hidden" or i == 7
    ws["A8"], ws["B8"] = "Total", "=SUM(B4:B7)"
    ws.row_dimensions[8].collapsed = mode == "folded"
    if mode == "nested":                     # the open level-2 group 5-7 sits in the collapsed level-1 group 4-8
        ws.row_dimensions[8].outlineLevel, ws.row_dimensions[8].hidden = 1, True
        ws["A9"] = "Memo"
        ws.row_dimensions[9].collapsed = True
    wb.save(tmp_path / "ref.xlsx")
    (tmp_path / "e.csv").write_text("Account,Amount\nRent,210\nWages,520\nUtilities,65\nInsurance,45\nSoftware,99\n")
    rid = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint.regions[0].id
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl", rules={"region_policies": {rid: {"expansion": "authorized"}}})
    p = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "e.csv"], period="2026")
    try:
        out = ironxl.recreate(p, tmp_path / "out.xlsx", allow_partial=True, backends=[]).output_path
    except VerificationError as exc:                            # a hidden new row is not certified
        assert mode == "last_row_hidden", exc
        return
    assert openpyxl.load_workbook(out)["Exp"].row_dimensions[8].hidden == (mode != "last_row_hidden")


def test_a_new_row_keeps_its_region_formulas_when_a_neighbour_leaves(tmp_path):
    from ironxl.ir.bundle import load_bundle
    from ironxl.verify import verifier as V
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Staff"
    ws["A1"] = "Headcount FY2025"
    ws.append([])
    ws.append(["Employee", "Salary", "Benefits", "Cost"])
    for i, (n, s) in enumerate([("Alice", 50000), ("Bob", 60000), ("Carol", 70000), ("Dan", 80000)], start=4):
        ws.append([n, s, f"=ROUND(B{i}*0.2,0)", f"=B{i}+C{i}"])
    ws.append(["Total", "=SUM(B4:B7)", "=SUM(C4:C7)", "=SUM(D4:D7)"])
    wb.save(tmp_path / "ref.xlsx")
    rid = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint.regions[0].id
    ironxl.amend(tmp_path / "b.ixl", {"region_policies": {rid: {"expansion": "authorized", "absence": "remove"}}})
    (tmp_path / "s.csv").write_text("Employee,Salary\nAlice,51000\nBob,61000\nCarol,71000\nErin,55000\n")
    p = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "s.csv"], period="2026")
    out = ironxl.recreate(p, tmp_path / "out.xlsx", allow_partial=True, backends=[]).output_path   # Dan out, Erin in
    bundle = load_bundle(tmp_path / "b.ixl")
    ins = next(o for o in p.operations if o["op"] == "insert_rows")
    ops = p.operations
    p.operations = [dict(o, exemplar_row=7) if o is ins else o for o in ops]           # Dan's row: removed
    assert _checks(V.verify(out, p, bundle, backends=[]))["style_parity"].status == "fail"
    p.operations = [o for o in ops if o["op"] != "fill_formula"]                        # the new row's formulas lost
    _mutate(out, tmp_path / "bare.xlsx", "xl/worksheets/sheet1.xml",
            '<c r="C7"><f>ROUND(B7*0.2,0)</f><v>11000</v></c><c r="D7"><f>B7+C7</f><v>66000</v></c>', "")
    c = _checks(V.verify(tmp_path / "bare.xlsx", p, bundle, backends=[]))["generated_formulas"]
    assert c.status == "fail" and any("Staff!C7" in x for x in c.items), c.items


def test_a_formula_is_tokenised_once_however_many_edits(monkeypatch):
    SH = importlib.import_module("ironxl.verify.shadow")
    calls = []
    real = SH._operand_spans
    monkeypatch.setattr(SH, "_operand_spans", lambda t: calls.append(t) or real(t))
    edits = [Edit("S", 10 + i, 1) for i in range(200)]               # 5,000 rows and 200 edits took a minute
    assert translate_structural("SUM(S!B5:B9)+S!C400", "X", edits) == "SUM(S!B5:B9)+S!C600" and len(calls) == 1


@pytest.mark.skipif(not HAS_FORMULAS, reason="independent engine not installed")
def test_a_running_total_inside_a_growing_region_keeps_its_own_row(tmp_path):
    from ironxl.ir.bundle import load_bundle
    from ironxl.verify import verifier as V
    from test_source_semantics import _MOVE, _amended
    rows = [["Payments FY2025"], [], ["Name", "Amount", "Cumulative"]] + [[n, s, f"=SUM($B$4:B{r})"] for r, (n, s) in
                                                                         enumerate([("Alice", 100), ("Bob", 200),
                                                                                    ("Carol", 300)], 4)]
    p, _ = _amended(tmp_path, rows + [["Total", "=SUM(B4:B6)", None]],
                    [["name", "amount"], ["Alice", 110], ["Bob", 210], ["Carol", 310], ["Erin", 400]], _MOVE)
    try:
        out = ironxl.recreate(p, tmp_path / "o.xlsx", allow_partial=True).output_path
    except VerificationError as exc:                            # a writer that grows C6 is refused
        out = Path(exc.details["quarantine"])
    with zipfile.ZipFile(out) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()

    def variant(name, c6, c7):                                  # rows 6 and 7 written by hand, cached values right
        cells = [re.search(rf'<c r="{a}"><f>[^<]*</f><v>[^<]*</v></c>', xml).group(0) for a in ("C6", "C7")]
        _mutate(out, tmp_path / "v1.xlsx", "xl/worksheets/sheet1.xml", cells[0], c6)
        _mutate(tmp_path / "v1.xlsx", tmp_path / f"{name}.xlsx", "xl/worksheets/sheet1.xml", cells[1], c7)
        return V.verify(tmp_path / f"{name}.xlsx", p, load_bundle(tmp_path / "w.ixl"), backends=["formulas"])
    right = variant("right", '<c r="C6"><f>SUM($B$4:B6)</f><v>630</v></c>', '<c r="C7"><f>SUM($B$4:B7)</f><v>1030</v></c>')
    assert right.status == "verified", right.human()
    wrong = variant("wrong", '<c r="C6"><f>SUM($B$4:B7)</f><v>1030</v></c>', '<c r="C7"><f>SUM($B$4:B8)</f><v>2060</v></c>')
    assert _checks(wrong)["cell_parity"].status == "fail" and wrong.status == "failed"


def test_deletions_are_authorised_whatever_order_the_plan_lists_them_in(tmp_path):
    from ironxl.ir.bundle import load_bundle
    from ironxl.verify import verifier as V
    from test_source_semantics import _MOVE, _amended
    rows = [["Staff FY2025"], [], ["Name", "Salary"]] + [[n, s] for n, s in
                                                          [("Alice", 1), ("Bob", 2), ("Carol", 3), ("Dan", 4), ("Eve", 5)]]
    p, _ = _amended(tmp_path, rows + [["Total", "=SUM(B4:B8)"]],
                    [["name", "salary"], ["Alice", 1], ["Carol", 3], ["Eve", 5]], _MOVE)
    out = ironxl.recreate(p, tmp_path / "o.xlsx", allow_partial=True, backends=[]).output_path
    dels = [o for o in p.operations if o["op"] == "delete_rows"]
    assert [o["at"] for o in dels] == [7, 5]                    # Dan, then Bob: the planner's order
    first, second = dels[1], dict(dels[0], at=6, authorized_cells=[   # Bob first: Dan then stands on row 6
        dict(c, cell=c["cell"].replace("7", "6")) for c in dels[0]["authorized_cells"]])
    p.operations = [o for o in p.operations if o["op"] != "delete_rows"] + [first, second]
    assert _checks(V.verify(out, p, load_bundle(tmp_path / "w.ixl"), backends=[]))["deletions"].status == "pass"


# --- placement judged from the reference's own structure, not from the plan --------------------------------------

def _placed(tmp_path, build, header, records):
    wb = openpyxl.Workbook()
    build(wb)
    wb.save(tmp_path / "ref.xlsx")
    rid = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint.regions[0].id
    ironxl.amend(tmp_path / "b.ixl", {"region_policies": {rid: {"expansion": "authorized", "absence": "remove"}}})
    (tmp_path / "d.csv").write_text(",".join(header) + "\n" + "".join(",".join(map(str, r)) + "\n" for r in records))
    p = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026", out=tmp_path / "plan.json")
    try:
        out = ironxl.recreate(p, tmp_path / "out.xlsx", allow_partial=True, backends=[]).output_path
    except VerificationError as exc:                            # what the planner did is not the point here
        out = Path(exc.details["quarantine"])

    def placement(name, *cells):           # placement of the output with cells (part, regex, xml) written by hand
        src = out
        for i, (part, old_re, new) in enumerate(cells):
            with zipfile.ZipFile(src) as z:
                old = re.search(old_re, z.read(part).decode()).group(0)
            _mutate(src, src := tmp_path / f"{name}{i}.xlsx", part, old, new)
        return {c.id: c for c in ironxl.verify(src, plan=tmp_path / "plan.json", backends=[]).checks}["placement"]
    return placement


def test_a_running_value_keeps_its_pattern_through_a_new_row(tmp_path):
    def build(wb):
        ws = wb.active
        ws.title = "Stock"
        ws["A1"] = "Stock valuation FY2025"
        ws.append([])
        ws.append(["Item", "Category", "Qty", "Unit cost", "Value", "Running value"])
        for i, (s, c, q, u) in enumerate([("Hammer", "Tools", 10, 5.5), ("Saw", "Tools", 4, 12.0),
                                          ("Bolt", "Parts", 100, 0.35), ("Nut", "Parts", 40, 1.2)], start=4):
            ws.append([s, c, q, u, f"=C{i}*D{i}", f"=SUM(F{i - 1},E{i})"])
        ws.append(["Total", None, "=SUM(C4:C7)", None, "=SUM(E4:E7)", "=F7"])
    check = _placed(tmp_path, build, ["Item", "Category", "Qty", "Unit cost"],
                    [["Hammer", "Tools", 12, 5.5], ["Saw", "Tools", 3, 12.5], ["Drill", "Tools", 1, 100],
                     ["Bolt", "Parts", 90, 0.35], ["Nut", "Parts", 45, 1.25]])
    f7 = r"<f>SUM\(F\d+,E7\)</f>"
    assert check("chain", ("xl/worksheets/sheet1.xml", f7, "<f>SUM(F6,E7)</f>")).status == "pass"
    bad = check("skip", ("xl/worksheets/sheet1.xml", f7, "<f>SUM(F5,E7)</f>"))                 # Bolt skips Drill
    assert bad.status == "fail" and "Stock!F7" in bad.items[0], bad.items


def test_a_group_total_covers_exactly_its_group(tmp_path):
    def build(wb):
        ws = wb.active
        ws.title = "Payroll"
        ws["A1"] = "Payroll FY2025"
        ws.append([])
        ws.append(["Employee ID", "Name", "Department", "Salary"])
        for e in [("E001", "Alice", "Finance", 90000), ("E002", "Bob", "Finance", 75000), ("E003", "Carol", "Sales", 80000),
                  ("E004", "Dan", "Sales", 65000), ("E005", "Eve", "IT", 95000), ("E006", "Frank", "IT", 70000)]:
            ws.append(list(e))
        ws.append(["Total", None, None, "=SUM(D4:D9)"])
        sm = wb.create_sheet("Summary")
        for r in [["Department", "Salary"], ["Finance", "=SUM(Payroll!D4:D5)"], ["Sales", "=SUM(Payroll!D6:D7)"],
                  ["IT", "=SUM(Payroll!D8:D9)"]]:
            sm.append(r)
    check = _placed(tmp_path, build, ["Employee ID", "Name", "Department", "Salary"],
                    [["E001", "Alice", "Finance", 91000], ["E002", "Bob", "Finance", 76000], ["E003", "Carol", "Sales", 81000],
                     ["E004", "Dan", "Sales", 66000], ["E005", "Eve", "IT", 96000], ["E006", "Frank", "IT", 71000],
                     ["E010", "Jon", "Finance", 60000]])
    grown = ("xl/worksheets/sheet2.xml", r"<f>SUM\(Payroll!D4:D\d+\)</f>", "<f>SUM(Payroll!D4:D6)</f>")
    assert check("grown", grown).status == "pass"
    stale = check("stale", grown[:2] + ("<f>SUM(Payroll!D4:D5)</f>",))
    assert stale.status == "fail", stale.items                  # the block total missed the joiner
    moved = check("moved", grown, ("xl/worksheets/sheet1.xml", r'<c r="C7"[^>]*>.*?</c>',
                                   '<c r="C7" t="inlineStr"><is><t>IT</t></is></c>'))   # Carol to IT, left among Sales
    assert moved.status == "fail", moved.items


def test_a_running_total_in_a_grouped_list_is_not_a_group_total(tmp_path):
    def build(wb):                               # =SUM($E$4:E5) in the list's own rows reads Tools' block by position
        ws = wb.active
        ws.title = "Stock"
        ws["A1"] = "Stock valuation FY2025"
        ws.append([])
        ws.append(["Item", "Category", "Qty", "Unit cost", "Value", "Cumulative value"])
        for i, (s, c, q, u) in enumerate([("Hammer", "Tools", 10, 5.5), ("Saw", "Tools", 4, 12.0), ("Bolt", "Parts", 100, 0.35),
                                          ("Nut", "Parts", 40, 1.2), ("Washer", "Parts", 7, 9.99)], start=4):
            ws.append([s, c, q, u, f"=C{i}*D{i}", f"=SUM($E$4:E{i})"])
        ws.append(["Total", None, "=SUM(C4:C8)", None, "=SUM(E4:E8)", None])
    check = _placed(tmp_path, build, ["Item", "Category", "Qty", "Unit cost"],
                    [["Hammer", "Tools", 12, 5.5], ["Saw", "Tools", 3, 12.5], ["Bolt", "Parts", 90, 0.35],
                     ["Nut", "Parts", 45, 1.25], ["Rivet", "Parts", 2, 49.0], ["Drill", "Tools", 1, 100]])
    c = check("as_written")
    assert c.status == "pass", c.items


# --- round 10: a wrong plan, resealed and written by the real writer, must still fail --------------------------

def _forge(tmp_path, plan, name, mutate, backends=()):
    """What a buggy planner would hand the writer: the plan's operations changed, resealed, written for real."""
    import copy
    from ironxl.ir.plan_integrity import seal
    from ironxl.writer.recreate import execute
    p2 = copy.deepcopy(plan)
    for a in ("_bundle", "_tables", "_history"):
        setattr(p2, a, getattr(plan, a))
    mutate(p2.operations)
    seal(p2)
    execute(p2, plan._bundle, tmp_path / f"{name}.xlsx", overwrite=True)
    return ironxl.verify(tmp_path / f"{name}.xlsx", plan=p2, backends=list(backends))


def _op(ops, **kw):
    return next(o for o in ops if all(o.get(k) == v for k, v in kw.items()))


@pytest.fixture(scope="module")
def statement(tmp_path_factory):
    """A trial balance (records, grouped by category) and an income statement of two linked sections; a name,
    a format, a validation and a chart read the whole balance column. One new expense account arrives."""
    return _statement(tmp_path_factory.mktemp("statement"), {"expansion": "authorized"}, "Software,Expense,12345678912\n")


@pytest.fixture(scope="module")
def statement_rm(tmp_path_factory):
    """The same, with absent accounts removed by an approved policy, and every account still in the source."""
    return _statement(tmp_path_factory.mktemp("statement_rm"), {"absence": "remove"}, "")


def _statement(d, policy, extra):
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TB"
    ws["A1"] = "Trial balance FY2025"
    ws["A2"] = "Amounts in IDR"
    ws.append(["Account", "Category", "Balance"])
    accts = [("Sales", "Revenue", 812_345_678_901), ("Services", "Revenue", 210_987_654_321),
             ("COGS", "Expense", 401_234_567_890), ("Salaries", "Expense", 150_123_456_789),
             ("Rent", "Expense", 40_111_222_333)]
    for a in accts:
        ws.append(list(a))
    ws.append(["Total", None, "=SUM(C4:C8)"])
    dv = DataValidation(type="list", formula1='"Revenue,Expense"')
    dv.add("B4:B8")
    ws.add_data_validation(dv)
    ws.conditional_formatting.add("C4:C8", CellIsRule(operator="lessThan", formula=["0"],
                                                      fill=PatternFill("solid", fgColor="FFC7CE")))
    wb.defined_names["Balances"] = DefinedName("Balances", attr_text="TB!$C$4:$C$8")
    ch = BarChart()
    ch.add_data(Reference(ws, min_col=3, min_row=4, max_row=8))
    ws.add_chart(ch, "F3")
    st = wb.create_sheet("Income Statement")
    st["A1"], st["A2"] = "Income statement", "For the year ended December 31, 2025"
    st["A4"] = "Revenue"
    st["A5"], st["B5"], st["A6"], st["B6"] = "Sales", "=TB!C4", "Services", "=TB!C5"
    st["A7"], st["B7"] = "Total revenue", "=SUM(B5:B6)"
    st["A9"] = "Expenses"
    for i, a in enumerate(["COGS", "Salaries", "Rent"]):
        st.cell(10 + i, 1, a)
        st.cell(10 + i, 2, f"=TB!C{6 + i}")
    st["A13"], st["B13"] = "Total expenses", "=SUM(B10:B12)"
    st["A15"], st["B15"] = "Net income", "=B7-B13"
    wb.save(d / "ref.xlsx")
    rid = ironxl.learn(d / "ref.xlsx", out=d / "b.ixl").blueprint.regions[0].id
    ironxl.amend(d / "b.ixl", {"region_policies": {rid: policy}})
    (d / "tb.csv").write_text("Account,Category,Balance\n" + "".join(
        f"{a},{c},{v + 1000}\n" for a, c, v in accts) + extra)
    plan = ironxl.plan(d / "b.ixl", [d / "tb.csv"], period="2026")
    assert plan.status == "ready", [e.message for e in plan.exceptions]
    return plan


def test_the_statement_plan_as_planned_verifies(statement, tmp_path):
    rep = _forge(tmp_path, statement, "as_planned", lambda ops: None)
    assert rep.status in ("verified", "review_required") and not any(c.status == "fail" for c in rep.checks), \
        [(c.id, c.items[:2]) for c in rep.checks if c.status == "fail"]


def test_a_new_statement_line_in_a_section_that_cannot_take_it_fails(statement, tmp_path):
    def wrong_section(ops):          # Software (an expense) added at the end of Revenue instead of Expenses
        i = _op(ops, op="insert_rows", sheet="Income Statement")
        rev = next(r.id for r in statement._bundle.blueprint.regions if "revenue" in r.id)
        i.update(at=7, exemplar_row=6, region_id=rev,
                 extensions=[{"col_hi": 2, "col_lo": 1, "count": 1, "first": 5, "last": 6, "sheet": "Income Statement"}])
        _op(ops, op="set_value", sheet="Income Statement", cell="A13").update(row=7, cell="A7")
        _op(ops, op="link_formula", sheet="Income Statement").update(row=7, from_row=6)
    c = _checks(_forge(tmp_path, statement, "wrong_section", wrong_section))["placement"]
    assert c.status == "fail" and "Revenue" in c.items[0], c.items


@pytest.mark.parametrize("sheet,readers", [("TB", ["TB!C10", "name balances", "cf ", "dv ", "chart "]),
                                           ("Income Statement", ["Income Statement!B14"])])
def test_totals_names_formats_and_charts_not_extended_over_new_rows_fail(statement, tmp_path, sheet, readers):
    def no_extension(ops):
        _op(ops, op="insert_rows", sheet=sheet)["extensions"] = []
    c = _checks(_forge(tmp_path, statement, "no_ext", no_extension))["placement"]
    assert c.status == "fail" and all(any(i.startswith(r) for i in c.items) for r in readers), [i[:30] for i in c.items]


def test_a_title_left_at_the_old_period_fails(statement, tmp_path):
    def stale_title(ops):
        ops.remove(_op(ops, op="set_value", sheet="TB", cell="A1"))
    c = _checks(_forge(tmp_path, statement, "stale_title", stale_title))["historical_provenance"]
    assert c.status == "fail" and c.items[0].startswith("TB!A1"), c.items


@pytest.fixture(scope="module")
def annual(tmp_path_factory):
    """The annual report of the bundled example: a FY2024 comparative column, period headers and titles."""
    d = tmp_path_factory.mktemp("annual")
    G.write_csv(d / "tb_2026_full.csv", *G.tb_2026_rows(include_insurance=True))
    G.write_csv(d / "monthly_2026.csv", *G.monthly_2026_rows())
    regions = ironxl.learn(G.annual_report(d / "reference.xlsx"), out=d / "b.ixl").blueprint.regions
    tb, mon = (next(r.id for r in regions if r.sheet == s) for s in ("TB", "Monthly"))
    ironxl.amend(d / "b.ixl", {"aliases": {tb: {"Office Rent": "Rent"}},             # examples/annual_report's rules
                               "region_policies": {tb: {"expansion": "authorized"}, mon: {"absence": "remove"}},
                               "historical": {f"{r.id}:fy2024": {"policy": "rollforward"} for r in regions
                                              if r.sheet == "Income Statement"}})
    plan = ironxl.plan(d / "b.ixl", [d / "tb_2026_full.csv", d / "monthly_2026.csv"], period="2026")
    assert plan.status == "ready"
    return plan


def test_a_comparative_column_filled_from_current_data_fails(annual, tmp_path):
    tb = next(t for t in annual._tables if t.name.startswith("tb"))
    recs = dict(zip(tb.lines, tb.rows))
    line = {e.key: e.line for e in annual.ledger if e.table == tb.name}

    def current(ops):                # FY2025 comparatives taken from the FY2026 table, provenance and all
        for o in ops:
            pv = o.get("provenance")
            if o["op"] == "set_value" and pv and pv.get("source") == "reference":
                label = annual._bundle.blueprint.cells and next(
                    x.value for x in annual._bundle.blueprint.cells if x.sheet == o["sheet"] and x.row == o["row"]
                    and x.col == 1)
                if label in line:
                    o["value"] = str(Decimal(str(recs[line[label]]["amount"])).normalize())
                    o["provenance"] = {"source": "table", "table": tb.name, "line": line[label], "field": "balance",
                                       "period": pv["period"], "key": label, "sign": 1}
    c = _checks(_forge(tmp_path, annual, "current", current))["historical_provenance"]
    assert c.status == "fail" and any("not as FY2025 history" in i for i in c.items), c.items


@pytest.mark.parametrize("cells", [[("Income Statement", "B3")], [("TB", "A1"), ("Monthly", "A1"),
                                                                    ("Income Statement", "A2")]])
def test_period_headers_and_titles_left_unrolled_fail(annual, tmp_path, cells):
    def keep(ops):
        for s, a in cells:
            ops.remove(_op(ops, op="set_value", sheet=s, cell=a))
    c = _checks(_forge(tmp_path, annual, "keep", keep))["historical_provenance"]
    assert c.status == "fail" and {i.split(":")[0] for i in c.items if "should name" in i} == \
        {f"{s}!{a}" for s, a in cells}, c.items


def test_values_agree_to_a_thousandth_of_a_unit_in_the_billions():
    assert not _same(1_842_235_235_129, 1_842_235_236_129)          # one thousand off: 5e-10 relative
    assert not _same(428_876_320_869.0, 428_876_321_269.0)
    assert _same(0.1 + 0.2, 0.3) and _same(1e15 + 0.125, 1e15) and _same(0.0, 1e-10)


def test_a_chart_reading_one_groups_block_must_take_its_new_member(tmp_path):
    def build(wb):
        ws = wb.active
        ws.title = "Payroll"
        ws["A1"] = "Payroll FY2025"
        ws.append([])
        ws.append(["Employee ID", "Name", "Department", "Salary"])
        for e in [("E001", "Alice", "Finance", 90000), ("E002", "Bob", "Finance", 75000),
                  ("E003", "Carol", "Sales", 80000), ("E004", "Dan", "Sales", 65000)]:
            ws.append(list(e))
        ws.append(["Total", None, None, "=SUM(D4:D7)"])
        ch = BarChart()
        ch.add_data(Reference(ws, min_col=4, min_row=4, max_row=5))
        ws.add_chart(ch, "G3")
    check = _placed(tmp_path, build, ["Employee ID", "Name", "Department", "Salary"],
                    [["E001", "Alice", "Finance", 91000], ["E002", "Bob", "Finance", 76000],
                     ["E003", "Carol", "Sales", 81000], ["E004", "Dan", "Sales", 66000], ["E010", "Jon", "Finance", 1]])
    series = ("xl/charts/chart1.xml", r"'Payroll'!\$D\$4:\$D\$\d", "'Payroll'!$D$4:$D$6")
    assert check("grown", series).status == "pass"
    stale = check("stale", series[:2] + ("'Payroll'!$D$4:$D$5",))
    assert stale.status == "fail" and stale.items[0].startswith("chart"), stale.items


def test_ratings_that_read_alike_are_deleted_by_their_own_text(tmp_path):
    wb = openpyxl.Workbook()
    for r in [["Ratings FY2025"], [], ["Rating", "Exposure"], ["AA+", 10], ["AA", 20], ["AA-", 30], ["BBB", 40],
              ["Total", "=SUM(B4:B7)"]]:
        wb.active.append(r)
    wb.save(tmp_path / "ref.xlsx")
    rid = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint.regions[0].id
    ironxl.amend(tmp_path / "b.ixl", {"region_policies": {rid: {"absence": "remove"}}})
    (tmp_path / "d.csv").write_text("rating,exposure\nAA+,11\nAA,21\nBBB,41\n")      # AA- has gone
    p = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026", out=tmp_path / "plan.json")
    assert [o["at"] for o in p.operations if o["op"] == "delete_rows"] == [6]
    rep = ironxl.verify(ironxl.recreate(p, tmp_path / "out.xlsx", backends=[], allow_partial=True).output_path,
                        plan=tmp_path / "plan.json", backends=[])
    assert _checks(rep)["deletions"].status == "pass" and rep.status != "failed", rep.human()


def test_a_remaining_balance_grows_with_its_region():
    ext = {"sheet": "S", "first": 4, "last": 6, "col_lo": 2, "col_hi": 2, "count": 1}
    e = [Edit("S", 7, 1, (ext,))]
    assert translate_structural("=SUM(B4:$B$6)", "S", e, 4) == "=SUM(B4:$B$7)"      # from its own row
    assert translate_structural("=SUM(B6:$B$6)", "S", e, 6) == "=SUM(B6:$B$7)"      # the last one too
    assert translate_structural("=SUM($B$4:B6)", "S", e, 6) == "=SUM($B$4:B6)"      # a running total: as before
    with pytest.raises(ShadowUnsupported):
        translate_structural("=SUM($B$5:$B$6)", "S", e, 5)                        # not from its own row


def test_many_edits_compose_into_one_row_map(monkeypatch):
    import random
    SH = importlib.import_module("ironxl.verify.shadow")
    rnd = random.Random(7)
    for _ in range(400):             # the composed map gives what the edits give one by one
        eds = []
        for _ in range(rnd.randint(1, 6)):
            at = rnd.randint(2, 30)
            ext = ({"sheet": "S", "first": rnd.randint(1, at - 1), "last": at - 1, "col_lo": 1, "col_hi": 3,
                    "count": 2},) if rnd.random() < 0.3 else ()
            eds.append(Edit(rnd.choice("ST"), at, 2, ext) if rnd.random() < 0.5 else
                       Edit(rnd.choice("ST"), rnd.randint(1, 30), -rnd.randint(1, 3)))
        a, b, home = rnd.randint(1, 35), rnd.randint(1, 35), rnd.choice([None, rnd.randint(1, 35)])
        for f in (f"=SUM(B{a}:$C${b})+T!D{a}", f"=SUM({a}:{b})", f"=SUM($B{min(a, b)}:B{max(a, b)})"):
            def run(E):
                try:
                    return translate_structural(f, "S", E, home)
                except ShadowUnsupported:
                    return "unsupported"
            assert run(list(eds)) == run(SH.Edits(eds)), (f, home, eds)
        assert SH.translate_sqref(f"B{min(a, b)}:C{max(a, b)}", "S", list(eds)) == \
            SH.translate_sqref(f"B{min(a, b)}:C{max(a, b)}", "S", SH.Edits(eds)) if not any(
                x.extensions for x in eds) else True
    calls = []
    real = SH._shift_span
    monkeypatch.setattr(SH, "_shift_span", lambda *a, **k: calls.append(a) or real(*a, **k))
    many = SH.Edits(Edit("S", 3000 - 2 * i, -1) for i in range(1000))    # 1,000 scattered absences, bottom up
    assert translate_structural("SUM(S!B5:B3001)+S!C2999", "X", many) == "SUM(S!B5:B2001)+S!C2000" and not calls


# --- round 11 -----------------------------------------------------------------------------------------------

def _sound(rep):                     # every check passes but the ones that need a calculation engine
    return all(c.status == "pass" for c in rep.checks if c.id not in ("calculation", "new_errors"))


def _payroll(wb, summary):
    ws = wb.active
    ws.title = "Payroll"
    ws["A1"] = "Payroll FY2025"
    ws.append([])
    ws.append(["Employee", "Department", "Salary"])
    for e in [("Ann", "Engineering", 120), ("Bob", "Engineering", 110), ("Dee", "Sales", 90), ("Eve", "Sales", 85),
              ("Fay", "Operations", 70)]:
        ws.append(list(e))
    ws.append(["Total", None, "=SUM(C4:C8)"])
    sm = wb.create_sheet("Summary")
    for r in [["Department", "Salary"], ["Engineering", "=SUM(Payroll!C4:C5)"], ["Sales", "=SUM(Payroll!C6:C7)"],
              ["Operations", summary]]:
        sm.append(r)


_HAL = [["Ann", "Engineering", 125], ["Bob", "Engineering", 115], ["Dee", "Sales", 93], ["Eve", "Sales", 88],
        ["Fay", "Operations", 72], ["Hal", "Operations", 65]]


def test_a_one_person_group_block_must_take_its_new_member(tmp_path):
    check = _placed(tmp_path, lambda wb: _payroll(wb, "=SUM(Payroll!C8:C8)"), ["Employee", "Department", "Salary"],
                    _HAL)
    ops = ("xl/worksheets/sheet2.xml", r"<f>SUM\(Payroll!C8:C\d+\)</f>")
    assert check("grown", ops + ("<f>SUM(Payroll!C8:C9)</f>",)).status == "pass"
    stale = check("stale", ops + ("<f>SUM(Payroll!C8:C8)</f>",))
    assert stale.status == "fail" and stale.items[0].startswith("Summary!B4"), stale.items


def test_one_cell_of_a_one_person_group_is_left_for_review_when_the_group_grows(tmp_path):
    check = _placed(tmp_path, lambda wb: _payroll(wb, "=ROUND(Payroll!C8,0)"), ["Employee", "Department", "Salary"],
                    _HAL)            # (a plain =Payroll!C8 is learned as a mirror line, and mirrored as such)
    c = check("as_written")
    assert c.status == "warn" and c.items[0].startswith("Summary!B4"), c.items


@pytest.mark.parametrize("cell,value", [("TB!C10", "1839900"),                    # a total typed as its value
                                        ("Income Statement!B14", "600000"),       # a section total typed wrong
                                        ("Income Statement!B16", "1"),            # net income typed
                                        ("Income Statement!A12", "Insurance"),    # a statement label renamed
                                        ("TB!A2", "Amounts in IDR thousands")])   # a title that is no period label
def test_a_planned_value_only_where_the_reference_holds_data(statement, tmp_path, cell, value):
    sheet, a1 = cell.rsplit("!", 1)
    r, c = split_cell(a1)

    def write(ops):
        ops.append({"op": "set_value", "sheet": sheet, "row": r, "col": c, "cell": a1, "value": value,
                    "type": "text" if a1[0] == "A" else "number", "reason": "x"})
    p = _checks(_forge(tmp_path, statement, "typed", write))["cell_parity"]
    assert p.status == "fail" and any(i.startswith(cell) and "planned value" in i for i in p.items), p.items


def test_a_comparative_cited_from_another_records_row_fails(annual, tmp_path):
    def swap(ops):                   # Rent's FY2025 comparative is Salaries', and the reverse, provenance and all
        a, b = _op(ops, op="set_value", sheet="Income Statement", cell="C16"), \
            _op(ops, op="set_value", sheet="Income Statement", cell="C17")
        a["value"], b["value"], a["provenance"], b["provenance"] = b["value"], a["value"], b["provenance"], a["provenance"]
    c = _checks(_forge(tmp_path, annual, "swap", swap))["historical_provenance"]
    assert c.status == "fail" and any("not of this line's record" in i for i in c.items), c.items


def test_a_comparative_from_history_must_be_the_lines_own_record(tmp_path):
    plan = _actuals(tmp_path)
    assert plan.status == "ready" and _sound(_forge(tmp_path, plan, "right", lambda ops: None))

    def swap(ops):
        a, b = _op(ops, op="set_value", cell="C4"), _op(ops, op="set_value", cell="C5")
        a["value"], b["value"], a["provenance"], b["provenance"] = b["value"], a["value"], b["provenance"], a["provenance"]
    c = _checks(_forge(tmp_path, plan, "swap", swap))["historical_provenance"]
    assert c.status == "fail" and "Actuals!C4" in c.items[0] and "'Grants'" in c.items[0], c.items


def test_a_statement_line_deleted_while_its_record_is_in_the_source_fails(statement_rm, tmp_path):
    def drop_rent(ops):              # the Income Statement's Rent line removed; Rent is still in the TB data
        ops.insert(0, {"op": "delete_rows", "sheet": "Income Statement", "at": 12, "count": 1, "reason": "absent",
                       "region_id": next(r.id for r in statement_rm._bundle.blueprint.regions if "expenses" in r.id),
                       "authorized_cells": [{"cell": "Income Statement!A12"}, {"cell": "Income Statement!B12"}]})
    assert _sound(_forge(tmp_path, statement_rm, "as_planned", lambda ops: None))
    c = _checks(_forge(tmp_path, statement_rm, "drop_rent", drop_rent))["deletions"]
    assert c.status == "fail" and "('Rent') deleted although the source still contains" in c.items[0], c.items


def test_a_total_over_the_header_and_the_rows_must_take_new_rows(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TB"
    ws["A1"] = "Trial balance FY2025"
    ws.append([])
    ws.append(["Account", "Category", "Balance"])
    for a in [("Sales", "Revenue", 900), ("Rent", "Expense", 40), ("Wages", "Expense", 150)]:
        ws.append(list(a))
    ws.append(["Total", None, "=SUM(C3:C6)"])                     # the header row read too
    wb.save(tmp_path / "ref.xlsx")
    rid = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint.regions[0].id
    ironxl.amend(tmp_path / "b.ixl", {"region_policies": {rid: {"expansion": "authorized"}}})
    (tmp_path / "d.csv").write_text("Account,Category,Balance\nSales,Revenue,1\nRent,Expense,2\nWages,Expense,3\n"
                                    "Software,Expense,4\n")
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    assert _sound(_forge(tmp_path, plan, "right", lambda ops: None))

    def no_extension(ops):
        _op(ops, op="insert_rows")["extensions"] = []
    c = _checks(_forge(tmp_path, plan, "short", no_extension))["placement"]
    assert c.status == "fail" and c.items[0].startswith("TB!C8") and "header/blank" in c.items[0], c.items


@pytest.mark.parametrize("chain", ["B4+B5+B6+B7", "SUM(B4,B5,B6,B7)", "B7+B6+B5+B4"])
def test_a_total_adding_every_row_one_by_one_must_take_new_rows(tmp_path, monkeypatch, chain):
    import ironxl.writer.ooxml as W
    real = W.translate_formula_structural

    def lax(*a, **k):                # a writer that does not refuse a chain running into the new row
        res = real(*a, **k)
        res.unsupported = [u for u in res.unsupported if "read in a chain" not in u]
        return res
    monkeypatch.setattr(W, "translate_formula_structural", lax)

    def build(wb):
        ws = wb.active
        ws.title = "Costs"
        ws["A1"], ws["A3"], ws["B3"] = "Staff costs FY2025", "Item", "Amount"
        for i, (a, v) in enumerate([("Wages", 100), ("Tax", 20), ("Pension", 10), ("Health", 5)], 4):
            ws.cell(i, 1, a)
            ws.cell(i, 2, v)
        ws["A8"], ws["B8"] = "Total", f"={chain}"
    check = _placed(tmp_path, build, ["Item", "Amount"],
                    [["Wages", 110], ["Tax", 21], ["Pension", 11], ["Health", 6], ["Car", 7]])
    total = ("xl/worksheets/sheet1.xml", r'<c r="B9"[^>]*><f>[^<]*</f>(<v>[^<]*</v>)?</c>')
    assert check("grown", total + (f'<c r="B9"><f>{chain}+B8</f></c>',)).status == "pass"
    short = check("short", total + (f'<c r="B9"><f>{chain}</f></c>',))
    assert short.status == "fail" and short.items[0].startswith("Costs!B9"), short.items


@pytest.mark.parametrize("line", ["VLOOKUP(A{i},TB!$A$4:$C$7,3,FALSE)", "INDEX(TB!$C$4:$C$7,MATCH(A{i},TB!$A$4:$A$7,0))",
                                  "SUMIF(TB!$A:$A,A{i},TB!$C:$C)"])
@pytest.mark.parametrize("policy,data", [({"expansion": "authorized"}, "Rent,Expense,3\nSalaries,Expense,4\n"
                                          "Software,Expense,5\n"),           # a new account: no line reads it
                                         ({"absence": "remove"}, "Salaries,Expense,4\n")])   # Rent's line, no Rent
def test_a_statement_read_by_key_must_read_every_record(tmp_path, line, policy, data):
    wb = openpyxl.Workbook()
    tb = wb.active
    tb.title = "TB"
    tb["A1"] = "Trial balance FY2025"
    tb.append([])
    tb.append(["Account", "Type", "Amount"])
    for t in [("Sales", "Revenue", 500), ("Consulting", "Revenue", 120), ("Rent", "Expense", 36),
              ("Salaries", "Expense", 150)]:
        tb.append(list(t))
    tb["A8"], tb["C8"] = "Total", "=SUM(C4:C7)"
    pl = wb.create_sheet("PL")
    pl["A1"], pl["A9"], pl["B9"] = "P&L FY2025", "Net", "=B3+B4-B6-B7"
    for i, a in [(3, "Sales"), (4, "Consulting"), (6, "Rent"), (7, "Salaries")]:
        pl.cell(i, 1, a)
        pl.cell(i, 2, "=" + line.format(i=i))
    wb.save(tmp_path / "ref.xlsx")
    rid = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint.regions[0].id
    ironxl.amend(tmp_path / "b.ixl", {"region_policies": {rid: policy}})
    (tmp_path / "d.csv").write_text("Account,Type,Amount\nSales,Revenue,1\nConsulting,Revenue,2\n" + data)
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    plan.status, plan.exceptions = "ready", [e for e in plan.exceptions if e.severity == "info"]  # a planner that missed it
    c = _checks(_forge(tmp_path, plan, "lines", lambda ops: None))["placement"]
    assert c.status == "warn" and any(("'software' has no line" if "expansion" in policy else "'rent', no longer")
                                      in i for i in c.items), c.items


# --- round 12 -----------------------------------------------------------------------------------------------

def _actuals(tmp_path, policy="rollforward", data="Revenue,1180\nGrants,300\nStaff,640\n", period="2026",
             expansion=False):
    """Actuals by line with an FY2024 comparative (its policy given); FY2025 history supplied when rolling."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Actuals"
    ws["A1"], ws["A2"] = "Actuals FY2025", "Amounts in USD"
    ws.append(["Line", "Actual", "FY2024"])
    for line, a, h in [("Revenue", 1050, 900), ("Grants", 280, 310), ("Staff", 620, 560)]:
        ws.append([line, a, h])
    ws.append(["Total", "=SUM(B4:B6)", "=SUM(C4:C6)"])
    wb.save(tmp_path / "ref.xlsx")
    rid = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint.regions[0].id
    ironxl.amend(tmp_path / "b.ixl", {"historical": {f"{rid}:fy2024": {"policy": policy}},
                                      "region_policies": {rid: {"expansion": "authorized"}} if expansion else {}})
    (tmp_path / "a26.csv").write_text("Line,Actual\n" + data)
    (tmp_path / "a25.csv").write_text("Line,Actual\nRevenue,1050\nGrants,280\nStaff,620\n")
    return ironxl.plan(tmp_path / "b.ixl", [tmp_path / "a26.csv"], period=period,
                       history={"2025": [tmp_path / "a25.csv"]} if period != "2025" else None)


def _ready(plan):                    # a planner that saw nothing to review
    plan.status, plan.exceptions = "ready", []
    plan.expected = dict(plan.expected or {}, missing_cells=[])


@pytest.fixture(scope="module")
def contra(tmp_path_factory):
    """Revenue lines linked positively but for a contra line (Returns =-TB!C5); a new Revenue account arrives."""
    d = tmp_path_factory.mktemp("contra")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TB"
    ws["A1"], ws["A2"] = "Trial balance FY2025", "Amounts in USD"
    ws.append(["Account", "Category", "Balance"])
    for a in [("Sales", "Revenue", 900), ("Returns", "Revenue", 30), ("Services", "Revenue", 210),
              ("COGS", "Expense", 400), ("Rent", "Expense", 40)]:
        ws.append(list(a))
    st = wb.create_sheet("IS")
    for r in [["Income statement FY2025"], ["Revenue"], ["Sales", "=TB!C4"], ["Returns", "=-TB!C5"],
              ["Services", "=TB!C6"], ["Net revenue", "=SUM(B3:B5)"], [], ["COGS", "=TB!C7"], ["Rent", "=TB!C8"],
              ["Net income", "=B6-SUM(B8:B9)"]]:
        st.append(r)
    wb.save(d / "ref.xlsx")
    rid = ironxl.learn(d / "ref.xlsx", out=d / "b.ixl").blueprint.regions[0].id
    ironxl.amend(d / "b.ixl", {"region_policies": {rid: {"expansion": "authorized"}}})
    (d / "tb.csv").write_text("Account,Category,Balance\nSales,Revenue,905\nReturns,Revenue,31\n"
                              "Services,Revenue,230\nCOGS,Expense,450\nRent,Expense,41\nLicensing,Revenue,50\n"
                              "Travel,Expense,12\n")
    return ironxl.plan(d / "b.ixl", [d / "tb.csv"], period="2026")


@pytest.mark.parametrize("name,after,want", [("Licensing", 5, "pass"),   # after Services (+)
                                             ("Licensing", 4, "warn"),   # after Returns (-): Revenue has both signs
                                             ("Travel", 4, "fail")])     # an expense negated: expenses are all +
def test_a_new_statement_line_takes_the_sign_its_group_links_with(contra, tmp_path, name, after, want):
    def licensing(ops):
        rid = next(r.id for r in contra._bundle.blueprint.regions if r.kind == "mirror" and
                   any(rr.row == after for rr in r.rows))
        ops.insert(0, {"op": "insert_rows", "sheet": "IS", "at": after + 1, "count": 1, "exemplar_row": after,
                       "region_id": rid, "reason": "x",
                       "extensions": [{"sheet": "IS", "first": 3, "last": 5, "col_lo": 1, "col_hi": 2, "count": 1}]})
        ops.append({"op": "set_value", "sheet": "IS", "row": after + 1, "col": 1, "cell": f"A{after + 1}",
                    "value": name, "type": "text", "reason": "x"})
        ops.append({"op": "link_formula", "sheet": "IS", "row": after + 1, "col": 2, "cell": f"B{after + 1}",
                    "from_row": after, "target_row": tb_at, "reason": "x"})
    tb_at = next(o["row"] for o in contra.operations if o["op"] == "set_value" and o["sheet"] == "TB" and
                 o.get("value") == name)
    import copy
    contra_plan = copy.copy(contra)
    _ready(contra_plan)
    c = _checks(_forge(tmp_path, contra_plan, "licensing", licensing))["link_semantics"]
    assert c.status == want and (want == "pass" or "sign -1" in c.items[0]), c.items


def test_a_comparatives_sign_comes_from_the_blueprint_not_the_plan(tmp_path):
    plan = _actuals(tmp_path)

    def flip(sign, value):
        def mutate(ops):
            o = _op(ops, op="set_value", cell="C4")
            o["value"], o["provenance"] = value, dict(o["provenance"], sign=sign)
        return mutate
    for sign, value in [(-1, "-1050"), (1000, "1050000"), (0, "0")]:
        c = _checks(_forge(tmp_path, plan, "flip", flip(sign, value)))["historical_provenance"]
        assert c.status == "fail" and c.items[0].startswith("Actuals!C4"), (sign, c.items)


@pytest.mark.parametrize("policy,period", [("retain", "2026"), ("rollforward", "2025")])
def test_a_retained_comparative_keeps_the_reference_value(tmp_path, policy, period):
    plan = _actuals(tmp_path, policy, "Revenue,1180\nGrants,300\nStaff,640\nTravel,58\n", period, expansion=True)
    assert _sound(_forge(tmp_path, plan, "right", lambda ops: None))
    new = next(o["at"] for o in plan.operations if o["op"] == "insert_rows")

    def write(row, value):
        def mutate(ops):
            ops.append({"op": "set_value", "sheet": "Actuals", "row": row, "col": 3, "cell": f"C{row}",
                        "value": value, "type": "number", "reason": "x"})
        return mutate
    for row, value in [(4, "901"), (new, "555")]:       # an existing comparative changed; a new record's invented
        c = _checks(_forge(tmp_path, plan, "kept", write(row, value)))["historical_provenance"]
        assert c.status == "fail" and c.items[0].startswith(f"Actuals!C{row}: retained comparative"), c.items


@pytest.mark.parametrize("cell,value,typ", [("Income Statement!A2", "For the six months ended June 30, 2026", "text"),
                                            ("TB!A1", "Budget FY2026", "text"), ("TB!A1", "2026", "number")])
def test_a_period_label_changes_only_in_its_periods(statement, tmp_path, cell, value, typ):
    sheet, a1 = cell.rsplit("!", 1)

    def relabel(ops):
        o = _op(ops, op="set_value", sheet=sheet, cell=a1)
        o["value"], o["type"] = value, typ
    c = _checks(_forge(tmp_path, statement, "relabel", relabel))["historical_provenance"]
    assert c.status == "fail" and c.items[0].startswith(cell) and "only in its periods" in c.items[0], c.items


@pytest.mark.parametrize("cell", ["TB!D9", "TB!Z9", "Income Statement!C13"])
def test_a_new_row_takes_planned_values_only_in_its_data_fields(statement, tmp_path, cell):
    sheet, a1 = cell.rsplit("!", 1)
    r, c = split_cell(a1)

    def stray(ops):
        ops.append({"op": "set_value", "sheet": sheet, "row": r, "col": c, "cell": a1, "value": "-905000",
                    "type": "number", "reason": "x"})
    rows = [o["at"] for o in statement.operations if o["op"] == "insert_rows" and o["sheet"] == sheet]
    p = _checks(_forge(tmp_path, statement, "stray", stray))["cell_parity"]
    assert r in rows and p.status == "fail" and p.items[0].startswith(cell), (rows, p.items)


@pytest.mark.skipif(not HAS_FORMULAS, reason="independent engine not installed")
def test_an_unknown_value_left_blank_is_never_verified(tmp_path):
    plan = _actuals(tmp_path, data="Revenue,1180\nGrants,\nStaff,640\n")      # Grants: an explicit null
    assert plan.status != "ready"
    _ready(plan)                     # a planner that forgot it (missing_cells empty)
    assert _forge(tmp_path, plan, "blank", lambda ops: None, backends=["formulas"]).status == "review_required"


def test_a_record_deleted_under_a_composite_key_is_judged_by_its_whole_identity(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "AR"
    for r in [["Receivables FY2025"], [], ["Customer", "Invoice", "Amount"], ["Acme", "INV-1", 100],
              ["Acme", "INV-2", 200], ["Acme", "INV-3", 300], ["Birch", "INV-4", 400], ["Total", None, "=SUM(C4:C7)"]]:
        ws.append(r)
    wb.save(tmp_path / "ref.xlsx")
    rid = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint.regions[0].id
    ironxl.amend(tmp_path / "b.ixl", {"key_fields": {rid: ["key", "invoice"]},
                                      "region_policies": {rid: {"absence": "remove"}}})
    (tmp_path / "ar.csv").write_text("Customer,Invoice,Amount\nAcme,INV-1,110\nAcme,INV-3,300\nBirch,INV-4,400\n")
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "ar.csv"], period="2026")
    assert plan.status == "ready" and [(o["at"], o["count"]) for o in plan.operations if o["op"] == "delete_rows"] \
        == [(5, 1)], [e.message for e in plan.exceptions]
    assert _sound(_forge(tmp_path, plan, "paid", lambda ops: None))      # (Acme, INV-2) paid: Acme is still there

    def wrong(ops):                  # (Acme, INV-3) deleted instead, though INV-3 is still in the source
        o = _op(ops, op="delete_rows")
        o["at"], o["authorized_cells"] = 6, [{"cell": f"AR!{c}6"} for c in "ABC"]
    c = _checks(_forge(tmp_path, plan, "unpaid", wrong))["deletions"]
    assert c.status == "fail" and any("AR row 6 ('Acme')" in i and "still contains" in i for i in c.items), c.items


# --- round 13 -----------------------------------------------------------------------------------------------

@pytest.mark.parametrize("op,cell,src", [("fill_formula", "B16", {}),                   # net income overwritten
                                         ("link_formula", "B16", {"target_row": 6}),
                                         ("link_formula", "B7", {"target_row": 4}),     # a total relinked
                                         ("fill_formula", "B8", {}), ("fill_formula", "B40", {})])   # blank cells
def test_a_formula_is_generated_only_where_the_reference_repeats_one(statement, tmp_path, op, cell, src):
    r, c = split_cell(cell)

    def stray(ops):
        ops.append(dict({"op": op, "sheet": "Income Statement", "row": r, "col": c, "cell": cell, "from_row": 5,
                         "reason": "x"}, **src))
    g = _checks(_forge(tmp_path, statement, "stray", stray))["generated_formulas"]
    assert g.status == "fail" and g.items[0].startswith(f"Income Statement!{cell}: a generated formula over"), g.items


def test_a_record_deleted_while_another_current_input_holds_it_fails(tmp_path):
    _statement(tmp_path, {"absence": "remove"}, "")
    (tmp_path / "a.csv").write_text("Account,Category,Balance\nSales,Revenue,1\nServices,Revenue,2\nCOGS,Expense,3\n")
    (tmp_path / "b.csv").write_text("Account,Category,Balance\nSalaries,Expense,4\nRent,Expense,5\n")
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "a.csv", tmp_path / "b.csv"], period="2026")
    assert any(o["op"] == "delete_rows" for o in plan.operations)
    _ready(plan)                     # a planner that bound only the first input and deleted the second's records
    c = _checks(_forge(tmp_path, plan, "split", lambda ops: None))["deletions"]
    assert c.status == "fail" and any("('Rent') deleted although the source still contains" in i for i in c.items), \
        c.items


def test_a_plan_for_other_blueprint_bytes_fails(tmp_path):
    plan = _statement(tmp_path, {"expansion": "authorized"}, "")
    assert _sound(_forge(tmp_path, plan, "same", lambda ops: None))
    (tmp_path / "b.ixl").write_bytes((tmp_path / "b.ixl").read_bytes() + b"\0")
    c = _checks(_forge(tmp_path, plan, "changed", lambda ops: None))["plan_integrity"]
    assert c.status == "fail" and "bundle bytes changed" in c.detail, c.detail


@pytest.mark.parametrize("approved", [False, True])
def test_a_constant_kept_under_a_rolled_period_label_is_left_for_review(tmp_path, approved):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PL"
    for r in [["Income statement"], [], ["Line", "FY2025"], ["Revenue", 500000], ["Cost of sales", -200000],
              ["Gross profit", "=B4+B5"], ["Overheads", -150000], ["Operating profit", "=B6+B7"], ["Tax", -30000],
              ["Net profit", "=B8+B9"]]:
        ws.append(r)
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    if approved:                     # last year's overheads and tax approved as this year's assumptions
        ironxl.amend(tmp_path / "b.ixl", {"role_overrides": {"PL!B7": "assumption", "PL!B9": "assumption"}})
    (tmp_path / "d.csv").write_text("Line,FY2026\nRevenue,620000\nCost of sales,-250000\n")
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    _ready(plan)
    c = _checks(_forge(tmp_path, plan, "kept", lambda ops: None))["historical_provenance"]
    kept = [i for i in c.items if "kept from the reference" in i]
    assert [i.split(":")[0] for i in kept] == ([] if approved else ["PL!B7", "PL!B9"]), c.items


@pytest.mark.parametrize("gross", [False, True])
def test_a_list_replaced_whole_takes_the_styles_and_formulas_of_its_reference_rows(tmp_path, gross):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tx"
    ws.append(["Transactions FY2025"])
    ws.append([])
    ws.append(["Ref", "Code", "Net"] + (["Gross"] if gross else []))
    for i, (ref, code, net) in enumerate([("T1", "S", 100), ("T2", "R", 50), ("T3", "S", 80)], 4):
        ws.append([ref, code, net] + ([f"=C{i}*1.2"] if gross else []))
        ws.cell(i, 3).fill = PatternFill("solid", fgColor="FFF2CC")
    ws.append(["Total", None, "=SUM(C4:C6)"])
    wb.save(tmp_path / "ref.xlsx")
    rid = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint.regions[0].id
    ironxl.amend(tmp_path / "b.ixl", {"table_bindings": {rid: "d"},
                                      "region_policies": {rid: {"absence": "remove", "expansion": "authorized"}}})
    (tmp_path / "d.csv").write_text("Ref,Code,Net\nT7,S,10\nT8,R,20\nT9,S,30\nT10,R,40\n")    # every row new
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    ops = [o["op"] for o in plan.operations]
    assert "delete_rows" in ops and "insert_rows" in ops, [e.message for e in plan.exceptions]
    c = _checks(_forge(tmp_path, plan, "whole", lambda ops: None))
    assert c["style_parity"].status == "pass" and c["generated_formulas"].status == "pass", \
        (c["style_parity"].items, c["generated_formulas"].items)
    if gross:                        # the same output, the plan naming the total row as the formulas' exemplar
        import copy
        from ironxl.ir.plan_integrity import seal
        p2 = copy.deepcopy(plan)
        for a in ("_bundle", "_tables", "_history"):
            setattr(p2, a, getattr(plan, a))
        for o in p2.operations:
            if "from_reference_row" in o:
                o["from_reference_row"] = 7
        seal(p2)
        g = _checks(ironxl.verify(tmp_path / "whole.xlsx", plan=p2, backends=[]))["generated_formulas"]
        assert g.status == "fail" and "reference row 7 is not a row" in g.items[0], g.items


def test_a_records_label_may_take_its_new_value(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Staff"
    ws.append(["Staff list at 31 December 2025"])
    ws.append([])
    ws.append(["Employee ID", "Name", "Department", "Grade", "FTE"])
    staff = [("E001", "Ann", "Finance", "G1", 1), ("E002", "Bob", "Finance", "G2", 0.5), ("E003", "Cid", "Sales", "G1", 1),
             ("E004", "Dee", "Sales", "G2", 0.8), ("E005", "Eve", "Ops", "G1", 0.6)]
    for e in staff:
        ws.append(list(e))
    ws.append(["Total", None, None, None, "=SUM(E4:E8)"])
    wb.save(tmp_path / "ref.xlsx")
    b = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint
    if not any(f.role == "label" and f.col == 4 for f in b.regions[0].fields):
        pytest.skip("Grade is not learned as a label field")
    (tmp_path / "d.csv").write_text("Employee ID,Name,Department,Grade,FTE\n" + "".join(
        f"{i},{n},{d},{'G3' if i == 'E004' else g},{f + 0.1}\n" for i, n, d, g, f in staff))     # Dee promoted
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    assert any(o["op"] == "set_value" and o["cell"] == "D7" and o["value"] == "G3" for o in plan.operations), \
        [e.message for e in plan.exceptions]
    p = _checks(_forge(tmp_path, plan, "promoted", lambda ops: None))["cell_parity"]
    assert p.status == "pass", p.items


def _named_tb(d, label):
    """A trial balance (code, account name, balance) and a summary reading it by account name: SUMIF on the text
    "Sales", on a typed name, and on a name linked from the balance itself (which follows a rename)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TB"
    ws["A1"] = "Trial balance FY2025"
    ws.append([])
    ws.append(["Code", "Account", "Balance"])
    rows = [("4000", "Sales", 900000), ("4100", "Services", 210000), ("5000", "COGS", 400000),
            ("6000", "Salaries", 150000), ("6100", "Rent", 40000), ("6200", "Utilities", 9800)]
    for r in rows:
        ws.append(list(r))
    ws.append(["Total", None, "=SUM(C4:C9)"])
    s = wb.create_sheet("Summary")
    s["A1"] = "Summary FY2025"
    s["A3"], s["B3"] = "Sales", '=SUMIF(TB!$B$4:$B$9,"Sales",TB!$C$4:$C$9)'
    s["A4"], s["B4"] = "Salaries", "=SUMIF(TB!$B$4:$B$9,A4,TB!$C$4:$C$9)"
    s["A5"], s["B5"] = "=TB!B8", "=SUMIF(TB!$B$4:$B$9,A5,TB!$C$4:$C$9)"
    wb.save(d / "ref.xlsx")
    ironxl.learn(d / "ref.xlsx", out=d / "b.ixl")
    head = "Code,Account,Balance\n" if label else "Code,Balance\n"
    (d / "d.csv").write_text(head + "".join(f"{c},{a + ',' if label else ''}{v + 1000}\n" for c, a, v in rows))
    plan = ironxl.plan(d / "b.ixl", [d / "d.csv"], period="2026")
    _ready(plan)
    return plan


@pytest.mark.parametrize("cell,name,gone", [("B4", "Product sales", "Sales"), ("B7", "Wages", "Salaries"),
                                            ("B4", "SALES", None), ("B8", "Rent and rates", None)])
def test_a_label_formulas_look_up_by_name_keeps_its_name(tmp_path, cell, name, gone):
    plan = _named_tb(tmp_path, True)

    def rename(ops):
        r, c = split_cell(cell)
        ops.append({"op": "set_value", "sheet": "TB", "row": r, "col": c, "cell": cell, "value": name,
                    "type": "text", "reason": "name in the data"})
    c = _checks(_forge(tmp_path, plan, "renamed", rename))["placement"]
    if gone:
        assert c.status == "fail" and any(f"look {gone!r} up by name; it is gone" in i for i in c.items), c.items
    else:                     # a change of case only, or a name the summary takes from the balance itself
        assert c.status == "pass", c.items


def test_a_label_is_written_only_where_the_data_carries_one(tmp_path):
    plan = _named_tb(tmp_path, False)

    def rename(ops):
        ops.append({"op": "set_value", "sheet": "TB", "row": 8, "col": 2, "cell": "B8", "value": "Sales",
                    "type": "text", "reason": "name in the data"})
    assert _sound(_forge(tmp_path, plan, "same", lambda ops: None))
    c = _checks(_forge(tmp_path, plan, "labelled", rename))["cell_parity"]
    assert c.status == "fail" and any("TB!B8: a planned value 'Sales'" in i for i in c.items), c.items


def test_a_constant_typed_as_a_formula_of_numbers_is_kept_under_a_rolled_label(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PL"
    for r in [["Income statement"], [], ["Line", "FY2025"], ["Revenue", 500000], ["Cost of sales", -200000],
              ["Gross profit", "=B4+B5"], ["Overheads", "=-12*12500"], ["Operating profit", "=B6+B7"],
              ["Tax", "=-(20000+10000)"], ["Net profit", "=B8+B9"]]:
        ws.append(r)
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    (tmp_path / "d.csv").write_text("Line,FY2026\nRevenue,620000\nCost of sales,-250000\n")
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    _ready(plan)
    c = _checks(_forge(tmp_path, plan, "kept", lambda ops: None))["historical_provenance"]
    assert [i.split(":")[0] for i in c.items if "kept from the reference" in i] == ["PL!B7", "PL!B9"], c.items


def test_a_record_deleted_while_an_input_relabelled_off_history_holds_it_fails(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TB"
    ws["A1"] = "Trial balance FY2025"
    ws.append([])
    ws.append(["Account", "Balance"])
    for r in [("Sales", 900000), ("Services", 210000), ("COGS", 400000), ("Insurance", 5400), ("Rent", 40000)]:
        ws.append(list(r))
    ws.append(["Total", "=SUM(B4:B8)"])
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    rid = ironxl.inspect(tmp_path / "b.ixl")["regions"][0]["id"]
    ironxl.amend(tmp_path / "b.ixl", {"region_policies": {rid: {"absence": "remove"}}})
    (tmp_path / "tb.csv").write_text("Account,Balance\nSales,905000\nServices,230000\nCOGS,450000\nRent,41000\n")
    (tmp_path / "late.csv").write_text("Account,Balance\nInsurance,6100\n")
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "tb.csv", tmp_path / "late.csv"], period="2026")
    assert any(o["op"] == "delete_rows" for o in plan.operations)
    _ready(plan)
    for i in plan.inputs:
        if i["name"] == "late":
            i["role"] = "prior"           # not a past year's input: what it holds is still this period's
    c = _checks(_forge(tmp_path, plan, "prior", lambda ops: None))["deletions"]
    assert c.status == "fail" and any("'Insurance'" in i and "still contains" in i for i in c.items), c.items


def test_a_plan_verified_against_other_blueprint_bytes_fails(tmp_path):
    from ironxl.ir.plan_integrity import seal
    plan = _statement(tmp_path, {"expansion": "authorized"}, "")
    assert _sound(_forge(tmp_path, plan, "same", lambda ops: None))
    (tmp_path / "b2.ixl").write_bytes((tmp_path / "b.ixl").read_bytes() + b"\0")    # the plan's own file unchanged
    seal(plan)
    ok = ironxl.verify(tmp_path / "same.xlsx", plan=plan, blueprint=tmp_path / "b.ixl")
    assert _checks(ok)["plan_integrity"].status == "pass"
    from ironxl.ir.bundle import load_bundle
    for other in (tmp_path / "b2.ixl", load_bundle(tmp_path / "b2.ixl")):      # a path, or a bundle loaded from it
        c = _checks(ironxl.verify(tmp_path / "same.xlsx", plan=plan, blueprint=other))["plan_integrity"]
        assert c.status == "fail" and "bundle bytes changed" in c.detail, c.detail


def _quarterly(d, title, period):
    """A commission sheet titled for one quarter; the new quarter's sales arrive."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Commission"
    ws["A1"] = title
    ws.append(["Rep", "Sales"])
    for r in [("Jon", 112000), ("Maria", 95000), ("Li", 135000)]:
        ws.append(list(r))
    ws.append(["Total", "=SUM(B3:B5)"])
    wb.save(d / "ref.xlsx")
    ironxl.learn(d / "ref.xlsx", out=d / "b.ixl")
    (d / "d.csv").write_text("Rep,Sales\nJon,104500\nMaria,126000\nLi,70500\n")
    plan = ironxl.plan(d / "b.ixl", [d / "d.csv"], period=period)
    _ready(plan)
    return plan


@pytest.mark.parametrize("period,title,status", [("2026", "Sales commission Q4 2026", "fail"),
                                                 ("2026", None, "warn"),
                                                 ("Q1 2026", "Sales commission Q1 2026", "pass"),
                                                 ("Q1 2026", "Sales commission Q4 2026", "fail"),
                                                 ("Jan 2026", "Sales commission Q1 2026", "pass"),
                                                 ("2026-02", "Sales commission Q2 2026", "fail")])
def test_a_quarter_label_names_the_plans_quarter(tmp_path, period, title, status):
    plan = _quarterly(tmp_path, "Sales commission Q4 2025", period)

    def label(ops):
        ops[:] = [o for o in ops if o.get("cell") != "A1"]
        if title:
            ops.append({"op": "set_value", "sheet": "Commission", "row": 1, "col": 1, "cell": "A1", "value": title,
                        "type": "text", "reason": "period"})
    c = _checks(_forge(tmp_path, plan, "q", label))["historical_provenance"]
    assert c.status == status, c.items


@pytest.mark.parametrize("dated", [False, True])
def test_a_roll_within_the_year_leaves_kept_constants_and_unfed_inputs_for_review(tmp_path, dated):
    import datetime as dt
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CF"
    ws["A1"] = "Cash flow forecast Q1 2026"
    for r in [["Week commencing", dt.date(2026, 1, 5)] if dated else [], ["Line", "W1", "W2", "W3"], ["Opening cash", 125000, "=B8", "=C8"],
              ["Receipts", 42000, 43000, 44000], ["Payments", -30000, -31000, -32000],
              ["Net", "=B5+B6", "=C5+C6", "=D5+D6"], ["Closing cash", "=B4+B7", "=C4+C7", "=D4+D7"], [],
              ["Overdraft limit", 50000]]:
        ws.append(r)
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    (tmp_path / "d.csv").write_text("Line,W1,W2,W3\nReceipts,45000,46000,47000\nPayments,-33000,-34000,-35000\n")
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="Q2 2026")
    _ready(plan)
    if dated:                          # a period cell that is a date: nothing here rolls it
        plan._bundle.blueprint.period.cells.append("CF!B2")
    c = _checks(_forge(tmp_path, plan, "q2", lambda ops: None))["historical_provenance"]
    # the opening balance: a region's input no data feeds; the limit: a typed number outside every region
    assert sorted(i.split(":")[0] for i in c.items if "kept from the reference" in i) == ["CF!B10", "CF!B4"], c.items
    assert any("CF!B2: period date 2026-01-05 where 2026-01-05 does not mark the start or end of a period: left for "
               "review" in i for i in c.items) == dated, c.items


def test_an_error_over_an_input_the_plan_declares_missing_is_left_for_review(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Register"
    ws["A1"] = "Fixed asset register FY2025"
    ws.append([])
    ws.append(["Asset", "Cost", "Life", "Depreciation"])
    for i, (a, cost, life) in enumerate([("FA001", 12000, 4), ("FA002", 9000, 3), ("FA003", 5000, 5)], 4):
        ws.append([a, cost, life, f"=B{i}/C{i}"])
    ws.append(["Total", "=SUM(B4:B6)", None, "=SUM(D4:D6)"])
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    (tmp_path / "d.csv").write_text("Asset,Cost,Life\nFA001,12000,4\nFA003,5500,5\n")     # FA002 still to come
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    assert plan.expected.get("missing_cells"), [e.message for e in plan.exceptions]
    from ironxl.writer.recreate import execute
    execute(plan, plan._bundle, tmp_path / "draft.xlsx", allow_partial=True)       # a draft, as --allow-partial
    rep = ironxl.verify(tmp_path / "draft.xlsx", plan=plan, backends=["formulas"])
    c = _checks(rep)["new_errors"]
    assert c.status == "warn" and any("#DIV/0!" in i for i in c.items), (c.status, c.items)
    assert rep.status == "review_required", rep.human()


def test_a_formula_with_no_cached_value_is_not_covered_and_says_why(tmp_path):
    from ironxl.ir.plan_integrity import seal
    plan = _statement(tmp_path, {"expansion": "authorized"}, "")
    _forge(tmp_path, plan, "cached", lambda ops: None)
    seal(plan)
    src, out = zipfile.ZipFile(tmp_path / "cached.xlsx"), zipfile.ZipFile(tmp_path / "bare.xlsx", "w")
    for i in src.infolist():                 # every cached result of the trial balance dropped
        data = src.read(i)
        out.writestr(i, re.sub(rb"(</f>)<v>[^<]*</v>", rb"\1", data) if i.filename.endswith("sheet1.xml") else data)
    src.close()
    out.close()
    rep = ironxl.verify(tmp_path / "bare.xlsx", plan=plan, backends=["formulas"])
    why = {k: v for e in rep.calc["engines"] for k, v in e["not_covered"].items()}
    assert _checks(rep)["calculation"].status == "warn" and why and set(why.values()) == {"no cached value"}, why


def test_a_pack_of_one_sheet_per_month_rolls_its_years_and_keeps_its_months(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    for i, m in enumerate(("Jan", "Feb", "Mar")):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = m
        ws["A1"] = f"Management accounts {m} 2025"
        ws.append(["Account", "Amount"])
        for a, x in [("Revenue", 80000 + i), ("Costs", -30000 - i)]:
            ws.append([a, x])
        ws.append(["Net profit", "=SUM(B3:B4)"])
    s = wb.create_sheet("Summary")
    s["A1"] = "Q1 2025 summary"
    s.append(["Account", "Jan", "Feb", "Mar"])
    s.append(["Net profit", "=Jan!B5", "=Feb!B5", "=Mar!B5"])
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    files = []
    for i, m in enumerate(("jan", "feb", "mar")):
        (tmp_path / f"tb_{m}_2026.csv").write_text(f"Account,Amount\nRevenue,{90000 + i}\nCosts,{-35000 - i}\n")
        files.append(tmp_path / f"tb_{m}_2026.csv")
    plan = ironxl.plan(tmp_path / "b.ixl", files, period="2026")
    _ready(plan)

    def titles(ops):           # every label rolled by its year alone, as the planner should
        ops[:] = [o for o in ops if o.get("cell") != "A1"]
        for sheet, text in [("Jan", "Management accounts Jan 2026"), ("Feb", "Management accounts Feb 2026"),
                            ("Mar", "Management accounts Mar 2026"), ("Summary", "Q1 2026 summary")]:
            ops.append({"op": "set_value", "sheet": sheet, "row": 1, "col": 1, "cell": "A1", "value": text,
                        "type": "text", "reason": "period"})
    c = _checks(_forge(tmp_path, plan, "pack", titles))["historical_provenance"]
    assert c.status == "pass", c.items

    def jan_on_feb(ops):       # a month moved: the series rolls by its years only
        titles(ops)
        next(o for o in ops if o["sheet"] == "Feb" and o.get("cell") == "A1")["value"] = "Management accounts Jan 2026"
    c = _checks(_forge(tmp_path, plan, "moved", jan_on_feb))["historical_provenance"]
    assert c.status == "fail" and any(i.startswith("Feb!A1") for i in c.items), c.items


def _labelled(d, labels, period):
    """A small sales table under period labels (one per row above it); the new period's sales arrive."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    for text in labels:
        ws.append([text])
    ws.append([])
    ws.append(["Rep", "Sales"])
    top = len(labels) + 3
    for r in [("Jon", 112000), ("Maria", 95000), ("Li", 135000)]:
        ws.append(list(r))
    ws.append(["Total", f"=SUM(B{top}:B{top + 2})"])
    wb.save(d / "ref.xlsx")
    ironxl.learn(d / "ref.xlsx", out=d / "b.ixl")
    (d / "d.csv").write_text("Rep,Sales\nJon,104500\nMaria,126000\nLi,70500\n")
    plan = ironxl.plan(d / "b.ixl", [d / "d.csv"], period=period)
    _ready(plan)
    assert len(plan._bundle.blueprint.period.cells) == len(labels), plan._bundle.blueprint.period.cells

    def relabel(texts):
        def mutate(ops):
            ops[:] = [o for o in ops if not (o.get("col") == 1 and o.get("row", 99) <= len(labels))]
            ops.extend({"op": "set_value", "sheet": "Sales", "row": i, "col": 1, "cell": f"A{i}", "value": t,
                        "type": "text", "reason": "period"} for i, t in enumerate(texts, 1))
        return mutate
    return plan, relabel


@pytest.mark.parametrize("labels,period,texts,status", [
    (["Sales Q4 2025", "Compared with Q3 2025"], "Q1 2026", ["Sales Q1 2026", "Compared with Q4 2025"], "pass"),
    (["Sales Q4 2025", "Compared with Q3 2025"], "Q1 2026", ["Sales Q4 2026", "Compared with Q3 2026"], "fail"),
    (["Sales Oct 2025", "Sales Nov 2025", "Sales Dec 2025"], "Q1 2026",
     ["Sales Jan 2026", "Sales Feb 2026", "Sales Mar 2026"], "pass"),
    (["Sales Oct 2025", "Sales Nov 2025", "Sales Dec 2025"], "Q1 2026",
     ["Sales Oct 2026", "Sales Nov 2026", "Sales Dec 2026"], "fail"),
    (["Sales Q4 2025", "Compared with Q3 2025"], "Jan 2026", ["Sales Q4 2025", "Compared with Q3 2025"], "warn"),
    (["Sales Q4 2025", "Compared with Q3 2025"], "Jan 2026", ["Sales Q1 2026", "Compared with Q4 2025"], "fail"),
    (["Sales Nov 2025", "Sales Dec 2025"], "Mar 2026", ["Sales Feb 2026", "Sales Mar 2026"], "pass"),
    (["Sales Q4 2025", "Sales Q3 2025", "Budget FY2025"], "Q1 2026",       # a year outside its quarters: no step
     ["Sales Q1 2026", "Sales Q4 2025", "Budget FY2025"], "warn"),
    (["Sales Q4 2025", "Sales Q3 2025", "Budget FY2025"], "Q1 2026",
     ["Sales Q1 2026", "Sales Q4 2025", "Budget FY2026"], "fail")])
def test_a_series_of_period_labels_moves_by_the_plans_step(tmp_path, labels, period, texts, status):
    plan, relabel = _labelled(tmp_path, labels, period)
    c = _checks(_forge(tmp_path, plan, "s", relabel(texts)))["historical_provenance"]
    assert c.status == status, c.items


def test_a_comparative_rate_column_mixing_percent_and_zero_is_read_as_the_plan_reads_it(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Rates"
    ws["A1"] = "Margin by line FY2025"
    ws.append([])
    ws.append(["Line", "Margin", "FY2024"])
    for i, (line, a, h) in enumerate([("Retail", 0.12, 0.1), ("Online", 0.0, 0.05), ("Trade", 0.08, 0.07)], 4):
        ws.append([line, a, h])
        ws.cell(i, 2).number_format = ws.cell(i, 3).number_format = "0%"
    wb.save(tmp_path / "ref.xlsx")
    rid = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint.regions[0].id
    ironxl.amend(tmp_path / "b.ixl", {"historical": {f"{rid}:fy2024": {"policy": "rollforward"}}})
    (tmp_path / "a26.csv").write_text("Line,Margin\nRetail,13%\nOnline,2%\nTrade,9%\n")
    (tmp_path / "a25.csv").write_text("Line,Margin\nRetail,12%\nOnline,0\nTrade,8%\n")    # a bare 0 among '%'
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "a26.csv"], period="2026",
                       history={"2025": [tmp_path / "a25.csv"]})
    assert any(o.get("provenance", {}).get("table", "").startswith("a25") for o in plan.operations), \
        [e.message for e in plan.exceptions]
    _ready(plan)
    c = _checks(_forge(tmp_path, plan, "rates", lambda ops: None))["historical_provenance"]
    assert c.status == "pass", c.items


def _tiered(d, sales):
    """Commission by attainment tier (INDEX/MATCH on the tier table, approximate); this period's sales arrive."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Commission"
    ws["A1"] = "Sales commission FY2025"
    ws.append(["Rep", "Quota", "Sales", "Attainment", "Rate", "Commission"])
    for i, (rep, q, x) in enumerate([("Jon", 100000, 112000), ("Li", 90000, 135000), ("Sam", 110000, 99000)], 3):
        ws.append([rep, q, x, f"=C{i}/B{i}", f"=INDEX(Tiers!$B$3:$B$5,MATCH(D{i},Tiers!$A$3:$A$5,1))",
                   f"=C{i}*E{i}"])
    ws.append(["Total", "=SUM(B3:B5)", "=SUM(C3:C5)", None, None, "=SUM(F3:F5)"])
    t = wb.create_sheet("Tiers")
    t["A1"] = "Tiers"
    t.append(["From", "Rate"])
    for row in [(0, 0), (0.8, 0.03), (1, 0.05)]:
        t.append(list(row))
    wb.save(d / "ref.xlsx")
    ironxl.learn(d / "ref.xlsx", out=d / "b.ixl")
    (d / "d.csv").write_text("Rep,Quota,Sales\n" + "".join(f"{r},{q},{x}\n" for r, q, x in sales))
    plan = ironxl.plan(d / "b.ixl", [d / "d.csv"], period="2026")
    _ready(plan)
    return plan


def test_an_error_this_periods_data_produces_is_left_for_review(tmp_path):
    plan = _tiered(tmp_path, [("Jon", 100000, 104500), ("Li", 90000, -2000), ("Sam", 110000, 88000)])
    rep = _forge(tmp_path, plan, "neg", lambda ops: None, backends=["formulas"])
    c = _checks(rep)["new_errors"]
    assert c.status == "warn" and "Commission!E4 evaluates to #N/A from this period's data; check the data or the " \
        "formula" in c.items, (c.status, c.items)
    assert rep.status == "review_required", rep.human()


def test_a_stored_error_the_engine_does_not_reproduce_fails(tmp_path):
    from ironxl.ir.plan_integrity import seal
    plan = _tiered(tmp_path, [("Jon", 100000, 104500), ("Li", 90000, 70500), ("Sam", 110000, 88000)])
    assert _sound(_forge(tmp_path, plan, "ok", lambda ops: None))
    seal(plan)
    src, out = zipfile.ZipFile(tmp_path / "ok.xlsx"), zipfile.ZipFile(tmp_path / "forged.xlsx", "w")
    for i in src.infolist():                 # Li's rate stored as #N/A, though its inputs compute 0
        data = src.read(i)
        if i.filename.endswith("sheet1.xml"):
            data = re.sub(rb'<c r="E4"([^>]*?)(?: t="[a-z]+")?>(<f>[^<]*</f>)<v>[^<]*</v>', rb'<c r="E4"\1 t="e">\2<v>#N/A</v>',
                          data)
            assert b"#N/A" in data
        out.writestr(i, data)
    src.close()
    out.close()
    c = _checks(ironxl.verify(tmp_path / "forged.xlsx", plan=plan, backends=["formulas"]))["new_errors"]
    assert c.status == "fail" and any(i.startswith("Commission!E4: evaluates to #N/A") for i in c.items), c.items


@pytest.mark.parametrize("by_name,approved", [(True, False), (False, False), (True, True)])
def test_a_name_written_in_another_spelling_than_the_source_is_review_where_formulas_read_it(tmp_path, by_name,
                                                                                            approved):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Orders"
    ws["A1"] = "Open orders December 2025"
    ws.append(["Order", "Customer", "Qty", "Unit Price", "Line Total"])
    for o in [("SO-1001", "Harbor Co", 10, 25.0), ("SO-1002", "Pine & Co", 4, 120.0), ("SO-1003", "Quill Ltd", 25, 8.5),
              ("SO-1004", "Harbor Co", 2, 499.0)]:
        ws.append(list(o) + ["=Orders[[#This Row],[Qty]]*Orders[[#This Row],[Unit Price]]"])
    t = Table(displayName="Orders", ref="A2:E6")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(t)
    s = wb.create_sheet("Summary")
    s["A1"], s["B3"] = "Order book summary", "=SUM(Orders[Line Total])"
    if by_name:
        s["B5"] = '=SUMIFS(Orders[Line Total],Orders[Customer],"Harbor Co")'
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    rid = ironxl.inspect(tmp_path / "b.ixl")["regions"][0]["id"]
    ironxl.amend(tmp_path / "b.ixl", {"table_bindings": {rid: "d"}, "region_policies": {rid: {
        "expansion": "authorized", "absence": "remove"} | ({"reclassify": {"SO-1103": "Harbor Co"}} if approved
                                                           else {})}})      # the reviewer approved that spelling
    (tmp_path / "d.csv").write_text("Order,Customer,Qty,Unit Price\nSO-1003,Quill Ltd,25,8.50\n"
                                    "SO-1101,Harbor Co,12,26\nSO-1103,Harbor Co.,3,499\n")
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="Dec 2026")
    _ready(plan)

    def folded(ops):          # the source's 'Harbor Co.' written in the workbook's spelling
        row = next(o["row"] for o in ops if o["op"] == "set_value" and o["col"] == 1 and o["value"] == "SO-1103")
        next(o for o in ops if o["op"] == "set_value" and o["row"] == row and o["col"] == 2)["value"] = "Harbor Co"
    c = _checks(_forge(tmp_path, plan, "folded", folded))["planned_values"]
    hit = [i for i in c.items if "written 'Harbor Co' where the source reads 'Harbor Co.'" in i]
    assert (c.status, len(hit)) == (("warn", 1) if by_name and not approved else ("pass", 0)), c.items
    assert all("Summary!B5 reads that column by name" in i for i in hit), hit


def test_a_label_read_by_name_through_a_table_column_keeps_its_name(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TB"
    ws["A1"] = "Trial balance FY2025"
    ws.append([])
    ws.append(["Code", "Account", "Balance"])
    rows = [("4000", "Sales", 900000), ("4100", "Services", 210000), ("6000", "Salaries", 150000),
            ("6100", "Rent", 40000)]
    for r in rows:
        ws.append(list(r))
    t = Table(displayName="Ledger", ref="A3:C7")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(t)
    s = wb.create_sheet("Summary")
    s["A1"], s["B3"] = "Summary FY2025", '=SUMIFS(Ledger[Balance],Ledger[Account],"Rent")'
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    (tmp_path / "d.csv").write_text("Code,Account,Balance\n" + "".join(f"{c},{a},{v + 1}\n" for c, a, v in rows))
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    _ready(plan)

    def rename(ops):
        ops.append({"op": "set_value", "sheet": "TB", "row": 7, "col": 2, "cell": "B7", "value": "Office rent",
                    "type": "text", "reason": "name in the data"})
    c = _checks(_forge(tmp_path, plan, "renamed", rename))["placement"]
    assert c.status == "fail" and any("look 'Rent' up by name; it is gone" in i for i in c.items), c.items


@pytest.mark.parametrize("readers", ["every", "some", "untold"])
def test_a_new_category_needs_a_line_where_the_readers_break_down_every_category(tmp_path, readers):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Orders"
    ws["A1"] = "Open orders FY2025"
    ws.append(["Order", "Customer", "Value"])
    for o in [("SO-1001", "Harbor Co", 250), ("SO-1002", "Pine & Co", 480), ("SO-1003", "Quill Ltd", 212),
              ("SO-1004", "Harbor Co", 998)]:
        ws.append(list(o))
    ws.append(["Total", None, "=SUM(C3:C6)"])
    s = wb.create_sheet("Summary")
    s["A1"] = "Order book summary"
    names = ["Harbor Co", "Pine & Co", "Quill Ltd"] if readers == "every" else ["Harbor Co"]
    for i, name in enumerate(names, 3):      # untold: a criterion computed, its value not stored
        s[f"A{i}"], s[f"B{i}"] = "=Orders!B3" if readers == "untold" else name, \
            f"=SUMIFS(Orders!$C$3:$C$6,Orders!$B$3:$B$6,A{i})"
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    rid = ironxl.inspect(tmp_path / "b.ixl")["regions"][0]["id"]
    ironxl.amend(tmp_path / "b.ixl", {"table_bindings": {rid: "d"},
                                      "region_policies": {rid: {"expansion": "authorized", "absence": "remove"}}})
    (tmp_path / "d.csv").write_text("Order,Customer,Value\nSO-1003,Quill Ltd,212\nSO-1101,Harbor Co,312\n"
                                    "SO-1104,Pine & Co,708\n")
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    _ready(plan)

    def northwind(ops):       # a new record's category written as one the summary has no line for
        row = next(o["row"] for o in ops if o["op"] == "set_value" and o["col"] == 1 and o["value"] == "SO-1101")
        next(o for o in ops if o["op"] == "set_value" and o["row"] == row and o["col"] == 2)["value"] = "Northwind"
    c = _checks(_forge(tmp_path, plan, "nw", northwind))["placement"]
    hit = [i for i in c.items if "new category 'Northwind'" in i]
    assert len(hit) == (0 if readers == "some" else 1), c.items


def _aged(d, title, as_at, period, label="As at"):
    """An aged-creditors sheet titled with the date it is as at, that date typed in B2; the new period's invoices."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "AP"
    ws["A1"], ws["A2"], ws["B2"] = title, label, as_at
    ws["B2"].number_format = "dd/mm/yyyy"
    ws.append([])
    ws.append(["Invoice", "Supplier", "Amount"])
    for r in [("INV-1", "Acme", 5100), ("INV-2", "Brightline", 2040), ("INV-3", "Cobalt", 960)]:
        ws.append(list(r))
    ws.append(["Total", None, "=SUM(C5:C7)"])
    wb.save(d / "ref.xlsx")
    ironxl.learn(d / "ref.xlsx", out=d / "b.ixl")
    (d / "d.csv").write_text("Invoice,Supplier,Amount\nINV-1,Acme,5200\nINV-2,Brightline,2140\nINV-3,Cobalt,860\n")
    plan = ironxl.plan(d / "b.ixl", [d / "d.csv"], period=period)
    _ready(plan)
    return plan


def _dating(title, as_at):
    """Write A1 and B2 as given (None: left as the reference has it)."""
    def mutate(ops):
        ops[:] = [o for o in ops if (o.get("sheet"), o.get("cell")) not in (("AP", "A1"), ("AP", "B2"))]
        if title:
            ops.append({"op": "set_value", "sheet": "AP", "row": 1, "col": 1, "cell": "A1", "value": title,
                        "type": "text", "reason": "period"})
        if as_at:
            ops.append({"op": "set_value", "sheet": "AP", "row": 2, "col": 2, "cell": "B2", "value": as_at,
                        "type": "date", "reason": "period"})
    return mutate


@pytest.mark.parametrize("title,as_at,status", [
    ("Aged creditors report as at 30 November 2026", "2026-12-31T00:00:00", "fail"),    # the month moved, not the day
    ("Aged creditors report as at 31 December 2026", "2026-12-31T00:00:00", "pass"),
    ("Aged creditors report as at 31 December 2026", None, "fail"),                      # B2 left at last year's
    ("Aged creditors report as at 31 December 2026", "2026-11-30T00:00:00", "fail"),
    ("Aged creditors report as at 2026-12-31", "2026-12-31T00:00:00", "fail"),           # the date's form changed
    ("Aged creditors report as at 31 Dec 2026", "2026-12-31T00:00:00", "fail")])
def test_a_month_end_in_a_title_becomes_the_month_end_of_the_plans_month(tmp_path, title, as_at, status):
    import datetime as dt
    plan = _aged(tmp_path, "Aged creditors report as at 30 November 2025", dt.date(2025, 11, 30), "Dec 2026")
    rep = _forge(tmp_path, plan, "dec", _dating(title, as_at))
    c = _checks(rep)["historical_provenance"]
    assert c.status == status, c.items
    assert status == "fail" or _sound(rep), [(x.id, x.items) for x in rep.checks if x.status != "pass"]


@pytest.mark.parametrize("label,b2,approved,as_at,status", [
    ("Period end", (2025, 12, 31), False, None, "warn"),                     # may mark the period: not established
    ("Period end", (2025, 12, 31), True, "2026-12-31T00:00:00", "pass"),     # approved a period date: rolled
    ("Period end", (2025, 12, 31), True, None, "fail"),                      # approved, last year's date kept
    ("Period end", (2025, 12, 31), True, "2026-12-30T00:00:00", "fail"),
    ("Period end", (2025, 12, 31), False, "2026-12-31T00:00:00", "fail"),    # rolled with no approval
    ("Loan start", (2025, 1, 1), False, None, "warn"),                       # a loan's start: kept, for review
    ("Loan start", (2025, 1, 1), False, "2026-01-01T00:00:00", "fail"),
    ("Loan start", (2025, 1, 1), "assumption", None, "pass"),                 # approved to carry over
    ("Period end", (2025, 6, 30), False, None, "warn"),                       # rule T: any date of the year
    ("Period end", (2025, 6, 30), False, "2026-06-30T00:00:00", "fail"),
    ("Period end", (2025, 6, 30), True, "2026-06-30T00:00:00", "pass")])
def test_a_year_end_date_cell_rolls_only_when_approved_as_a_period_date(tmp_path, label, b2, approved, as_at,
                                                                         status):
    import datetime as dt
    plan = _aged(tmp_path, "Prepayments schedule", dt.date(*b2), "2026", label=label)
    if plan._bundle.blueprint.period.reference is None:      # a learner reading no year from a date alone
        plan._bundle.blueprint.period.reference = "2025"
    assert plan._bundle.blueprint.period.reference == "2025"
    if approved:
        plan._bundle.blueprint.rules.role_overrides["AP!B2"] = "period_date" if approved is True else approved
    rep = _forge(tmp_path, plan, "y", _dating(None, as_at))
    c = _checks(rep)["historical_provenance"]
    assert c.status == status, c.items
    assert status != "pass" or _sound(rep), [(x.id, x.items) for x in rep.checks if x.status != "pass"]
    if status == "warn":
        assert any(i.startswith("AP!B2:") and "may mark the period: left for review" in i for i in c.items), c.items


@pytest.mark.parametrize("title,status", [(None, "warn"), ("Cash position at 15 December 2025", "fail")])
def test_a_mid_month_date_under_a_month_plan_is_not_established(tmp_path, title, status):
    import datetime as dt
    plan = _aged(tmp_path, "Cash position at 15 November 2025", dt.date(2025, 11, 15), "Dec 2025")
    c = _checks(_forge(tmp_path, plan, "m", _dating(title, None)))["historical_provenance"]
    assert c.status == status, c.items
    if status == "warn":
        assert any("does not mark the start or end of a period" in i for i in c.items), c.items


@pytest.mark.parametrize("was,period,right,wrong", [
    ("29 February 2024", "2025", "28 February 2025", "1 March 2025"),
    ("28 February 2025", "2026", "28 February 2026", "27 February 2026"),
    ("28 February 2027", "2028", "29 February 2028", "28 February 2028")])     # a month-end stays a month-end
def test_a_february_month_end_rolls_to_the_months_last_day(tmp_path, was, period, right, wrong):
    import datetime as dt
    d0 = dt.datetime.strptime(was, "%d %B %Y").date()
    for name, title, ok in (("right", right, True), ("wrong", wrong, False)):
        sub = tmp_path / name
        sub.mkdir()
        plan = _aged(sub, f"Balance sheet as at {was}", d0, period)
        as_at = dt.datetime.strptime(right, "%d %B %Y").isoformat()
        rep = _forge(sub, plan, "feb", _dating(f"Balance sheet as at {title}", as_at))
        c = _checks(rep)["historical_provenance"]
        assert c.status == ("pass" if ok else "fail"), (name, c.items)


def test_a_date_read_from_data_is_written_as_a_date_and_verifies(tmp_path):
    import datetime as dt
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Prepayments"
    ws["A1"] = "Prepayments 2025"
    ws.append([])
    ws.append(["Supplier", "Amount", "Start Date"])
    for r in [("Aviva", 12000, dt.date(2025, 7, 1)), ("Microsoft", 6000, dt.date(2025, 10, 1)),
              ("Sage", 2400, dt.date(2025, 4, 1))]:
        ws.append(list(r))
        ws.cell(ws.max_row, 3).number_format = "dd/mm/yyyy"
    ws.append(["Total", "=SUM(B4:B6)"])
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    (tmp_path / "d.csv").write_text("Supplier,Amount,Start Date\nAviva,13200,01/07/2026\nMicrosoft,6000,01/10/2026\n"
                                    "Sage,2400,15/04/2026\n")       # day first: 15 is no month
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    _ready(plan)
    rep = _forge(tmp_path, plan, "dates", lambda ops: None)
    out = openpyxl.load_workbook(tmp_path / "dates.xlsx")["Prepayments"]
    assert out["C4"].value == dt.datetime(2026, 7, 1)          # the data's date, kept a date
    assert _checks(rep)["planned_values"].status == "pass", _checks(rep)["planned_values"].items
    assert _sound(rep), [(x.id, x.items) for x in rep.checks if x.status != "pass"]    # nor a stale or period date


def test_the_period_grammar_reads_every_form_once():
    from ironxl.verify.sources import as_period, period_tokens, unread_marks
    assert as_period("2011-12") == (2012, "Y", None)            # a split year, never a month (no StopIteration)
    for text, want in [("FY'26", (2026, "Y", None)), ("FY2025/26", (2026, "Y", None)), ("Q1 FY26", (2026, "Q", 1)),
                       ("FY2026 Q1", (2026, "Q", 1)), ("2026Q1", (2026, "Q", 1)), ("Q1_2026", (2026, "Q", 1)),
                       ("Sept 2026", (2026, "M", 9)), ("Dec'26", (2026, "M", 12)), ("202612", (2026, "M", 12)),
                       ("2026.12", (2026, "M", 12)), ("12_2026", (2026, "M", 12)), ("2026/12", (2026, "M", 12))]:
        assert as_period(text) == want, text
    assert [t[2:] for t in period_tokens("tb_20260331.csv")] == []                 # a date stamp: no period
    assert [t[3] for t in period_tokens("as at 31 December 2025")] == ["D"]       # a date, not a month
    assert [t[2:] for t in period_tokens("TB 2026.03.csv")] == [(2026, "M", 3)]
    assert unread_marks("Half-year report H2 2025") == ["Half-year", "H2"] and unread_marks("Cash out 2025") == []
    for text, mark in [("Q4 2025-26", "Q4"), ("2025-26 Q4", "Q4"), ("FY2025/26 Q1", "Q1"), ("Dec 2025/26", "Dec"),
                       ("Jan-Mar 2026", "Jan"), ("Mars 2025", "Mars"), ("Wk 52 2025", "Wk 52")]:
        assert unread_marks(text) == [mark], text       # a quarter or month no token holds, beside a period
    assert unread_marks("Q4 FY25") == unread_marks("Jan 2026") == unread_marks("31 December 2025") == []
    # G2: a split year is its token alone; two years not consecutive, none; a year joined to digits no month reads
    # gives no token and is a mark itself
    for text, want in [("Q4 2025-26", [(2026, "Y", None)]), ("Dec 2025/26", [(2026, "Y", None)]),
                       ("FY2025/26 Q1", [(2026, "Y", None)]), ("2025-27", []), ("2026-1", []), ("2026_1", []),
                       ("2026.1", []), ("2026-13", []), ("13/2026", []), ("FY 2026", [(2026, "Y", None)]), ("FY 26", [(2026, "Y", None)]),
                       ("Q1/2026", [(2026, "Q", 1)]), ("Dec. 2026", [(2026, "M", 12)]), ("1/2026", [(2026, "M", 1)]),
                       ("01-2026", [(2026, "M", 1)]), ("2026_01", [(2026, "M", 1)])]:
        assert [t[2:] for t in period_tokens(text)] == want, text
    assert as_period("2026-13") is None and as_period("2025/26") == (2026, "Y", None)
    assert unread_marks("Sales 2026-1") == ["2026-1"] and unread_marks("2026_1") == ["2026_1"]
    assert unread_marks("13/2026") == ["13/2026"] and unread_marks("1-2026") == ["1-2026"]
    assert unread_marks("1/2026") == unread_marks("01-2026") == []


@pytest.mark.parametrize("title,written,status", [
    ("Half-year report H2 2025", "Half-year report H2 2026", "fail"),      # a half no period reads: not rolled
    ("Half-year report H2 2025", None, "warn"),
    ("Balance sheet P12 2025", "Balance sheet P12 2026", "fail"),
    ("Bilanz Dezember 2025", "Bilanz Dezember 2026", "fail"),
    ("Balances Week 52 2025", None, "warn"),
    ("Sales commission 2025", "Sales commission 2026", "pass")])
def test_a_label_naming_a_part_of_a_year_no_period_reads_is_never_rolled(tmp_path, title, written, status):
    plan = _quarterly(tmp_path, title, "2026")

    def label(ops):
        ops[:] = [o for o in ops if o.get("cell") != "A1"]
        if written:
            ops.append({"op": "set_value", "sheet": "Commission", "row": 1, "col": 1, "cell": "A1", "value": written,
                        "type": "text", "reason": "period"})
    c = _checks(_forge(tmp_path, plan, "h", label))["historical_provenance"]
    assert c.status == status, c.items


@pytest.mark.parametrize("formula", ['=SUMPRODUCT((TB!$B$4:$B$9="Rent")*TB!$C$4:$C$9)',
                                     '=SUMPRODUCT(--(TB!$B$4:$B$9=A3),TB!$C$4:$C$9)',
                                     '=XMATCH("Rent",TB!$B$4:$B$9)', '=DSUM(TB!$A$3:$C$9,"Balance",A5:A6)'])
def test_a_label_compared_by_name_anywhere_in_a_formula_keeps_its_name(tmp_path, formula):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TB"
    ws["A1"] = "Trial balance FY2025"
    ws.append([])
    ws.append(["Code", "Account", "Balance"])
    rows = [("4000", "Sales", 900000), ("4100", "Services", 210000), ("5000", "COGS", 400000),
            ("6000", "Salaries", 150000), ("6100", "Rent", 40000), ("6200", "Utilities", 9800)]
    for r in rows:
        ws.append(list(r))
    s = wb.create_sheet("Summary")
    s["A1"], s["A3"], s["B3"], s["A5"], s["A6"] = "Summary FY2025", "Rent", formula, "Account", "Rent"
    wb.save(tmp_path / "ref.xlsx")
    b = ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl").blueprint
    if not any(f.role == "label" and f.col == 2 for f in b.regions[0].fields):
        pytest.skip("Account is not learned as a label field")
    (tmp_path / "d.csv").write_text("Code,Account,Balance\n" + "".join(f"{c},{a},{v + 1}\n" for c, a, v in rows))
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    _ready(plan)

    def rename(ops):
        ops.append({"op": "set_value", "sheet": "TB", "row": 8, "col": 2, "cell": "B8", "value": "Office rent",
                    "type": "text", "reason": "name in the data"})
    c = _checks(_forge(tmp_path, plan, "renamed", rename))["placement"]
    assert c.status == "fail" and any("look 'Rent' up by name; it is gone" in i for i in c.items), c.items


def test_a_new_category_needs_a_line_where_sumproduct_breaks_down_every_category(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Orders"
    ws["A1"] = "Open orders FY2025"
    ws.append(["Order", "Customer", "Value"])
    for o in [("SO-1001", "Harbor Co", 250), ("SO-1002", "Pine & Co", 480), ("SO-1003", "Quill Ltd", 212),
              ("SO-1004", "Harbor Co", 998)]:
        ws.append(list(o))
    ws.append(["Total", None, "=SUM(C3:C6)"])
    s = wb.create_sheet("Summary")
    s["A1"] = "Order book summary"
    for i, name in enumerate(["Harbor Co", "Pine & Co", "Quill Ltd"], 3):
        s[f"A{i}"], s[f"B{i}"] = name, f"=SUMPRODUCT((Orders!$B$3:$B$6=A{i})*Orders!$C$3:$C$6)"
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    rid = ironxl.inspect(tmp_path / "b.ixl")["regions"][0]["id"]
    ironxl.amend(tmp_path / "b.ixl", {"table_bindings": {rid: "d"},
                                      "region_policies": {rid: {"expansion": "authorized", "absence": "remove"}}})
    (tmp_path / "d.csv").write_text("Order,Customer,Value\nSO-1003,Quill Ltd,212\nSO-1101,Harbor Co,312\n"
                                    "SO-1104,Pine & Co,708\n")
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    _ready(plan)

    def northwind(ops):
        row = next(o["row"] for o in ops if o["op"] == "set_value" and o["col"] == 1 and o["value"] == "SO-1101")
        next(o for o in ops if o["op"] == "set_value" and o["row"] == row and o["col"] == 2)["value"] = "Northwind"
    c = _checks(_forge(tmp_path, plan, "nw", northwind))["placement"]
    assert any("new category 'Northwind'" in i for i in c.items), c.items


def test_a_code_with_a_dot_is_a_month_only_when_its_year_is_one():
    assert key_text("6000.01") == "6000 01" and key_text("6000.1") == "6000 1"        # account codes, not months
    assert key_text("2025.01") == key_text("2025-01") == "month:2025-01"
    for k in ["2026-01-15", "2026/01/15", "2026.01.15", "2026/01", "01/2026", "1/2026", "01-2026", "2026_01"]:
        assert key_text(k) == "month:2026-01", k                               # rule K2
    for k in ["2026-1-15", "15/01/2026", "01/15/2026", "2026.1", "1-2026", "202601", 202601, "2011-12", "2025-26",
              "2000-01"]:                        # a compact code; a split year
        assert not key_text(k).startswith("month:"), k


@pytest.mark.parametrize("listed", [True, False])
def test_a_period_label_the_blueprint_leaves_out_is_still_checked(tmp_path, listed):
    plan = _quarterly(tmp_path, "Sales commission Q4 2025", "Q1 2026")
    bp = plan._bundle.blueprint
    if not listed:                    # a blueprint dropping its label cell does not hide it
        bp.period.cells[:] = [c for c in bp.period.cells if c != "Commission!A1"]

    def kept(ops):
        ops[:] = [o for o in ops if o.get("cell") != "A1"]
    c = _checks(_forge(tmp_path, plan, "k", kept))["historical_provenance"]
    assert c.status == "fail" and any(i.startswith("Commission!A1:") for i in c.items), c.items


@pytest.mark.parametrize("footer,status", [(None, "fail"), ("Reviewed for the Jan 2026 close", "pass")])
def test_a_footer_naming_last_period_is_a_period_label_too(tmp_path, footer, status):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Commission"
    ws["A1"] = "Sales commission Dec 2025"
    ws.append(["Rep", "Sales"])
    for r in [("Jon", 112000), ("Maria", 95000), ("Li", 135000)]:
        ws.append(list(r))
    ws.append(["Total", "=SUM(B3:B5)"])
    ws["A8"] = "Reviewed for the Dec 2025 close"
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    (tmp_path / "d.csv").write_text("Rep,Sales\nJon,104500\nMaria,126000\nLi,70500\n")
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="Jan 2026")
    _ready(plan)
    plan._bundle.blueprint.period.cells[:] = [c for c in plan._bundle.blueprint.period.cells if c != "Commission!A8"]

    def foot(ops):                    # as a learner that never saw the footer: left as it was, or rolled
        ops[:] = [o for o in ops if o.get("cell") != "A8"]
        if footer:
            ops.append({"op": "set_value", "sheet": "Commission", "row": 8, "col": 1, "cell": "A8", "value": footer,
                        "type": "text", "reason": "period"})
    rep = _forge(tmp_path, plan, "f", foot)
    c = _checks(rep)["historical_provenance"]
    assert c.status == status, c.items
    assert status == "fail" or _checks(rep)["cell_parity"].status == "pass", _checks(rep)["cell_parity"].items


@pytest.mark.parametrize("src,written", [("pct", True), ("frac", True), ("pct", False), ("whole", True), ("ones", True), ("pctword", False)])
def test_fractions_written_into_a_column_of_whole_numbers_fail(tmp_path, src, written):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Margins"
    ws["A1"] = "Product margins 2025"
    ws.append(["Product", "Revenue", "Margin pct" if src == "pctword" else "Margin", "Gross profit"])   # points:
    # 35.2 is 35.2%, /100 in the formula; 'pct', no '%', in the header leaves the column to the rule
    k = 100 if src == "whole" else 1           # the reverse: a column of fractions, the data whole numbers
    for i, r in enumerate([("Widgets", 120000, 35.2), ("Gadgets", 80000, 28.1), ("Gizmos", 50000, 41.0),
                           ("Doohickeys", 30000, 22.5)]):
        ws.append([r[0], r[1], r[2] / k, f"=B{3 + i}*C{3 + i}/{100 // k}"])
    ws.append(["Total", "=SUM(B3:B6)", None, "=SUM(D3:D6)"])
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    vals = {"pct": ["36.0%", "27.5%", "40.0%", "23.0%"], "frac": ["0.36", "0.275", "0.40", "0.23"],
            "whole": ["36.0", "27.5", "40.0", "23.0"], "ones": ["1", "1", "1", "1"], "pctword": ["36.0%", "27.5%", "40.0%", "23.0%"]}[src]   # whole: never fractions
    (tmp_path / "d.csv").write_text(f"Product,Revenue,Margin{' pct' * (src == 'pctword')}\n" + "".join(
        f"{p},{r},{v}\n" for p, r, v in zip(["Widgets", "Gadgets", "Gizmos", "Doohickeys"],
                                            [125000, 82000, 51000, 31000], vals)))
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="2026")
    _ready(plan)
    plan.status = "review"

    def fractions(ops):           # a producer reading '36.0%' as 0.36 into the points column
        for o in ops:
            if o["op"] == "set_value" and o["col"] == 3 and written:
                o.update(type="number", value=str(Decimal(vals[o["row"] - 3].rstrip("%")) / (
                    100 if "%" in vals[o["row"] - 3] else 1)))
    from ironxl.writer.recreate import execute
    import copy
    from ironxl.ir.plan_integrity import seal
    p2 = copy.deepcopy(plan)
    for a in ("_bundle", "_tables", "_history"):
        setattr(p2, a, getattr(plan, a))
    fractions(p2.operations)
    seal(p2)
    execute(p2, plan._bundle, tmp_path / "m.xlsx", overwrite=True, allow_partial=True)
    c = _checks(ironxl.verify(tmp_path / "m.xlsx", plan=p2, backends=[]))["source_reconciliation"]
    hit = [i for i in c.items if ("the workbook holds fractions (0.352, 0.281) where the data gives whole numbers" if
                                  k > 1 else "the workbook holds whole numbers (35.2, 28.1) where the data gives "
                                  "fractions") in i]
    if src == "ones":
        assert not any("the workbook holds" in i for i in c.items), c.items
        return
    assert hit and c.status == ("fail" if written else "warn"), c.items


def _qpack(d, src):
    """A quarterly pack, one column per month (Jan-26..Mar-26) under 'Sales by region Q1 2026', rolled to Q2 2026."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws["A1"] = "Sales by region Q1 2026"
    ws.append(["Region", "Jan-26", "Feb-26", "Mar-26", "Quarter"])
    for i, r in enumerate([("North", 100, 110, 120), ("South", 200, 190, 210), ("East", 50, 60, 70),
                           ("West", 80, 85, 90)]):
        ws.append(list(r) + [f"=SUM(B{3 + i}:D{3 + i})"])
    ws.append(["Total", "=SUM(B3:B6)", "=SUM(C3:C6)", "=SUM(D3:D6)", "=SUM(E3:E6)"])
    wb.save(d / "ref.xlsx")
    ironxl.learn(d / "ref.xlsx", out=d / "b.ixl")
    (d / "d.csv").write_text("Region," + ",".join(src) + "\nNorth,101,111,121\nSouth,201,191,211\nEast,51,61,71\n"
                             "West,81,86,91\n")
    plan = ironxl.plan(d / "b.ixl", [d / "d.csv"], period="Q2 2026")
    _ready(plan)
    return plan


@pytest.mark.parametrize("src,status", [(["Jan-26", "Feb-26", "Mar-26"], "fail"), (["Apr-26", "May-26", "Jun-26"], "pass")])
def test_a_column_bound_under_a_rolled_header_is_for_the_headers_month(tmp_path, src, status):
    plan = _qpack(tmp_path, src)
    b = plan.bindings[0]
    b.field_map = {"jan_26": src[0], "feb_26": src[1], "mar_26": src[2]}       # as a producer binding them so
    vals = {3: (101, 111, 121), 4: (201, 191, 211), 5: (51, 61, 71), 6: (81, 86, 91)}

    def bind(ops):
        ops[:] = [o for o in ops if not (o["op"] == "set_value" and o.get("sheet") == "Sales" and o["col"] in (2, 3, 4)
                                         and o["row"] in (2, 3, 4, 5, 6))]
        for c, head in zip((2, 3, 4), ("Apr-26", "May-26", "Jun-26")):
            ops.append({"op": "set_value", "sheet": "Sales", "row": 2, "col": c, "cell": f"{'ABCD'[c - 1]}2",
                        "value": head, "type": "text", "reason": "period"})
            for r, v in vals.items():
                ops.append({"op": "set_value", "sheet": "Sales", "row": r, "col": c, "cell": f"{'ABCD'[c - 1]}{r}",
                            "value": str(v[c - 2]), "type": "number", "reason": "data"})
    c = _checks(_forge(tmp_path, plan, "q2", bind))["source_reconciliation"]
    hit = [i for i in c.items if f"column '{src[0]}' is for another period than its field's header 'Apr-26'" in i]
    assert (c.status == "fail" and hit) if status == "fail" else c.status == "pass", c.items   # Apr-26 under Apr-26


@pytest.mark.parametrize("swap", [False, True])
def test_a_table_named_for_a_month_feeds_the_sheet_whose_rolled_title_names_it(tmp_path, swap):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    accts = ["Cash", "Receivables", "Payables", "Revenue", "Costs"]
    for k, m in enumerate(["Jan", "Feb", "Mar"]):            # a sheet per month, titled for it
        ws = wb.create_sheet(m)
        ws["A1"] = f"TB {m} 2026"
        ws.append(["Account", "Balance"])
        for i, a in enumerate(accts):
            ws.append([a, (k + 1) * 1000 + i * 10])
        ws.append(["Total", "=SUM(B3:B7)"])
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    files = []
    for k, m in enumerate(["apr", "may", "jun"]):
        (tmp_path / f"tb_{m}_2026.csv").write_text("Account,Balance\n" + "".join(
            f"{a},{(k + 1) * 100000 + i * 7}\n" for i, a in enumerate(accts)))
        files.append(tmp_path / f"tb_{m}_2026.csv")
    rid = {r["sheet"]: r["id"] for r in ironxl.inspect(tmp_path / "b.ixl")["regions"]}
    feed = {"Jan": "tb_apr_2026", "Feb": "tb_may_2026", "Mar": "tb_jun_2026"}
    if swap:                       # April's trial balance fed to the sheet titled for May, and May's to April's
        feed["Jan"], feed["Feb"] = feed["Feb"], feed["Jan"]
    ironxl.amend(tmp_path / "b.ixl", {"table_bindings": {rid[s]: t for s, t in feed.items()}})
    plan = ironxl.plan(tmp_path / "b.ixl", files, period="Q2 2026")
    _ready(plan)
    assert len(plan.bindings) == 3, [e.message for e in plan.exceptions]

    def titles(ops):
        ops[:] = [o for o in ops if o.get("cell") != "A1"]
        for s, m in zip(["Jan", "Feb", "Mar"], ["Apr", "May", "Jun"]):
            ops.append({"op": "set_value", "sheet": s, "row": 1, "col": 1, "cell": "A1", "value": f"TB {m} 2026",
                        "type": "text", "reason": "period"})
    rep = _forge(tmp_path, plan, "e", titles)
    c = _checks(rep)["source_reconciliation"]
    hit = [i for i in c.items if "is named for sheet" in i]
    assert bool(hit) == swap, c.items
    h = _checks(rep)["historical_provenance"]          # 'TB Feb 2026' to 'TB May 2026': May, full or short alike
    assert h.status == "pass", h.items


@pytest.mark.parametrize("prior", ["Dec 2025", "Nov 2025"])
def test_last_months_column_feeds_the_header_rolled_to_last_month(tmp_path, prior):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BS"
    ws["A1"] = "Balance sheet"
    ws.append(["Account", "Dec 2025", "Nov 2025", "Movement"])
    for i, r in enumerate([("Cash", 1200, 1100), ("Receivables", 3400, 3000), ("Payables", -2500, -2300),
                           ("Equity", -2100, -1800)]):
        ws.append(list(r) + [f"=B{3 + i}-C{3 + i}"])
    ws.append(["Total", "=SUM(B3:B6)", "=SUM(C3:C6)", "=SUM(D3:D6)"])
    wb.save(tmp_path / "ref.xlsx")
    ironxl.learn(tmp_path / "ref.xlsx", out=tmp_path / "b.ixl")
    (tmp_path / "d.csv").write_text(f"Account,Jan 2026,{prior}\nCash,1500,1200\nReceivables,3600,3400\n"
                                    "Payables,-2700,-2500\nEquity,-2400,-2100\n")
    plan = ironxl.plan(tmp_path / "b.ixl", [tmp_path / "d.csv"], period="Jan 2026")
    _ready(plan)
    b = plan.bindings[0]
    old = {f.header: f.id for f in plan._bundle.blueprint.regions[0].fields}
    b.field_map = {old["Dec 2025"]: "Jan 2026", old["Nov 2025"]: prior}      # the headers roll to Jan 2026, Dec 2025

    def bind(ops):
        ops[:] = [o for o in ops if not (o["op"] == "set_value" and o["col"] in (2, 3) and 2 <= o["row"] <= 6)]
        for c, head, vals in [(2, "Jan 2026", (1500, 3600, -2700, -2400)), (3, "Dec 2025", (1200, 3400, -2500, -2100))]:
            ops.append({"op": "set_value", "sheet": "BS", "row": 2, "col": c, "cell": f"{'ABC'[c - 1]}2",
                        "value": head, "type": "text", "reason": "period"})
            ops += [{"op": "set_value", "sheet": "BS", "row": r, "col": c, "cell": f"{'ABC'[c - 1]}{r}",
                     "value": str(v), "type": "number", "reason": "data"} for r, v in zip(range(3, 7), vals)]
    c = _checks(_forge(tmp_path, plan, "mom", bind))["source_reconciliation"]
    assert (c.status == "pass") == (prior == "Dec 2025"), c.items       # Dec 2025 under 'Dec 2025', though 2025


def test_name_readers_tell_the_names_a_formula_reads_by():
    from ironxl.verify.reconcile import name_readers
    text = {("S", 1, 1): "Rent"}.get

    def reads(f):
        return list(name_readers(f, "S", 5, 5, {}, lambda s, r, c: text((s, r, c))))
    assert reads('=SUMIFS(TB!C:C,TB!B:B,"Rent")') == [(("TB", 1, 2, 1048576, 2), frozenset({"Rent"}))]
    assert reads('=SUMPRODUCT((TB!B4:B9=A1)*TB!C4:C9)') == [(("TB", 4, 2, 9, 2), frozenset({"Rent"}))]
    assert reads('=SUMPRODUCT((A1=TB!B4:B9)*TB!C4:C9)') == [(("TB", 4, 2, 9, 2), frozenset({"Rent"}))]
    assert reads('=VLOOKUP("Re*",TB!B4:D9,2,FALSE)') == [(("TB", 4, 2, 9, 2), None)]
    assert reads('=COUNTIF(TB!B4:B9,B1)') == [(("TB", 4, 2, 9, 2), None)]          # B1 holds no text
    assert reads('=DSUM(TB!A3:C9,"Balance",A5:A6)') == [(("TB", 3, c, 9, c), None) for c in (1, 2, 3)]  # per column
