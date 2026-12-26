"""Mutation tests: the verifier must catch every class of corruption.

A verified output is produced once, then each test edits the raw package XML directly, without going
through IronXL's writer, to plant one defect. Each defect must be reported by the named check, and the
run must fail. If a mutation slipped through, the verifier would certify a wrong workbook.
"""
from __future__ import annotations

import importlib
import json
import re
import shutil
import zipfile
from pathlib import Path

import pytest

import generator as G
import ironxl
from conftest import section10_rules

SHEET = {"TB": "xl/worksheets/sheet1.xml", "IS": "xl/worksheets/sheet2.xml", "Monthly": "xl/worksheets/sheet3.xml"}


@pytest.fixture(scope="module")
def produced(tmp_path_factory):
    d = tmp_path_factory.mktemp("mut")
    ref = G.annual_report(d / "reference.xlsx")
    bp = d / "report.ixl"
    ironxl.learn(ref, out=bp)
    (d / "rules.json").write_text(json.dumps(section10_rules(bp)))
    ironxl.amend(bp, d / "rules.json")
    tbf = G.write_csv(d / "tb.csv", *G.tb_2026_rows(include_insurance=True))
    mon = G.write_csv(d / "monthly.csv", *G.monthly_2026_rows())
    plan_path = d / "plan.json"
    ironxl.plan(bp, [tbf, mon], period="2026", out=plan_path)
    res = ironxl.recreate(ironxl.load_plan(plan_path), d / "out.xlsx")
    assert res.report.status == "verified", res.report.human()
    return d, plan_path, d / "out.xlsx"


def _mutate(src: Path, dst: Path, part: str, old: str, new: str) -> None:
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == part:
                text = data.decode("utf-8")
                assert text.count(old) == 1, f"mutation anchor {old!r} not unique in {part}"
                data = text.replace(old, new).encode("utf-8")
            zout.writestr(info, data)


def _verify(produced, name, part, old, new, backends=()):
    d, plan_path, out = produced
    dst = d / f"mut_{name}.xlsx"
    _mutate(out, dst, part, old, new)
    return ironxl.verify(dst, plan=plan_path, backends=list(backends))


MUTATIONS = [
    # (name, part, old, new, check that must fail)
    ("chart_series_ref", "xl/charts/chart1.xml", "'Monthly'!$D$4:$D$12", "'Monthly'!$D$4:$D$11", "objects"),
    ("defined_name_ref", "xl/workbook.xml", "TB!$C$4:$C$12", "TB!$C$4:$C$11", "objects"),
    ("cf_sqref", SHEET["TB"], 'conditionalFormatting sqref="C4:C12"', 'conditionalFormatting sqref="C4:C11"',
     "objects"),
    ("dv_sqref", SHEET["TB"], 'dataValidation sqref="B4:B12"', 'dataValidation sqref="B4:B11"', "objects"),
    ("total_range_truncated", SHEET["TB"], "<f>SUM(C4:C12)</f>", "<f>SUM(C4:C11)</f>", "cell_parity"),
    ("formula_whitespace", SHEET["IS"], "<f>SUM(B6:B7)</f>", "<f>SUM( B6:B7)</f>", "cell_parity"),
    ("link_wrong_record", SHEET["IS"], "<f>TB!C7</f><v>63000</v>", "<f>TB!C8</f><v>63000</v>", "link_semantics"),
    ("source_value_altered", SHEET["TB"], "<v>131500</v>", "<v>131501</v>", "source_reconciliation"),
    ("style_changed", SHEET["TB"], '<c r="C4" s="3">', '<c r="C4" s="5">', "style_parity"),
    ("comparative_value_altered", SHEET["IS"], "<v>950000</v>", "<v>950001</v>", "historical_provenance"),
    ("comparative_relabelled", SHEET["IS"], "<t>FY2025</t>", "<t>FY2024</t>", "historical_provenance"),
    ("text_became_formula", SHEET["TB"], '<c r="A12" t="inlineStr"><is><t>Software</t></is></c>',
     '<c r="A12" t="str"><f>"Soft"&amp;"ware"</f><v>Software</v></c>', "planned_values"),
    ("foreign_cell_deleted", SHEET["TB"], '<c r="A2" t="inlineStr"><is><t>Amounts in USD</t></is></c>', "",
     "cell_parity"),
    ("period_text_altered", SHEET["IS"], "<t>For the year ended December 31, 2026</t>",
     "<t>For the year ended December 31, 2025</t>", "planned_values"),
    ("unplanned_content", SHEET["TB"], '<c r="C4" s="3"><v>1010000</v></c>',
     '<c r="C4" s="3"><v>1010000</v></c><c r="E4"><v>1</v></c>', "cell_parity"),
    # what objects are, not only where they point
    ("cf_operator", SHEET["TB"], 'operator="lessThan"', 'operator="greaterThan"', "objects"),
    ("dv_prompts_off", SHEET["TB"], '<dataValidations count="1">', '<dataValidations disablePrompts="1" count="1">',
     "objects"),
    ("cf_pivot", SHEET["TB"], '<conditionalFormatting sqref="C4:C12">', '<conditionalFormatting sqref="C4:C12" pivot="1">',
     "objects"),
    ("phonetic_added", SHEET["TB"], "<is><t>Software</t></is>", '<is><t>Software</t><rPh sb="0" eb="1"><t>x</t></rPh></is>',
     "objects"),
    ("runs_without_r", SHEET["IS"], '<c r="A24" s="4" t="inlineStr"><is><t>Net Income</t></is></c>',
     '<c s="4" t="inlineStr"><is><r><rPr><b/><color rgb="FFFFFFFF"/></rPr><t>Net Income</t></r></is></c>', "objects"),
    ("styled_blank_added", SHEET["TB"], '<c r="A2" t="inlineStr"><is><t>Amounts in USD</t></is></c>',
     '<c r="A2" t="inlineStr"><is><t>Amounts in USD</t></is></c><c r="B2" s="5"/>', "cell_parity"),
    ("chart_cache_injected", "xl/charts/chart1.xml", "<f>'Monthly'!$D$4:$D$12</f>", "<f>'Monthly'!$D$4:$D$12</f>"
     '<numCache><formatCode>General</formatCode><ptCount val="9"/><pt idx="0"><v>999999</v></pt></numCache>', "objects"),
    ("phonetic_shown", SHEET["TB"], '<c r="A2" t="inlineStr">', '<c r="A2" t="inlineStr" ph="1">', "objects"),
    ("value_metadata", SHEET["IS"], '<c r="C6" s="3">', '<c r="C6" s="3" vm="1">', "objects"),
    ("record_linked_twice", SHEET["IS"], "<f>TB!C6</f>", "<f>TB!C4</f>", "placement"),
    ("dv_type", SHEET["TB"], 'type="list"><formula1>', 'type="textLength" operator="lessThan"><formula1>', "objects"),
    ("comment_text", "xl/comments/comment1.xml", "Mapped from GL 4000-4099", "Mapped from GL 9999", "objects"),
    ("chart_title", "xl/charts/chart1.xml", "<a:t>Monthly Net</a:t>", "<a:t>Monthly Gross</a:t>", "objects"),
    ("chart_type", "xl/charts/chart1.xml", '<barDir val="col"/>', '<barDir val="bar"/>', "objects"),
    ("drawing_anchor", "xl/drawings/drawing1.xml", "<row>2</row>", "<row>40</row>", "objects"),
    ("name_hidden", "xl/workbook.xml", '<definedName name="NetIncome">', '<definedName name="NetIncome" hidden="1">',
     "objects"),
    # sheet and workbook properties
    ("row_hidden", SHEET["IS"], '<row r="16">', '<row r="16" hidden="1">', "objects"),
    ("col_hidden", SHEET["IS"], '<col width="16" customWidth="1" min="2" max="2"/>',
     '<col width="16" customWidth="1" hidden="1" min="2" max="2"/>', "objects"),
    ("col_width", SHEET["TB"], '<col width="28"', '<col width="1"', "objects"),
    ("row_style", SHEET["IS"], '<row r="16">', '<row r="16" s="3" customFormat="1">', "objects"),
    ("freeze_pane", SHEET["IS"], '<selection activeCell="A1" sqref="A1"/>',
     '<pane ySplit="20" topLeftCell="A21" activePane="bottomLeft" state="frozen"/>'
     '<selection pane="bottomLeft" activeCell="A1" sqref="A1"/>', "objects"),
    ("gridlines_hidden", SHEET["IS"], '<sheetView workbookViewId="0">', '<sheetView showGridLines="0" workbookViewId="0">',
     "objects"),
    ("note_moved", "xl/drawings/commentsDrawing1.vml", "<ns2:Row>3</ns2:Row>", "<ns2:Row>30</ns2:Row>", "objects"),
    ("sheet_protected", SHEET["TB"], "<pageMargins", '<sheetProtection sheet="1"/><pageMargins', "objects"),
    ("calc_manual", "xl/workbook.xml", '<calcPr calcId="124519" fullCalcOnLoad="1"/>',
     '<calcPr calcId="124519" calcMode="manual"/>', "feature_parity"),
    ("sheet_renamed", "xl/workbook.xml", 'name="TB" sheetId', 'name="TB2" sheetId', "objects"),
    ("selection", SHEET["IS"], '<selection activeCell="A1" sqref="A1"/>', '<selection activeCell="B7" sqref="B7"/>',
     "objects"),
    # package and workbook properties: every part is compared, default-deny
    ("chart_cat_val_swapped", "xl/charts/chart1.xml", "<cat><numRef><f>'Monthly'!$A$4:$A$12</f></numRef></cat><val>"
     "<numRef><f>'Monthly'!$D$4:$D$12</f>", "<cat><numRef><f>'Monthly'!$D$4:$D$12</f></numRef></cat><val><numRef>"
     "<f>'Monthly'!$A$4:$A$12</f>", "objects"),
    ("styles_rel_dropped", "xl/_rels/workbook.xml.rels", '<Relationship Type="http://schemas.openxmlformats.org/'
     'officeDocument/2006/relationships/styles" Target="styles.xml" Id="rId5"/>', "", "objects"),
    ("styles_type_dropped", "[Content_Types].xml", '<Override PartName="/xl/styles.xml" ContentType="application/'
     'vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>', "", "objects"),
    ("macro_enabled", "[Content_Types].xml", "spreadsheetml.sheet.main+xml", "spreadsheetml.template.main+xml",
     "objects"),
    ("date1904", "xl/workbook.xml", "<workbookPr/>", '<workbookPr date1904="1"/>', "objects"),
    ("window_hidden", "xl/workbook.xml", 'visibility="visible"', 'visibility="hidden"', "objects"),
    ("no_sheet_tabs", "xl/workbook.xml", 'showSheetTabs="1"', 'showSheetTabs="0"', "objects"),
    ("active_tab", "xl/workbook.xml", 'activeTab="0"', 'activeTab="2"', "objects"),
    ("zero_height", SHEET["TB"], 'defaultRowHeight="15"/>', 'defaultRowHeight="15" zeroHeight="1"/>', "objects"),
    ("default_row_height", SHEET["TB"], 'defaultRowHeight="15"', 'defaultRowHeight="60"', "objects"),
    ("tab_color", SHEET["TB"], "<sheetPr><outlinePr", '<sheetPr><tabColor rgb="FFFF0000"/><outlinePr', "objects"),
    ("summary_above", SHEET["TB"], 'summaryBelow="1"', 'summaryBelow="0"', "objects"),
    ("page_margins", SHEET["TB"], 'left="0.75"', 'left="5"', "objects"),
    ("col_style", SHEET["TB"], '<col width="28" customWidth="1" min="1" max="1"/>',
     '<col width="28" customWidth="1" style="5" min="1" max="1"/>', "objects"),
    ("rich_text", SHEET["TB"], "<is><t>Software</t></is>",
     '<is><r><rPr><b/><color rgb="FFFF0000"/></rPr><t>Software</t></r></is>', "objects"),
    # sheet XML openpyxl would silently normalise
    ("duplicate_cell", SHEET["TB"], '<c r="C4" s="3"><v>1010000</v></c>',
     '<c r="C4" s="3"><v>999</v></c><c r="C4" s="3"><v>1010000</v></c>', "integrity"),
    ("cells_out_of_order", SHEET["TB"],
     '<c r="B4" t="inlineStr"><is><t>Revenue</t></is></c><c r="C4" s="3"><v>1010000</v></c>',
     '<c r="C4" s="3"><v>1010000</v></c><c r="B4" t="inlineStr"><is><t>Revenue</t></is></c>', "integrity"),
]


@pytest.mark.parametrize("name,part,old,new,check", MUTATIONS, ids=[m[0] for m in MUTATIONS])
def test_mutation_is_caught(produced, name, part, old, new, check):
    rep = _verify(produced, name, part, old, new)
    st = {c.id: c.status for c in rep.checks}
    assert st.get(check) == "fail", (name, st, rep.human())
    assert rep.status == "failed"


@pytest.mark.skipif("formulas" not in __import__("ironxl.verify.backends", fromlist=["x"]).available(),
                    reason="independent engine not installed")
def test_tampered_cached_value_caught_by_independent_engine(produced):
    rep = _verify(produced, "cached", SHEET["IS"], "<f>SUM(B6:B7)</f><v>1141500</v>",
                  "<f>SUM(B6:B7)</f><v>1141501</v>", backends=["formulas"])
    st = {c.id: c.status for c in rep.checks}
    assert st["calculation"] == "fail" and rep.statuses["numerical"] == "failed"
    assert rep.status == "failed"


def test_styled_blank_in_an_inserted_row_caught(produced):
    d, plan_path, out = produced                    # a cell the exemplar row does not have, inside the used range
    _mutate(out, d / "newrow1.xlsx", SHEET["IS"], '<dimension ref="A1:C24"/>', '<dimension ref="A1:D24"/>')
    _mutate(d / "newrow1.xlsx", d / "newrow.xlsx", SHEET["IS"], '<c r="C21" s="3"/>', '<c r="C21" s="3"/><c r="D21" s="2"/>')
    rep = ironxl.verify(d / "newrow.xlsx", plan=plan_path, backends=[])
    assert {c.id: c.status for c in rep.checks}["style_parity"] == "fail" and rep.status == "failed"


def test_rows_out_of_order_caught(produced):
    with zipfile.ZipFile(produced[2]) as z:
        xml = z.read(SHEET["TB"]).decode()
    r4, r5 = (re.search(rf'<row r="{r}".*?</row>', xml).group(0) for r in (4, 5))
    rep = _verify(produced, "rows_out_of_order", SHEET["TB"], r4 + r5, r5 + r4)
    assert {c.id: c.status for c in rep.checks}["integrity"] == "fail" and rep.status == "failed"


def test_used_range_too_small_caught(produced):
    """A reader that trusts <dimension> (openpyxl read-only, many ETL tools) would skip the rows beyond it."""
    with zipfile.ZipFile(produced[2]) as z:
        xml = z.read(SHEET["TB"]).decode()
    dim = re.search(r'<dimension ref="([A-Z]+\d+):([A-Z]+)\d+"/>', xml)
    rep = _verify(produced, "dimension", SHEET["TB"], dim.group(0), f'<dimension ref="{dim.group(1)}:{dim.group(2)}5"/>')
    assert {c.id: c.status for c in rep.checks}["integrity"] == "fail" and rep.status == "failed"


@pytest.mark.skipif("formulas" not in __import__("ironxl.verify.backends", fromlist=["x"]).available(),
                    reason="independent engine not installed")
def test_cached_zero_stored_as_false_caught(produced):
    rep = _verify(produced, "cached_bool", "xl/worksheets/sheet4.xml", '<c r="B3"><f>', '<c r="B3" t="b"><f>',
                  backends=["formulas"])
    assert {c.id: c.status for c in rep.checks}["calculation"] == "fail" and rep.status == "failed"


def test_calc_settings_reported_as_found(produced):
    rep = _verify(produced, "calc_report", "xl/workbook.xml", '<calcPr calcId="124519" fullCalcOnLoad="1"/>',
                  '<calcPr calcId="124519" calcMode="manual"/>')
    assert rep.calc["full_calc_on_load"] is False and rep.calc["calc_pr"]["calcMode"] == "manual"


def test_reference_value_only_the_builtin_engine_computes_is_review(produced, monkeypatch):
    V = importlib.import_module("ironxl.verify.verifier")
    real, loads = V.load_model, []

    def load_model(pkg):            # the reference (loaded first) rolls IS!B6 from a formula, not a plain link
        m = real(pkg)
        if not loads:
            m.get("Income Statement", 6, 2).formula = "TB!C4*1"
        loads.append(pkg)
        return m
    monkeypatch.setattr(V, "load_model", load_model)
    rep = ironxl.verify(produced[2], plan=produced[1], backends=[])
    hp = {c.id: c for c in rep.checks}["historical_provenance"]
    assert hp.status == "warn" and any("built-in engine" in i for i in hp.items), hp.items


def test_unmutated_copy_still_verifies(produced):
    d, plan_path, out = produced
    shutil.copyfile(out, d / "copy.xlsx")
    rep = ironxl.verify(d / "copy.xlsx", plan=plan_path)
    assert rep.status == "verified", rep.human()
    assert rep.statuses == {"structural": "verified", "semantic": "verified", "numerical": "verified"}


def test_without_independent_engine_never_verified(produced):
    d, plan_path, out = produced
    rep = ironxl.verify(out, plan=plan_path, backends=[])
    assert rep.statuses["numerical"] == "review"
    assert {c.id: c.status for c in rep.checks}["invariants"] == "warn"      # the built-in engine never certifies
    assert rep.status == "review_required"


@pytest.mark.skipif(__import__("ironxl.verify.backends", fromlist=["x"]).soffice_path() is None,
                    reason="LibreOffice not installed (exercised in CI)")
def test_libreoffice_backend_agrees_and_catches_tampering(produced):
    d, plan_path, out = produced
    rep = ironxl.verify(out, plan=plan_path, backends=["libreoffice"])
    assert rep.statuses["numerical"] == "verified", rep.human()
    bad = _verify(produced, "cached_lo", SHEET["IS"], "<f>SUM(B6:B7)</f><v>1141500</v>",
                  "<f>SUM(B6:B7)</f><v>1141501</v>", backends=["libreoffice"])
    assert {c.id: c.status for c in bad.checks}["calculation"] == "fail"
