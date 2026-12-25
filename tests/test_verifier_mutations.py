"""Mutation tests: the verifier must catch every class of corruption.

A verified output is produced once, then each test edits the raw package XML directly, without going
through IronXL's writer, to plant one defect. Each defect must be reported by the named check, and the
run must fail. If a mutation slipped through, the verifier would certify a wrong workbook.
"""
from __future__ import annotations

import json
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
