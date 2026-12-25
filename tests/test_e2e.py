"""PRD section 10 acceptance scenario, no-op round trip, and reuse with a new dataset."""
import hashlib
import json
import zipfile

import generator as G
import openpyxl
import pytest

import ironxl
from ironxl.writer.recreate import ReviewRequiredError


def test_section10_review_draft_then_verified(tmp_path, reference, amended, data2026):
    ref_hash = hashlib.sha256(reference.read_bytes()).hexdigest()
    p = ironxl.plan(amended, [data2026["tb"], data2026["monthly"]], period="2026")
    assert p.status == "review"
    kinds = {e.kind for e in p.exceptions}
    assert {"missing_input", "incomplete_output", "inserted"} <= kinds
    with pytest.raises(ReviewRequiredError):                       # strict: no silent partial output
        ironxl.recreate(p, tmp_path / "blocked.xlsx")
    draft = ironxl.recreate(p, tmp_path / "draft.xlsx", allow_partial=True)
    rep = ironxl.verify(draft)
    assert rep.status == "review_required", rep.human()
    assert all(c.status != "fail" for c in rep.checks), rep.human()
    assert "Income Statement!B24" in rep.summary["incomplete_outputs"]   # Net Income depends on Insurance

    # supply the missing data -> verified
    p2 = ironxl.plan(amended, [data2026["tb_full"], data2026["monthly"]], period="2026")
    assert p2.status == "ready", [e.message for e in p2.exceptions]
    res = ironxl.recreate(p2, tmp_path / "final.xlsx")
    rep2 = ironxl.verify(res)
    assert rep2.status == "verified", rep2.human()
    assert hashlib.sha256(reference.read_bytes()).hexdigest() == ref_hash

    wb = openpyxl.load_workbook(res.output_path)
    tb, inc, mon = wb["TB"], wb["Income Statement"], wb["Monthly"]
    assert (tb["A12"].value, tb["B12"].value, tb["C12"].value) == ("Software", "Expense", 14200)
    assert tb["C13"].value == "=SUM(C4:C12)"                         # total extended by region membership
    assert tb["C10"].value == 0                                       # explicit zero kept
    assert inc["A21"].value == "Software" and inc["B21"].value == "=TB!C12"
    assert inc["B22"].value == "=SUM(B16:B21)" and inc["B24"].value == "=B12-B22"
    assert inc["B3"].value == "FY2026" and inc["C3"].value == "FY2025" and inc["C16"].value == 60000
    assert mon["A13"].value == "Total" and mon["B13"].value == "=SUM(B4:B12)"     # 3 absent months removed
    assert wb.defined_names["TB_Balances"].attr_text == "TB!$C$4:$C$12"
    assert wb.defined_names["Months"].attr_text == "Monthly!$A$4:$A$12"
    assert wb["Controls"].sheet_state == "hidden"
    chart = zipfile.ZipFile(res.output_path).read("xl/charts/chart1.xml").decode()
    assert "'Monthly'!$D$4:$D$12" in chart
    cached = openpyxl.load_workbook(res.output_path, data_only=True)
    assert cached["Controls"]["B3"].value == 0
    assert str(tb.data_validations.dataValidation[0].sqref) == "B4:B12"


def test_reuse_blueprint_with_new_dataset_no_manual_mapping(tmp_path, amended):
    """Next year: same blueprint, new data, no LLM, no rule changes."""
    hdr, rows = G.tb_2026_rows(include_insurance=True)
    rows = [[round(r[0] * 1.07, 2), r[1], r[2]] for r in rows]
    tb = G.write_csv(tmp_path / "tb_2027.csv", hdr, rows)
    mon = G.write_csv(tmp_path / "m_2027.csv", ["month", "expenses", "revenue"],
                      [[f"2027-{i:02d}", 60000 + i, 90000 + i] for i in range(1, 10)])
    p = ironxl.plan(amended, [tb, mon], period="2027")
    assert p.status == "ready", [e.message for e in p.exceptions]
    rep = ironxl.verify(ironxl.recreate(p, tmp_path / "fy2027.xlsx"))
    assert rep.status == "verified", rep.human()
    wb = openpyxl.load_workbook(tmp_path / "fy2027.xlsx")
    assert wb["Income Statement"]["A2"].value.endswith("2027")


def test_noop_round_trip_is_identical(tmp_path, bundle_path, reference):
    data = ironxl.reference_data(bundle_path)
    p = ironxl.plan(bundle_path, data)
    assert all(e.kind not in ("missing_input", "conflict", "new_unmapped") for e in p.exceptions)
    res = ironxl.recreate(p, tmp_path / "same.xlsx", allow_partial=p.status == "review")
    d = ironxl.diff(reference, res.output_path)
    assert d["cell_changes"] == 0, d["cells"][:5]
    assert d["parts"]["added"] == [] and d["parts"]["removed"] == []
    rep = ironxl.verify(res)
    assert all(c.status != "fail" for c in rep.checks), rep.human()


def test_plan_is_deterministic(tmp_path, amended, data2026):
    a = ironxl.plan(amended, [data2026["tb_full"], data2026["monthly"]], period="2026")
    b = ironxl.plan(amended, [data2026["tb_full"], data2026["monthly"]], period="2026")
    assert a.plan_id == b.plan_id and a.operations == b.operations


def test_recreate_refuses_to_overwrite_and_rechecks_hashes(tmp_path, amended, data2026):
    p = ironxl.plan(amended, [data2026["tb_full"], data2026["monthly"]], period="2026",
                    out=tmp_path / "plan.json")
    out = tmp_path / "o.xlsx"
    ironxl.recreate(tmp_path / "plan.json", out)
    with pytest.raises(ironxl.IronXLError):
        ironxl.recreate(tmp_path / "plan.json", out)
    data2026["tb_full"].write_text(data2026["tb_full"].read_text() + "1,Late Entry,Expense\n")
    with pytest.raises(ironxl.PreconditionError):
        ironxl.recreate(tmp_path / "plan.json", tmp_path / "o2.xlsx")
