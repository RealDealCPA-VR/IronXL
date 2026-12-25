"""Workbooks as Excel writes them: TODAY/NOW/RAND, LET/LAMBDA, array results, results only Excel can compute,
and files Excel will not open.

Everything here runs on every platform with a stand-in for Excel; the tests marked ``real_excel`` repeat the
important cases against Microsoft Excel itself (Windows with Excel, IRONXL_EXCEL=1).
"""
from __future__ import annotations

import datetime as dt
import importlib
import io
import os
import re
import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.worksheet.formula import ArrayFormula

import generator as G
import ironxl
from ironxl.formulas.graph import analyse_formula

B = importlib.import_module("ironxl.verify.backends")
real_excel = pytest.mark.skipif(os.environ.get("IRONXL_EXCEL") != "1" or not B.excel_path(),
                                reason="needs desktop Microsoft Excel and IRONXL_EXCEL=1 (starts hidden Excel)")

LONG_AGO = 40000                     # 2009-07-06: a TODAY() result stored when the reference was last saved
# new data rows 2..8: Qty i, Price 10+i, Amount i*(10+i)
NEW_TOTAL = sum(i * (10 + i) for i in range(2, 9))          # 553
OLD_TOTAL = sum((i * 3) * (9.5 + i) for i in range(2, 7))   # the reference's rows


def _excel_serial_today() -> float:
    return float((dt.date.today() - dt.date(1899, 12, 30)).days)


def _with_caches(path: Path, part: str, caches: dict[str, str]) -> None:
    """Give formula cells stored results, as Excel would have saved them (openpyxl writes none)."""
    raw = path.read_bytes()
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw)) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == part:
                text = data.decode()
                for cell, v in caches.items():
                    text, n = re.subn(rf'(<c r="{cell}"[^>]*>(?:(?!</c>).)*?</f>)(<v>[^<]*</v>)?',
                                      rf"\1<v>{v}</v>", text, count=1)
                    assert n == 1, cell
                data = text.encode()
            zout.writestr(info, data)
    path.write_bytes(out.getvalue())


def _reference(tmp_path: Path, calc: dict[str, str], caches: dict[str, str], array: tuple | None = None) -> Path:
    ref = G.flat_table(tmp_path / "flat.xlsx", n=5)
    wb = openpyxl.load_workbook(ref)
    ws = wb.create_sheet("Calc")
    for addr, f in calc.items():
        ws[addr] = f
    if array:
        ws[array[0]] = ArrayFormula(array[1], array[2])
    wb.save(ref)
    _with_caches(ref, "xl/worksheets/sheet2.xml", caches)
    return ref


def _run(tmp_path: Path, ref: Path, **kw):
    ironxl.learn(ref, out=tmp_path / "f.ixl")
    rid = ironxl.inspect(tmp_path / "f.ixl")["regions"][0]["id"]
    ironxl.amend(tmp_path / "f.ixl", {"region_policies": {rid: {"expansion": "authorized"}}})
    rows = [[f"SKU-{i:04d}", i, 10 + i] for i in range(2, 9)]
    data = G.write_csv(tmp_path / "items.csv", ["SKU", "Qty", "Price"], rows)
    p = ironxl.plan(tmp_path / "f.ixl", [data])
    assert p.status == "ready", [e.message for e in p.exceptions]
    return p, ironxl.recreate(p, tmp_path / "out.xlsx", allow_partial=True, **kw)


def _checks(rep) -> dict:
    return {c.id: c for c in rep.checks}


def _cached(path, sheet: str, cell: str):
    wb = openpyxl.load_workbook(path, data_only=True)
    return wb[sheet][cell].value


# --- LET / LAMBDA ---------------------------------------------------------------------------------------

def test_let_and_lambda_parameters_are_not_names():
    info = analyse_formula(("S", 1, 1), "_xlfn.LET(_xlpm.x,SUM(A1:A3),_xlpm.total,_xlpm.x*2,_xlpm.total+1)")
    assert info.names == [] and info.refs == [("S", 1, 1, 3, 1)]
    info = analyse_formula(("S", 1, 1), "_xlfn.LAMBDA(_xlpm.a,_xlpm.a+1)(B2)+Rate")
    assert info.names == ["Rate"]


def test_let_formula_is_not_reported_as_broken(tmp_path):
    ref = _reference(tmp_path, {"A1": "=_xlfn.LET(_xlpm.x,SUM(Data!D2:D6),_xlpm.x*2)"}, {"A1": str(OLD_TOTAL * 2)})
    _p, res = _run(tmp_path, ref, backends=["formulas"])
    c = _checks(res.report)
    assert c["formula_graph"].status == "pass", c["formula_graph"].items
    assert res.report.status == "review_required"      # nothing supplied the new LET result: not certified
    assert "Calc!A1" in c["calculation"].items


# --- TODAY / NOW / RAND ---------------------------------------------------------------------------------

def test_today_saved_long_ago_does_not_fail_and_the_rest_is_still_checked(tmp_path):
    ref = _reference(tmp_path, {"A1": "=TODAY()", "A2": "=A1+30", "A3": "=RAND()", "A4": "=SUM(Data!D2:D6)"},
                     {"A1": str(LONG_AGO), "A2": str(LONG_AGO + 30), "A3": "0.25", "A4": str(OLD_TOTAL)})
    _p, res = _run(tmp_path, ref, backends=["formulas"])
    c = _checks(res.report)
    assert res.report.status == "verified", res.report.human()
    assert "3 depend on TODAY/NOW/RAND" in c["calculation"].detail
    assert res.report.calc["unrepeatable"] == 3


def test_a_wrong_result_next_to_today_is_still_caught(tmp_path):
    ref = _reference(tmp_path, {"A1": "=TODAY()", "A4": "=SUM(Data!D2:D6)"},
                     {"A1": str(LONG_AGO), "A4": str(OLD_TOTAL)})
    p, res = _run(tmp_path, ref, backends=["formulas"])
    bad = tmp_path / "bad.xlsx"
    _copy_with(res.output_path, bad, "xl/worksheets/sheet2.xml", f"<v>{NEW_TOTAL}</v>", f"<v>{NEW_TOTAL + 1}</v>")
    rep = ironxl.verify(bad, plan=p, backends=["formulas"])
    assert _checks(rep)["calculation"].status == "fail" and rep.status == "failed"


def _copy_with(src, dst, part, old, new):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == part:
                text = data.decode()
                assert text.count(old) == 1, (old, text[:2000])
                data = text.replace(old, new).encode()
            zout.writestr(info, data)


# --- array results ---------------------------------------------------------------------------------------

def test_array_result_over_several_cells_is_never_certified(tmp_path):
    ref = _reference(tmp_path, {"A1": "=SUM(Data!D2:D6)"}, {"A1": str(OLD_TOTAL), "C1": "18"},
                     array=("C1", "C1:C2", "=Data!B6:B7"))
    _p, res = _run(tmp_path, ref, backends=["formulas"])
    c = _checks(res.report)
    assert res.report.status != "verified"
    assert "array formulas fill more than one cell" in c["calculation"].detail and "Calc!C1" in c["calculation"].items


# --- Excel supplies results the writer cannot compute ---------------------------------------------------

class _FakeExcel:
    """Stands in for Microsoft Excel: answers the writer's requests and the verifier's recalculation."""

    def __init__(self, values: dict):
        self.values, self.requests = values, []

    def compute(self, path, cells, timeout=None):        # the writer's requests
        self.requests.append({s: sorted(map(tuple, ks)) for s, ks in cells.items()})
        return self._answer(cells)

    def _answer(self, cells):
        return B.BackendResult("excel", True, values={(s, r, c): self.values[(s, r, c)]
                                                      for s, ks in cells.items() for r, c in ks
                                                      if (s, r, c) in self.values}, mode="fake Excel")

    def run(self, path, model, timeout=None):
        cells = {}
        for s, r, c, _ci in model.formula_cells():
            cells.setdefault(s, []).append([r, c])
        res = self._answer(cells)
        for s, r, c, ci in model.formula_cells():        # recompute = the stored value (perfect agreement)
            res.values.setdefault((s, r, c), ci.cached)
        return res


@pytest.fixture
def fake_excel(monkeypatch):
    def install(values):
        fx = _FakeExcel(values)
        monkeypatch.setattr(B, "excel_compute", fx.compute)
        monkeypatch.setattr(B, "run_excel", fx.run)
        return fx
    return install


LET = {"A1": "=_xlfn.LET(_xlpm.x,SUM(Data!D2:D6),_xlpm.x*2)", "A2": "=A1+1"}
LET_CACHES = {"A1": str(OLD_TOTAL * 2), "A2": str(OLD_TOTAL * 2 + 1)}


def test_excel_supplies_what_the_writer_cannot_and_formulas_confirms_it(tmp_path, fake_excel):
    fx = fake_excel({("Calc", 1, 1): float(NEW_TOTAL * 2), ("Calc", 2, 1): float(NEW_TOTAL * 2 + 1)})
    ref = _reference(tmp_path, LET, LET_CACHES)
    _p, res = _run(tmp_path, ref, backends=["formulas", "excel"])
    assert fx.requests[0] == {"Calc": [(1, 1), (2, 1)]}          # only what the built-in engine cannot compute
    assert res.patch["calc"]["excel_fill"]["filled"] == 2
    assert _cached(res.output_path, "Calc", "A1") == NEW_TOTAL * 2
    assert res.report.status == "verified", res.report.human()


def test_excel_alone_never_certifies_a_result_it_supplied(tmp_path, fake_excel):
    fake_excel({("Calc", 1, 1): float(NEW_TOTAL * 2), ("Calc", 2, 1): float(NEW_TOTAL * 2 + 1)})
    ref = _reference(tmp_path, LET, LET_CACHES)
    p, res = _run(tmp_path, ref, backends=["formulas", "excel"])
    rep = ironxl.verify(res.output_path, plan=p, backends=["excel"])
    c = _checks(rep)
    assert rep.status == "review_required" and rep.calc["excel_only"] == 2
    assert {"Calc!A1", "Calc!A2"} <= set(c["calculation"].items)
    assert "computed only by Excel" in c["calculation"].detail


def test_a_wrong_result_from_excel_is_caught_by_the_second_engine(tmp_path, fake_excel):
    fake_excel({("Calc", 1, 1): float(NEW_TOTAL * 2 + 7), ("Calc", 2, 1): float(NEW_TOTAL * 2 + 8)})
    ref = _reference(tmp_path, LET, LET_CACHES)
    with pytest.raises(ironxl.errors.VerificationError) as e:
        _run(tmp_path, ref, backends=["formulas", "excel"])
    calc = next(c for c in e.value.details["report"]["checks"] if c["id"] == "calculation")
    assert calc["status"] == "fail" and any("formulas computes" in i for i in calc["items"])


def test_without_excel_the_result_is_left_for_review(tmp_path, fake_excel):
    fx = fake_excel({})
    ref = _reference(tmp_path, LET, LET_CACHES)
    _p, res = _run(tmp_path, ref, backends=["formulas"])
    assert fx.requests == [] and "excel_fill" not in res.patch["calc"]
    assert _cached(res.output_path, "Calc", "A1") is None and res.report.status == "review_required"


def test_workbooks_that_could_reach_out_are_not_given_to_excel_for_results(tmp_path, fake_excel):
    fx = fake_excel({("Calc", 1, 1): 1.0})
    ref = _reference(tmp_path, {"A1": '=_xlfn.LET(_xlpm.x,SUM(Data!D2:D6),_xlfn.WEBSERVICE("http://x")&_xlpm.x)'},
                     {"A1": "0"})
    _p, res = _run(tmp_path, ref, backends=["formulas", "excel"])
    assert fx.requests == [] and "not given to Excel" in res.patch["calc"]["excel_fill"]["refused"]


# --- the file must open in Excel ----------------------------------------------------------------------------

def test_a_file_excel_will_not_open_fails_verification(tmp_path, monkeypatch, fake_excel):
    ref = _reference(tmp_path, {"A1": "=SUM(Data!D2:D6)"}, {"A1": str(OLD_TOTAL)})
    p, res = _run(tmp_path, ref, backends=["formulas"])
    monkeypatch.setattr(B, "run_excel", lambda path, model, timeout=None: B.BackendResult(
        "excel", True, failed="Excel could not open the file: Open method of Workbooks class failed",
        open_failed=True))
    rep = ironxl.verify(res.output_path, plan=p, backends=["formulas", "excel"])
    c = _checks(rep)
    assert c["excel_opens"].status == "fail" and rep.statuses["structural"] == "failed" and rep.status == "failed"


def test_a_problem_inherited_from_the_reference_is_review_not_failure(tmp_path, monkeypatch):
    ref = _reference(tmp_path, {"A1": "=SUM(Data!D2:D6)"}, {"A1": str(OLD_TOTAL)})
    p, res = _run(tmp_path, ref, backends=["formulas"])
    refused = B.BackendResult("excel", True, failed="Excel could not open the file", open_failed=True)
    monkeypatch.setattr(B, "run_excel", lambda path, model, timeout=None: refused)
    monkeypatch.setattr(B, "excel_compute", lambda path, cells, timeout=None: refused)   # the reference too
    rep = ironxl.verify(res.output_path, plan=p, backends=["formulas", "excel"])
    c = _checks(rep)
    assert c["excel_opens"].status == "warn" and "reference workbook too" in c["excel_opens"].detail
    assert rep.status == "review_required" and rep.statuses["structural"] == "review"


def test_opens_in_excel_is_only_judged_where_excel_ran(tmp_path):
    ref = _reference(tmp_path, {"A1": "=SUM(Data!D2:D6)"}, {"A1": str(OLD_TOTAL)})
    _p, res = _run(tmp_path, ref, backends=["formulas"])
    assert "excel_opens" not in _checks(res.report) and res.report.status == "verified"


# --- real Excel ------------------------------------------------------------------------------------------------

def _excel_saved_reference(tmp_path: Path, formulas: dict[str, str]) -> Path:
    """A reference saved by Excel itself, so its stored results, metadata and prefixes are Excel's."""
    import pythoncom
    import win32com.client
    base = G.flat_table(tmp_path / "base.xlsx", n=5)
    pythoncom.CoInitialize()
    xl = win32com.client.DispatchEx("Excel.Application")
    try:
        xl.Visible = xl.DisplayAlerts = False
        xl.AutomationSecurity = 3
        wb = xl.Workbooks.Open(str(base))
        ws = wb.Worksheets.Add(After=wb.Worksheets(1))
        ws.Name = "Calc"
        for addr, f in formulas.items():
            ws.Range(addr).Formula2 = f
        wb.SaveAs(str(tmp_path / "reference.xlsx"), 51)
        wb.Close(False)
    finally:
        xl.Quit()
        pythoncom.CoUninitialize()
    return tmp_path / "reference.xlsx"


@real_excel
def test_real_excel_today_let_and_rand_verify(tmp_path):
    ref = _excel_saved_reference(tmp_path, {"A1": "=TODAY()", "A2": "=A1+30", "A3": "=LET(x,SUM(Data!D2:D6),x*2)",
                                            "A4": "=RAND()", "A5": '=XLOOKUP("SKU-0003",Data!A2:A6,Data!D2:D6)'})
    # as if saved long ago
    _with_caches(ref, "xl/worksheets/sheet1.xml", {"A1": str(LONG_AGO), "A2": str(LONG_AGO + 30)})
    _p, res = _run(tmp_path, ref)                          # default engines: formulas and Excel
    c = _checks(res.report)
    assert res.report.status == "verified", res.report.human()
    assert c["excel_opens"].status == "pass"
    assert _cached(res.output_path, "Calc", "A1") is not None
    assert openpyxl.load_workbook(res.output_path, data_only=True)["Calc"]["A3"].value == NEW_TOTAL * 2
    serial = float(zipfile.ZipFile(res.output_path).read("xl/worksheets/sheet1.xml").decode()
                   .split('TODAY()</f><v>')[1].split("<")[0])
    assert serial == _excel_serial_today()                 # the stored date is the day it was produced


@real_excel
def test_real_excel_refuses_a_damaged_output(tmp_path):
    ref = _reference(tmp_path, {"A1": "=SUM(Data!D2:D6)"}, {"A1": str(OLD_TOTAL)})
    p, res = _run(tmp_path, ref)
    bad = tmp_path / "dup.xlsx"
    with zipfile.ZipFile(res.output_path) as zin, zipfile.ZipFile(bad, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":       # the same cell written twice
                data = re.sub(rb'(<c r="B2"[^>]*>.*?</c>)', rb"\1\1", data, count=1)
            zout.writestr(info, data)
    rep = ironxl.verify(bad, plan=p)
    assert _checks(rep)["excel_opens"].status == "fail" and rep.status == "failed"


@real_excel
def test_real_excel_reference_it_refuses_gives_review(tmp_path, data2026):
    base = G.annual_report(tmp_path / "base.xlsx")
    ref = G.add_part(base, tmp_path / "u.xlsx", {"xl/vendorExtension/data.bin": b"payload"})  # no content type
    ironxl.learn(ref, out=tmp_path / "u.ixl")
    from conftest import section10_rules
    ironxl.amend(tmp_path / "u.ixl", section10_rules(tmp_path / "u.ixl"))
    p = ironxl.plan(tmp_path / "u.ixl", [data2026["tb_full"], data2026["monthly"]], period="2026")
    res = ironxl.recreate(p, tmp_path / "u_out.xlsx", allow_partial=True)
    c = _checks(res.report)
    assert c["excel_opens"].status == "warn" and res.report.status == "review_required"
