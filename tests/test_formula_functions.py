"""Built-in engine: ground truth (hand-computed from Excel's documented semantics) and differential tests
against the independent ``formulas`` engine."""
from __future__ import annotations

import math

import openpyxl
import pytest

from ironxl.adapters.package import SafePackage
from ironxl.formulas.evaluator import Evaluator, Unverifiable
from ironxl.inventory.cells import load_model
from ironxl.verify import backends as B


def _model(path):
    return load_model(SafePackage(path.read_bytes(), name=path.name))


def _book(tmp_path, cells: dict, hidden_rows=(), autofilter=None, name="t.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    for ref, v in cells.items():
        ws[ref] = v
    for r in hidden_rows:
        ws.row_dimensions[r].hidden = True
    if autofilter:
        ws.auto_filter.ref = autofilter
    p = tmp_path / name
    wb.save(p)
    return p


DATA = {"A1": 10, "A2": 20, "A3": 30, "A4": 40, "A5": "=SUBTOTAL(9,A1:A4)", "A6": 5}


@pytest.mark.parametrize("formula,expected", [
    ("=SUBTOTAL(9,A1:A6)", 105.0),      # nested SUBTOTAL in A5 ignored; hidden row 3 included for 1-11
    ("=SUBTOTAL(109,A1:A6)", 75.0),     # hidden row 3 excluded
    ("=SUBTOTAL(101,A1:A6)", 18.75),
    ("=SUBTOTAL(2,A1:A6)", 5.0),
    ("=SUBTOTAL(102,A1:A6)", 4.0),
    ("=SUBTOTAL(104,A1:A6)", 40.0),
    ("=SUBTOTAL(105,A1:A6)", 5.0),
    ("=SUBTOTAL(106,A1:A2)", 200.0),
])
def test_subtotal_ground_truth(tmp_path, formula, expected):
    p = _book(tmp_path, {**DATA, "C1": formula}, hidden_rows=[3])
    assert Evaluator(_model(p)).value("S", 1, 3) == pytest.approx(expected)


def test_subtotal_refuses_to_guess_on_filtered_sheet(tmp_path):
    p = _book(tmp_path, {**DATA, "C1": "=SUBTOTAL(9,A1:A6)"}, hidden_rows=[3], autofilter="A1:A6")
    with pytest.raises(Unverifiable):
        Evaluator(_model(p)).value("S", 1, 3)
    plain = {k: v for k, v in DATA.items() if k != "A5"}    # a nested SUBTOTAL(9) there is itself ambiguous
    p2 = _book(tmp_path, {**plain, "C1": "=SUBTOTAL(109,A1:A6)"}, hidden_rows=[3], autofilter="A1:A6", name="u.xlsx")
    assert Evaluator(_model(p2)).value("S", 1, 3) == 75.0     # 101-111 exclude hidden rows either way


def test_writer_source_sees_hidden_rows(tmp_path):
    from ironxl.writer.ooxml import Patcher, PatchedSource
    p = _book(tmp_path, {**DATA, "C1": "=SUBTOTAL(109,A1:A6)"}, hidden_rows=[3])
    src = PatchedSource(Patcher(p.read_bytes(), name=p.name))
    assert Evaluator(src).value("S", 1, 3) == 75.0


GT = {
    "B1": 1, "B2": 2, "B3": 3, "B4": 4, "C1": "x", "C2": "y", "C3": "x", "C4": "z",
    "D1": "=COUNTIFS(C1:C4,\"x\",B1:B4,\">1\")",
    "D2": "=AVERAGEIFS(B1:B4,C1:C4,\"x\")",
    "D3": "=MAXIFS(B1:B4,C1:C4,\"<>z\")",
    "D4": "=_xlfn.XLOOKUP(\"z\",C1:C4,B1:B4)",
    "D5": "=_xlfn.XLOOKUP(\"q\",C1:C4,B1:B4,\"none\")",
    "D6": "=_xlfn.XMATCH(\"x\",C1:C4,0,-1)",
    "D7": "=_xlfn.IFS(B1>5,\"big\",B1>0,\"small\")",
    "D8": "=_xlfn.SWITCH(C2,\"x\",1,\"y\",2,0)",
    "D9": "=YEAR(DATE(2026,14,1))",
    "D10": "=EOMONTH(DATE(2026,1,31),1)",
    "D11": "=EDATE(DATE(2026,1,31),1)",
    "D12": "=PMT(0.05/12,360,250000)",
    "D13": "=NPV(0.1,B1:B4)",
    "D14": "=FV(0.04,10,-100,-1000)",
    "D15": "=PV(0.06,5,-200)",
    "D16": "=MEDIAN(B1:B4)",
    "D17": "=SUBSTITUTE(\"a-b-c\",\"-\",\"+\",2)",
    "D18": "=MID(\"IronXL\",2,3)",
    "D19": "=AVERAGEIF(C1:C4,\"x\",B1:B4)",
    "D20": "=HLOOKUP(\"x\",C1:C2,2,FALSE)",
    "D21": "=PRODUCT(B1:B4)",
    "D22": "=ISNUMBER(B1)+ISTEXT(C1)*10",
    "D23": "=POWER(2,10)+SQRT(16)",
    "D24": "=MINIFS(B1:B4,C1:C4,\"x\")",
}
EXPECTED = {
    "D1": 1.0, "D2": 2.0, "D3": 3.0, "D4": 4.0, "D5": "none", "D6": 3.0, "D7": "small", "D8": 2.0,
    "D9": 2027.0, "D10": 46081.0, "D11": 46081.0, "D12": -1342.0549, "D13": 7.547982, "D14": 2680.854997,
    "D15": 842.4727, "D16": 2.5, "D17": "a-b+c", "D18": "ron", "D19": 2.0, "D20": "y", "D21": 24.0,
    "D22": 11.0, "D23": 1028.0, "D24": 1.0,
}


def test_extended_functions_ground_truth(tmp_path):
    p = _book(tmp_path, GT)
    ev = Evaluator(_model(p))
    for ref, want in EXPECTED.items():
        got = ev.value("S", int(ref[1:]), 4)
        if isinstance(want, float):
            assert math.isclose(got, want, rel_tol=1e-6, abs_tol=1e-4), (ref, got, want)
        else:
            assert got == want, (ref, got, want)


@pytest.mark.skipif("formulas" not in B.available(), reason="independent engine not installed")
def test_differential_against_independent_engine(tmp_path):
    p = _book(tmp_path, GT)
    ev = Evaluator(_model(p))
    res = B.run_formulas(p, ["S"])
    assert not res.failed, res.failed
    compared = 0
    for ref in EXPECTED:
        key = ("S", int(ref[1:]), 4)
        if key not in res.values:
            continue
        other, mine = res.values[key], ev.value(*key)
        if isinstance(mine, float) and isinstance(other, (int, float)):
            assert math.isclose(mine, float(other), rel_tol=1e-9, abs_tol=1e-9), (ref, mine, other)
        elif isinstance(other, str) and B.is_error(other):
            continue        # the other engine lacks this function: not evidence either way
        else:
            assert mine == other, (ref, mine, other)
        compared += 1
    assert compared >= 15


@pytest.mark.parametrize("formula", [
    "=VLOOKUP(1,B1:C4,2)",                     # approximate match
    "=_xlfn.XLOOKUP(\"x*\",C1:C4,B1:B4)",      # wildcard in exact lookup
    "=_xlfn.XLOOKUP(\"x\",C1:C4,B1:B4,,2)",    # wildcard match mode
    "=YEAR(10)",                               # 1900 leap-year bug zone
    "=IRR(B1:B4)",                             # iterative
    "=OFFSET(B1,1,0)",                         # volatile
])
def test_unsupported_modes_refused(tmp_path, formula):
    p = _book(tmp_path, {**GT, "F1": formula})
    with pytest.raises(Unverifiable):
        Evaluator(_model(p)).value("S", 1, 6)
