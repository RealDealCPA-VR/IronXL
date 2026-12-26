"""Excel semantics of the built-in engine where it used to crash or guess: every expected value below is what desktop
Excel computes (checked by ``test_semantics_are_what_excel_computes`` with IRONXL_EXCEL=1); what Excel does
differently by locale or in ways not reproduced exactly must be refused (Unverifiable), never guessed."""
from __future__ import annotations

import math
import os

import openpyxl
import pytest
from openpyxl.workbook.defined_name import DefinedName

from ironxl.adapters.package import SafePackage
from ironxl.errors import UnsupportedOperationError
from ironxl.formulas import tokenizer as T
from ironxl.formulas.evaluator import Cell, Evaluator, ExcelError, Unverifiable
from ironxl.formulas.graph import DependencyGraph, analyse_formula
from ironxl.formulas.translate import Extension, StructuralEdit, translate_formula_copy, translate_formula_structural
from ironxl.inventory.cells import load_model
from ironxl.verify import backends as B

DATA = {"A1": 5, "A3": "x", "A4": "abc", "A5": True, "A6": '=""', "A7": "5", "A8": 15, "A9": "#N/A",
        "A10": "a*c", "A11": "ABC", "A12": "a[b", "A13": False, "C1": 1, "C2": 2, "D1": 3, "D2": 4,
        "E1": "y", "E2": "n", "E3": "y", "F1": 1, "F2": "=1/0", "F3": 2, "K1": 1, "P1": "\ta  b ",
        "G1": 10, "G2": "=ROUND(SUBTOTAL(9,G1),0)", "G3": "=SUBTOTAL(9,G1)+0", "A20": 0.5, "A21": 0.4, "A22": 0.1,
        "B30": "a" * 20000, "B35": "\U0001F600" * 10000, "Y1": 3, "Y2": 1, "Y3": 2, "Y5": 3, "Y6": 2, "Y7": 2}
for i, (r, s_, w, x) in enumerate(zip([0, 10, 20, 30, 40], "abcde", [40, 30, 20, 10, 0],
                                       ["apple", "banana", "cherry", "date", "fig"]), 1):     # lookup tables
    DATA.update({f"R{i}": r, f"S{i}": s_, f"W{i}": w, f"X{i}": x, "RSTUV"[i - 1] + "40": r, "RSTUV"[i - 1] + "41": s_})
DATA.update({f"V{i}": v for i, v in enumerate([1, 2, 2, 2, 2, 2, 3], 1)})
SEM = {     # formula -> Excel's result (errors as their text)
    'COUNTIF(A1:A13,"<>")': 12.0, 'COUNTIF(A1:A13,"<>abc")': 11.0, 'COUNTIF(A1:A13,"*")': 7.0,
    'COUNTIF(A1:A13,"?")': 2.0, 'COUNTIF(A1:A13,"")': 2.0, 'COUNTIF(A1:A13,"=")': 1.0, "COUNTIF(A1:A13,TRUE)": 1.0,
    'COUNTIF(A1:A13,"TRUE")': 1.0, 'COUNTIF(A1:A13,"#N/A")': 1.0, 'COUNTIF(A1:A13,"<>#N/A")': 12.0,
    'COUNTIF(A1:A13,">4")': 2.0, 'COUNTIF(A1:A13,"a~*c")': 1.0, 'COUNTIF(A1:A13,"<>*")': 6.0,
    'COUNTIF(A1:A13,"a[b")': 1.0, 'COUNTIF(A1:A13,"a*")': 4.0, 'COUNTIF(A1:A13,"<>a*")': 9.0,
    'COUNTIF(A1:A13,"<>TRUE")': 12.0, 'COUNTIF(A1:A13,"1*")': 0.0, 'COUNTIF(B1:B13,"")': 13.0,
    'SUMIF(E1:E3,"y",F1:F3)': 3.0, 'SUMIF(E1:E3,"n",F1:F3)': "#DIV/0!", 'AVERAGEIF(E1:E3,"y",F1:F3)': 1.5,
    'AVERAGEIF(E1:E3,"n",F1:F3)': "#DIV/0!", 'SUMIFS(F1:F3,E1:E3,"n")': "#DIV/0!",
    '_xlfn.MAXIFS(F1:F3,E1:E3,"n")': "#DIV/0!", '_xlfn.MINIFS(F1:F3,E1:E3,"y")': 1.0,
    'SUMIF(A1:A13,"<>abc")': "#N/A", "SUMPRODUCT(A1:A4,C1:D2)": "#VALUE!", "SUMPRODUCT(F1:F3,F1:F3)": "#DIV/0!",
    "SUMPRODUCT(C1:C2,D1:D2)": 11.0, "H1=H2": True, "MATCH(1/0,A1:A13,0)": "#DIV/0!",
    "HLOOKUP(1/0,E1:F3,2,FALSE)": "#DIV/0!", "VLOOKUP(1/0,E1:F3,2,FALSE)": "#DIV/0!",
    "MATCH(TRUE,A1:A13,0)": 5.0, 'MATCH("abc",A1:A13,0)': 4.0, 'MATCH("",A1:A13,0)': 6.0,
    "MATCH(5,A1:A13,0)": 1.0, 'LEFT("abc","x")': "#VALUE!", 'LEFT("abc",-1)': "#VALUE!",
    'RIGHT("abc",-1)': "#VALUE!", 'LEFT("abc",1.9)': "a", "POWER(10,400)": "#NUM!", "10^308*10": "#NUM!",
    "ROUND(1,400)": 1.0, "ROUND(1.5,-400)": 0.0, "ROUNDUP(5,-309)": "#NUM!", "DATE(9999,12,40)": "#NUM!",
    "EDATE(2958000,1000)": "#NUM!", "0^0": "#NUM!", "0^-1": "#DIV/0!", "POWER(0,0)": "#NUM!",
    "POWER(0,-1)": "#DIV/0!", '"inf"+0': "#VALUE!", '" 5 "+1': 6.0, '"1e3"+0': 1000.0, '".5"+0': 0.5,
    '"5."+0': 5.0, '"+5"+0': 5.0, '(0.1+0.2)&""': "0.3", '0.000123456789012345&""': "0.000123456789012345",
    '0.0001&""': "0.0001", '999999999999999&""': "999999999999999", '1/3&""': "0.333333333333333",
    '-0.5&""': "-0.5", '2/3*1000&""': "666.666666666667", '123456789.123456789&""': "123456789.123456",
    "ROUNDUP(1.0000000001,0)": 2.0, "ROUNDDOWN(0.9999999999,0)": 0.0, "ROUND(0.4999999995,0)": 0.0,
    "ROUND(2.675,2)": 2.68, "ROUND(1234.5,-2)": 1200.0, "ROUNDDOWN(1234.5678,-5)": 0.0, "ROUND(2.5,0.9)": 3.0,
    'COUNT(TRUE,"1")': 2.0, "COUNT(A5)": 0.0, "SUM(A7)": 0.0, 'SUM("5",1)': 6.0, "COUNTA(A6)": 1.0,
    "COUNTA(A1:A13)": 12.0, "TRIM(P1)": "\ta b", "VLOOKUP(1,C1:D2,0,FALSE)": "#VALUE!",
    "VLOOKUP(1,C1:D2,3,FALSE)": "#REF!", "VLOOKUP(9,C1:D2,0,FALSE)": "#N/A", "HLOOKUP(1,C1:D2,0,FALSE)": "#VALUE!",
    "HLOOKUP(1,C1:D2,3,FALSE)": "#REF!", "INDEX(C1:D2,3,1)": "#REF!", "INDEX(C1:C2,2)": 2.0, "INDEX(C1:D1,2)": 3.0,
    "INDEX(C1:D2,1.9,1.9)": 1.0, "_xlfn.SWITCH(1,2,3,Q1)": 0.0, "_xlfn.SWITCH(1,2,3)": "#N/A",
    "EXP(709.78)": 1.7928227943945155e+308, "EXP(709.79)": "#NUM!", "s!K1": 1.0, "Données!A1": 7.0,
    "Größe+1": 2.0, '"a"<"B"': True, '"Z"<"a"': False, '" "<"a"': True,
    # ranges keep their shape beyond the used area of their sheet (U uses A1:A2 only; T uses A1:A10)
    "INDEX(U!A1:A100,50)": 0.0, "VLOOKUP(1,U!A1:D10,4,FALSE)": 0.0, 'COUNTIF(U!A1:A10,"")': 8.0,
    "_xlfn.XLOOKUP(2,U!A1:A10,T!A1:A10)": 20.0, "SUMPRODUCT(U!A1:A10,T!A1:A10)": 50.0,
    # second review
    'LEFT("abc",)': "", 'RIGHT("abc",)': "", "MATCH(2,C1:C2,)": 2.0, "ROUND(2.5,)": 3.0, "MOD(2^30,0.5)": 0.0,
    "MOD(-2^30,3)": 1.0, "_xlfn.XLOOKUP(2,C1:C2,C1:D1)": "#VALUE!", "_xlfn.XLOOKUP(3,C1:D1,C1:C2)": "#VALUE!",
    # third review
    "PMT(-2,1.5,100)": "#NUM!", "FV(-2,1.5,100)": "#NUM!", "PV(-2,1.5,100)": "#NUM!",
    "SUM(INDEX(A1:A13,3))": 0.0, "SUM(INDEX(A1:A13,7))": 0.0, "COUNT(INDEX(A1:A13,5))": 0.0,     # references
    "SUM(_xlfn.XLOOKUP(15,A2:A14,A1:A13))": 0.0, 'IF(FALSE,1,)&"x"': "x", 'IFERROR(1/0,)&"x"': "x",
    '+"x"': "x", "+TRUE": True, 'ISTEXT(+"5")': True, '-"x"': "#VALUE!", "COUNT(1,)": 2.0, "MAX(-1,)": 0.0,
    "MIN(1,)": 0.0, "AVERAGE(1,)": 0.5, "AND(TRUE,)": False, "OR(FALSE,)": False, "COUNTA(1,)": 2.0,
    "MEDIAN(1,)": 0.5, 'CONCATENATE("a",)': "a", 'SUBSTITUTE("aaa","aa","b",2)': "ab",
    "SUBTOTAL(9,G1:G3)": 10.0,      # cells using SUBTOTAL anywhere in their formula are not counted
    # fourth review: Excel adds left to right (fsum would give 1 and 2)
    "SUM(1E+16,1,-1E+16)": 0.0, "SUM(1E+16,1,1,-1E+16)": 0.0, "1E+16+1-1E+16": 0.0, "1+2^-49-1": 2.0 ** -49,
    'LEN(B30&"")': 20000.0, "LEN(B30)": 20000.0,
    # approximate lookups over one-type sorted vectors; ascending duplicates give the last
    "VLOOKUP(25,R1:S5,2,TRUE)": "c", "VLOOKUP(20,R1:S5,2)": "c", "VLOOKUP(-1,R1:S5,2,TRUE)": "#N/A",
    "VLOOKUP(99,R1:S5,2,TRUE)": "e", "HLOOKUP(25,R40:V41,2,TRUE)": "c", "HLOOKUP(40,R40:V41,2)": "e",
    "MATCH(2,V1:V7,1)": 6.0, "MATCH(2,V1:V7)": 6.0, "MATCH(2.5,V1:V7,2)": 6.0, "MATCH(25,W1:W5,-1)": 2.0,
    "MATCH(20,W1:W5,-1)": 3.0, "MATCH(50,W1:W5,-1)": "#N/A", "MATCH(-5,W1:W5,-1)": 5.0, 'MATCH("c",X1:X5,1)': 2.0,
    'MATCH("zzz",X1:X5,1)': 5.0, 'MATCH("a",X1:X5,1)': "#N/A", 'VLOOKUP("c",X1:X5,1,TRUE)': "banana",
    'MATCH("CHERRY",X1:X5)': 3.0, 'VLOOKUP(25,R1:S5,2,"x")': "#VALUE!",
    # IPMT/PPMT(rate, per, nper, pv, [fv], [type]); Excel accepts 1 <= per < nper + 1
    "IPMT(0.1/12,1,36,8000)": -66.66666666666667, "IPMT(0.1,3,3,8000)": -292.44712990936563,
    "PPMT(0.1/12,1,24,2000)": -75.62318600836633, "PPMT(0.1,2,10,200000,0,0)": -13803.986874152555,
    "IPMT(0.05,1,10,1000,0,1)": 0.0, "IPMT(0.05,2,10,1000,0,1)": -43.833115477835385,
    "PPMT(0.05,1,10,1000,0,1)": -123.33769044329205, "PPMT(0.05,2,10,1000,500,1)": -119.25686244818498,
    "IPMT(0.05,2,10,1000,0,-1)": -43.833115477835385, "IPMT(0.05,2,10,1000,300)": -44.83220262724531,
    "PPMT(0.05,3,10,-1000,300,1)": 58.435862599610644, "IPMT(-0.05,3,10,1000)": 37.85086274638148,
    "IPMT(0,2,10,1000)": 0.0, "PPMT(0,2,10,1000)": -100.0, "IPMT(0.05,10.5,10,1000)": -3.1210508094987226,
    "IPMT(0.05,1.5,10,1000,0,1)": -45.74916993476077, "IPMT(0.05,1,0.5,1000)": -50.0,
    "IPMT(0.05,0.999,10,1000)": "#NUM!", "IPMT(0.05,11,10,1000)": "#NUM!", "IPMT(0.05,2,0,1000)": "#NUM!",
    # match_type counts by its sign; any non-zero type means payments at the start of the period
    "MATCH(2,V1:V7,0.5)": 6.0, "MATCH(2,V1:V7,1.5)": 6.0, "MATCH(25,W1:W5,-0.5)": 2.0, "MATCH(25,R1:R5,0.5)": 3.0,
    "PMT(0.05,10,1000,0,0.5)": -123.33769044329205, "FV(0.05,10,-100,0,2)": 1320.6787162326273,
    "PV(0.05,10,-100,0,0.5)": 810.7821675644054, "IPMT(0.05,2,10,1000,0,0.5)": -43.833115477835385,
    "PPMT(0.05,2,10,1000,0,2)": -79.50457496545665, 'PMT(0.05,10,1000,0,"x")': "#VALUE!",
    # SUMPRODUCT evaluates its arguments cell by cell
    "SUMPRODUCT(--(C1:C2<D1:D2))": 2.0, "SUMPRODUCT((C1:C2<D1:D2)*1)": 2.0, "SUMPRODUCT((C1:C2<D1:D2))": 0.0,
    "SUMPRODUCT(--(A1:A13=5))": "#N/A", "SUMPRODUCT(C1:C2*D1:D1)": 9.0, "SUMPRODUCT(-A1:A4)": "#VALUE!", "SUMPRODUCT(C1:C2*2,D1:D2)": 22.0,
    "SUMPRODUCT(--(A1:A4>1))": 3.0, "SUMPRODUCT(C1:D2-1)": 6.0, "SUMPRODUCT((C1:C2>1)*D1:D2)": 4.0,
    'SUMPRODUCT(--(C1:C2&""="1"))': 1.0, "SUMPRODUCT(1/(C1:C2-1))": "#DIV/0!", "SUMPRODUCT(--(Größe<C1:C2))": 1.0,
    "SUMPRODUCT(+C1:C2,-D1:D2)": -11.0,
    # DATEDIF: whole months by day of month; MD's negative days after a short February; serials truncated
    'DATEDIF(DATE(2020,1,31),DATE(2020,3,1),"MD")': -1.0, 'DATEDIF(DATE(2015,1,31),DATE(2015,3,1),"md")': -2.0,
    'DATEDIF(DATE(2020,2,29),DATE(2021,2,28),"MD")': 30.0, 'DATEDIF(DATE(2020,2,29),DATE(2021,2,28),"m")': 11.0,
    'DATEDIF(DATE(2020,2,29),DATE(2024,2,29),"Y")': 4.0, 'DATEDIF(DATE(2021,3,1),DATE(2024,2,29),"YM")': 11.0,
    'DATEDIF(DATE(2026,10,2),DATE(2026,11,30),"d")': 59.0, 'DATEDIF(DATE(2023,3,15),DATE(2023,12,10),"YD")': 270.0,
    'DATEDIF(DATE(2023,9,10),DATE(2025,2,1),"yd")': 144.0, 'DATEDIF(45000.9,45001.1,"d")': 1.0,
    'DATEDIF(45000.2,45000.9,"D")': 0.0, 'DATEDIF(45001.9,45000.2,"d")': "#NUM!", 'DATEDIF(45000,45100,"X")': "#NUM!",
    'DATEDIF(45000,45100,"")': "#NUM!", 'DATEDIF(45000,1/0,"d")': "#DIV/0!", 'DATEDIF(45000,45100,1/0)': "#DIV/0!",
}
COL = 26


def _book(path, formulas: dict):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    for ref, v in DATA.items():
        ws[ref] = v
    for i, f in enumerate(formulas, 1):
        ws.cell(row=i, column=COL, value="=" + f)
    wb.create_sheet("Données")["A1"] = 7
    u = wb.create_sheet("U")
    u["A1"], u["A2"] = 1, 2
    t = wb.create_sheet("T")
    for r in range(1, 11):
        t.cell(row=r, column=1, value=10 * r)
    wb.defined_names["Größe"] = DefinedName("Größe", attr_text="S!$K$1")
    wb.defined_names["rel"] = DefinedName("rel", attr_text="S!B1")
    wb.save(path)
    return path


def _same(got, want) -> bool:
    if isinstance(want, bool):
        return got is want
    if isinstance(want, float):
        return isinstance(got, float) and not isinstance(got, bool) and (got == want or math.isclose(
            got, want, rel_tol=1e-14))      # Excel's PMT/FV powers differ from C's in the last bits
    return str(got) == want if isinstance(got, ExcelError) else got == want


def test_semantics_ground_truth(tmp_path):
    p = _book(tmp_path / "sem.xlsx", SEM)
    ev = Evaluator(load_model(SafePackage(p.read_bytes(), name=p.name)))
    bad = [(f, ev.value("S", i, COL), want) for i, (f, want) in enumerate(SEM.items(), 1)
           if not _same(ev.value("S", i, COL), want)]
    assert not bad, bad


@pytest.mark.skipif(os.environ.get("IRONXL_EXCEL") != "1" or not B.excel_path(),
                    reason="needs desktop Microsoft Excel and IRONXL_EXCEL=1")
def test_semantics_are_what_excel_computes(tmp_path):
    p = _book(tmp_path / "sem.xlsx", SEM)
    res = B.excel_compute(p, {"S": [[i, COL] for i in range(1, len(SEM) + 1)]})
    assert not res.failed, res.failed
    bad = [(f, res.values.get(("S", i, COL)), want) for i, (f, want) in enumerate(SEM.items(), 1)
           if not (isinstance(want, bool) and res.values.get(("S", i, COL)) is want
                   or not isinstance(want, bool) and _same(res.values.get(("S", i, COL)), want))]
    assert not bad, bad


REFUSED = [
    "B1:B3",                     # a normal formula's multi-cell result: Excel intersects with the formula's row
    "INDEX(C1:D2,0,1)", "INDEX(C1:D2,2)", "CONCATENATE(C1:C2)",
    '"$5"+0', '"1,000"+0', '"50%"+0', '"1/2/2020"+0', '"1_0"+0',      # locale-dependent coercion
    '1E+15&""', '0.00001&""',     # Excel's own long-number text
    '"a-c"<"ab"', 'COUNTIF(A1:A13,"<x")',      # Excel's collation
    "(-8)^(1/3)", "0.1+0.2=0.3",
    "COUNTIF(A1:A13,5)",          # numeric criteria over numeric text ("5")
    'MATCH("a*",A1:A13,0)', "MATCH(H5,A1:A13,0)", "COUNTIF(A1:A13,H5)", 'COUNTIF(A1:A13,">")',
    "PMT(0.1,10000,100)",         # an intermediate overflows
    "SUM(A1",                     # does not tokenize
    "SUM(Tb)", "Nope+1",          # a table name, or a name the source does not define: never a guessed #NAME?
    "MOD(2^60,3)", "MOD(1E+300,7)",     # Excel: #NUM! from a quotient somewhere between 2^40 and 2^52
    '"\u0665"+0',                # a non-ASCII digit
    'UPPER("\u00df")', 'LOWER("\u0130")',     # Excel keeps the character; Python changes the length
    'LEN("\U0001F600ab")', 'LEFT("\U0001F600ab",1)',     # Excel counts UTF-16 units
    "PRODUCT(2,)", "NPV(0.1,,1)",     # Excel skips an empty argument here
    "IFERROR(1/0)", "IF()", "rel+0",     # argument count; a relative defined name
    # Excel stores 0 for these when the subtraction is the formula's last operation, but not inside it
    "A20-A21-A22", "SUM(A20,-A21,-A22)", "1+2^-50-1", "(0.1+0.2-0.3)*1",
    'LOWER("\u03a3")',                 # Excel: final sigma; Python: medial sigma
    'COUNTIF(A1:A13,"' + "a" * 256 + '")',      # Excel: #VALUE!
    "B30&B30", "CONCATENATE(B30,B30)", 'SUBSTITUTE(B30,"a","aa")',    # beyond Excel's 32,767 characters
    "B35&B35",                    # 40,000 UTF-16 units (20,000 code points)
    # approximate lookups where Excel's binary search decides: unsorted, a blank, mixed types, another type,
    # and MATCH -1 onto a repeated value
    "MATCH(2,Y1:Y3,1)", "VLOOKUP(5,R1:S6,2)", "MATCH(5,A1:A13,1)", 'MATCH("b",R1:R5)', "MATCH(2,Y5:Y7,-1)",
    "IPMT(-1,2,10,1000,0,1)",     # Excel: #NUM!
    "SUMPRODUCT(C1:C2*C1:D1)", "SUMPRODUCT(ISNUMBER(C1:C2)*1)",     # broadcasting; a function in array context
    'DATEDIF(DATE(2023,1,24),DATE(2023,6,23),"YD")',     # Excel's YD over the end of February follows no rule found
    'DATEDIF(10,45000,"d")', 'DATEDIF("2020-01-01",45000,"d")', "DATEDIF(45000,45100,1)",
]


@pytest.mark.parametrize("formula", REFUSED)
def test_refused_not_guessed(tmp_path, formula):
    p = _book(tmp_path / "r.xlsx", [formula])
    with pytest.raises(Unverifiable):
        Evaluator(load_model(SafePackage(p.read_bytes(), name=p.name))).value("S", 1, COL)


class _Chain:
    def cell(self, s, r, c):
        return Cell(None, f"A{r - 1}+1") if r > 1 else Cell(1.0, None)

    def sheet_names(self):
        return ["S"]

    def defined_name(self, n, s):
        return None

    def used_bounds(self, s):
        return (5000, 1)


def test_deep_chain_is_refused_not_a_crash():
    with pytest.raises(Unverifiable):
        Evaluator(_Chain()).value("S", 3000, 1)
    assert Evaluator(_Chain()).value("S", 50, 1) == 50.0


def test_copy_off_the_sheet_is_ref_error():
    assert translate_formula_copy("A1+B1", 0, -1) == "#REF!+A1"
    assert translate_formula_copy("A1+B2+Sheet2!C1+$A$1", -1, 0) == "#REF!+B1+Sheet2!#REF!+$A$1"
    assert translate_formula_copy("XFD1", 0, 1) == "#REF!"


def test_insert_never_pushes_past_the_last_row():
    r = translate_formula_structural("SUM(A2:A1048576)+A1048576", "S", StructuralEdit("S", "row", 1, 1))
    assert r.text == "SUM(A3:A1048576)+#REF!" and r.ref_errors == 1
    # what Excel does (checked by inserting a row through Excel): a full-height span stays full height
    for f, want in [("SUM(A1:A1048576)+SUM($1:$1048576)+SUM(A:A)", "SUM(A1:A1048576)+SUM($1:$1048576)+SUM(A:A)"),
                    ("SUM(A1048575:A1048576)+SUM(A1:A1048575)", "SUM(A1048576:A1048576)+SUM(A2:A1048576)")]:
        assert translate_formula_structural(f, "S", StructuralEdit("S", "row", 1, 1)).text == want
    assert translate_formula_structural("SUM(A1:A1048576)", "S", StructuralEdit("S", "row", 3, -1)).text == \
        "SUM(A1:A1048576)"
    assert translate_formula_structural("SUM(A1:XFD1)", "S", StructuralEdit("S", "col", 1, 1)).text == "SUM(A1:XFD1)"


def test_ranges_containing_the_region_grow_with_appended_rows():
    ext = Extension("TB", 2, 11, 1, 5, 1)
    edit = StructuralEdit("TB", "row", 12, 1, (ext,))
    r = translate_formula_structural("SUM(TB!C2:C11)+SUM(TB!C1:C11)", "Controls", edit)
    assert r.text == "SUM(TB!C2:C12)+SUM(TB!C1:C12)" and r.extended == 2
    with pytest.raises(UnsupportedOperationError):      # ends with the region, starts inside it: never guessed
        translate_formula_structural("SUM(TB!C10:C11)", "Controls", edit)
    # a single cell on the last row (a closing balance) stays, as in Excel
    assert translate_formula_structural("TB!C11+SUM(TB!C11:C11)", "Controls", edit).text == "TB!C11+SUM(TB!C11:C11)"
    # a total over two sections grows when rows are appended to the second (rows 5-7 and 11-13)
    two = StructuralEdit("S", "row", 14, 1, (Extension("S", 11, 13, 1, 2, 1),))
    assert translate_formula_structural("SUM(B5:B13)+SUM(B5:B7)", "S", two).text == "SUM(B5:B14)+SUM(B5:B7)"
    # another sheet's ranges spanning an earlier section and the grown one (KPI reading Report)
    rep = StructuralEdit("Report", "row", 15, 2, (Extension("Report", 11, 14, 1, 2, 2),))
    r = translate_formula_structural('SUM(Report!B4:B14)+COUNT(Report!B4:B14)+SUMIF(Report!A4:A14,"Software",'
                                     'Report!B4:B14)', "KPI", rep)
    assert r.text == ('SUM(Report!B4:B16)+COUNT(Report!B4:B16)+SUMIF(Report!A4:A16,"Software",Report!B4:B16)')


def test_formulas_inside_a_growing_region():
    e = StructuralEdit("S", "row", 7, 1, (Extension("S", 4, 6, 1, 4, 1),))     # rows 4-6 grow by one

    def grow(f, row):
        return translate_formula_structural(f, "S", e, row).text

    assert grow("SUM($B$4:B6)", 6) == "SUM($B$4:B6)"                  # a running balance: its copy covers row 7
    assert grow("B4/SUM($B$4:$B$6)", 4) == "B4/SUM($B$4:$B$7)"        # an absolute end: a share of the total
    assert grow("SUM(B4:B6)", 7) == grow("SUM(B4:B6)", None) == "SUM(B4:B7)"     # the total row; a name
    assert translate_formula_structural("SUM(S!$B$4:B6)", "Other", e, 6).text == "SUM(S!$B$4:B7)"   # another sheet
    assert grow("SUM(B5:$B$6)", 5) == "SUM(B5:$B$7)"                  # a remaining balance: from its own row
    assert grow("SUM(B4:$B$6)", 4) == "SUM(B4:$B$7)"
    for f, row in [("SUM(B4:B6)", 4),           # relative end, not its own row
                   ("SUM(B5:$B$6)", 4), ("SUM($B$5:$B$6)", 5)]:     # starting inside, not (relatively) on its row
        with pytest.raises(UnsupportedOperationError):
            grow(f, row)


def _appended(tmp_path, columns):
    """Payments rows 4-6 (100, 200, 300) with ``columns`` per row; Erin is appended and all amounts change.
    Asserts ready + verified and returns the cached values of rows 4-8 from column B on."""
    import sys
    sys.path.insert(0, os.path.dirname(__file__))
    from test_source_semantics import _MOVE, _amended
    import ironxl
    rows = [["Payments FY2025"], [], ["Name", "Amount"] + [h for h, _ in columns]] + [
        [n, v] + [f(r) for _, f in columns] for r, (n, v) in enumerate([("Alice", 100), ("Bob", 200), ("Carol", 300)], 4)
    ] + [["Total", "=SUM(B4:B6)"] + [None] * len(columns)]
    p, _ = _amended(tmp_path, rows, [["name", "amount"], ["Alice", 110], ["Bob", 210], ["Carol", 310],
                                     ["Erin", 400]], _MOVE)
    assert p.status == "ready", [e.message for e in p.exceptions]
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"
    ws = openpyxl.load_workbook(tmp_path / "o.xlsx", data_only=True).active
    return [[ws.cell(r, c).value for c in range(2, 3 + len(columns))] for r in range(4, 9)]


def test_appended_records_keep_a_running_balance(tmp_path):
    got = _appended(tmp_path, [("Cumulative", lambda r: f"=SUM($B$4:B{r})"),
                               ("Share", lambda r: f"=B{r}/SUM($B$4:$B$6)")])
    assert got == [[110, 110, 110 / 1030], [210, 320, 210 / 1030], [310, 630, 310 / 1030],
                   [400, 1030, 400 / 1030], [1030, None, None]], got


def test_appended_records_keep_a_remaining_balance(tmp_path):
    got = _appended(tmp_path, [("Remaining", lambda r: f"=SUM(B{r}:$B$6)")])
    assert got == [[110, 1030], [210, 920], [310, 710], [400, 400], [1030, None]], got


def test_sheet_names_match_caselessly():
    r = translate_formula_structural("tb!C12+SUM(Tb!C2:C20)", "IS", StructuralEdit("TB", "row", 5, 2))
    assert r.text == "tb!C14+SUM(Tb!C2:C22)"
    g = DependencyGraph()
    g.add(analyse_formula(("IS", 1, 1), "tb!C12*2"))
    g.add(analyse_formula(("TB", 12, 3), "C11+1"))
    assert g.downstream({("TB", 11, 3)}) == {("TB", 12, 3), ("IS", 1, 1)}


def test_graph_dependencies_not_statically_known():
    names = {"base": "S!$A$1", "twice": "base*2", "loop": "loop+1", "near": "S!B1"}
    resolve = lambda n, s: names.get(n.lower())     # noqa: E731
    g = DependencyGraph()
    for key, f in [(("S", 1, 2), "INDIRECT(\"A\"&1)"), (("S", 2, 2), "SUM(A1:INDEX(C1:C5,5))"),
                   (("S", 3, 2), "twice+1"), (("S", 4, 2), "SUM(Table1[Amount])"), (("S", 5, 2), "loop"),
                   (("S", 6, 2), "D1+1"), (("S", 7, 2), "SUM(Tb)"),
                   (("S", 8, 2), "near*2")]:      # Tb: a table, not a defined name
        g.add(analyse_formula(key, f, resolve))
    assert ("S", 1, 1, 1, 1) in g.formulas[("S", 3, 2)].refs          # twice -> base -> S!$A$1
    opaque = {("S", 1, 2), ("S", 2, 2), ("S", 4, 2), ("S", 7, 2), ("S", 8, 2)}
    assert g.downstream({("S", 1, 1)}) == opaque | {("S", 3, 2)}
    assert g.downstream({("S", 3, 3)}) == opaque   # C3: only via INDEX's range end


def test_opaque_formulas_are_not_static_dependents():
    import time
    g = DependencyGraph()
    for r in range(1, 8001):
        g.add(analyse_formula(("S", r, 2), f"OFFSET(A{r},0,0)+A{r}"))
    t = time.perf_counter()
    assert all(set(g.dependents_of_cell(("S", r, 1))) == {("S", r, 2)} for r in range(1, 8001))
    assert time.perf_counter() - t < 2
    assert len(g.downstream({("S", 1, 3)})) == 8000


def test_non_ascii_names_and_quoted_braces_tokenize():
    assert [t.kind for t in T.tokenize("\u00b5s+1")] == [T.OPERAND, T.INFIX, T.NUMBER]
    toks = T.tokenize("Données!A1+Größe")
    assert [(t.kind, t.sub) for t in toks] == [(T.OPERAND, "ref"), (T.INFIX, ""), (T.OPERAND, "name")]
    assert [t.text for t in T.tokenize('INDEX({"a}b",1},1)')][1] == '{"a}b",1}'


def test_bool_equals_only_bool_and_number_text_is_linear():
    import time
    from ironxl.formulas.evaluator import _num, values_equal
    assert not values_equal(True, 1.0) and not values_equal(0.0, False) and values_equal(True, True)
    t = time.perf_counter()
    assert _num("1" * 8000 + "x") == ExcelError("#VALUE!")
    assert time.perf_counter() - t < 0.2


def test_sheet_names_use_simple_case_mapping():
    from ironxl.formulas.references import ambiguous_sheet_names, sheet_key
    assert sheet_key("TB") == sheet_key("tb") and sheet_key("Straße") != sheet_key("Strasse")
    assert ambiguous_sheet_names(["Straße", "Strasse"]) and not ambiguous_sheet_names(["TB", "IS"])
    r = translate_formula_structural("Straße!A5+Strasse!A5", "X", StructuralEdit("Strasse", "row", 1, 1))
    assert r.text == "Straße!A5+Strasse!A6"
    g = DependencyGraph()
    g.add(analyse_formula(("X", 1, 1), "Straße!A5"))
    assert g.downstream({("Strasse", 5, 1)}) == set()

    class Two(_Chain):
        def sheet_names(self):
            return ["Straße", "Strasse"]
    with pytest.raises(Unverifiable):
        Evaluator(Two()).evaluate("Straße!A1", "Straße")


def test_structured_references_become_the_tables_a1_ranges():
    from ironxl.formulas.engine_form import TableDef, engine_formula
    t = {"ORDERS": TableDef("Orders", "O's", 2, 1, 8, 4, 1, 1, ("Order", "Qty", "Unit Price", "A]b"))}

    def a1(f, sheet="O's", row=4, col=4):
        return engine_formula(f, sheet, row, t, col)

    assert a1("Orders[[#This Row],[Qty]]*[@[Unit Price]]") == "'O''s'!$B$4*'O''s'!$C$4"
    assert a1("SUM(Orders[Qty])+COUNTA(Orders[#All])+SUM(Orders[[Qty]:[Unit Price]])") == \
        "SUM('O''s'!$B$3:$B$7)+COUNTA('O''s'!$A$2:$D$8)+SUM('O''s'!$B$3:$C$7)"
    assert a1("Orders[#Headers]&Orders[[#Totals],[A']b]]&Orders[[#Data],[#Totals],[Qty]]&Orders[]") == \
        "'O''s'!$A$2:$D$2&'O''s'!$D$8&'O''s'!$B$3:$B$8&'O''s'!$A$3:$D$7"
    assert a1("--(Orders[Qty]>1)") == "-(-(('O''s'!$B$3:$B$7>1)))"
    for bad, sheet, row in [("Orders[Nope]", "O's", 4), ("[@Qty]", "Other", 4), ("Orders[[#This Row],[Qty]]", "O's", 2),
                            ("Orders[[#This Row],[Qty]]", "O's", None), ("Nope[Qty]", "O's", 4), ("--A1 A1:B2", "O's", 4)]:
        assert a1(bad, sheet, row) is None, bad


def test_the_evaluator_reads_structured_references_through_the_sources_tables():
    from ironxl.formulas.engine_form import TableDef

    class Book(_Chain):
        def cell(self, s, r, c):
            return Cell(formula="SUM(T[Qty])*[@Qty]") if (r, c) == (3, 3) else Cell(value=float(r) if c == 2 else None)

        def sheet_names(self):
            return ["S"]

        def used_bounds(self, s):
            return 4, 3

        def table_defs(self):
            return {"T": TableDef("T", "S", 1, 1, 4, 3, 1, 0, ("Key", "Qty", "Out"))}

    assert Evaluator(Book()).value("S", 3, 3) == (2 + 3 + 4) * 3
    with pytest.raises(Unverifiable):           # without the tables: refused, never guessed
        Evaluator(type("NoTables", (Book,), {"table_defs": None})()).value("S", 3, 3)


def test_an_unqualified_this_row_reference_belongs_to_the_table_holding_the_cell():
    # two tables on the same rows: [@Qty] in I3 is Actual's G3, not Budget's B3
    from ironxl.formulas.engine_form import TableDef, engine_formula
    t = {"BUDGET": TableDef("Budget", "S", 2, 1, 5, 4, 1, 0, ("Item", "Qty", "Price", "Amount")),
         "ACTUAL": TableDef("Actual", "S", 2, 6, 5, 9, 1, 0, ("Item", "Qty", "Price", "Amount"))}
    assert engine_formula("[@Qty]*[@Price]", "S", 3, t, 9) == "'S'!$G$3*'S'!$H$3"
    assert engine_formula("[@Qty]*[@Price]", "S", 3, t, 4) == "'S'!$B$3*'S'!$C$3"
    for col in (5, None):                     # between the tables; the cell's column unknown
        assert engine_formula("[@Qty]", "S", 3, t, col) is None
