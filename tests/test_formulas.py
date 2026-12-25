import pytest
from hypothesis import given, settings, strategies as st

from ironxl.formulas import parser as P, tokenizer as T
from ironxl.formulas.evaluator import Cell, Evaluator, ExcelError, Unverifiable
from ironxl.formulas.graph import DependencyGraph, analyse_formula
from ironxl.formulas.references import idx_to_col, parse_ref, to_r1c1
from ironxl.formulas.translate import (Extension, StructuralEdit, rewrite_single_ref_row, translate_formula_copy,
                                       translate_formula_structural)

FORMULAS = [
    "SUM(B2:B10)", "'My Sheet'!$C$5*2", 'IF(A1>=0,"x""y",-A2%)', "Table1[[#This Row],[Amt]]+1", "[1]Sheet1!A1",
    "SUM(A:A)+SUM(3:5)", "A1:INDEX(B1:B5,2)", "1.5E+3+B2", "Sheet1!#REF!+1", "-TB!C5", "SUM(A1 B1:C3)", "(A1,B1)",
    "_xlfn.XLOOKUP(A1,B:B,C:C)", "{1,2;3,4}", "ROUND(NetIncome-('Income Statement'!B12-'Income Statement'!B21),2)",
    "A1&\" \"&B1", "NOT(TRUE)", "#N/A", "Sheet1:Sheet3!A1",
]


@pytest.mark.parametrize("f", FORMULAS)
def test_tokenizer_is_lossless_and_parses(f):
    toks = T.tokenize(f)
    assert T.render(toks) == f
    P.parse(f)


@given(st.lists(st.sampled_from(["A1", "$B$2", "Sheet2!C3", "'X Y'!D$4", "SUM(A1:A9)", "1", '"t"', "TRUE",
                                 "MAX(B1,2)", "-C5", "Name1"]), min_size=1, max_size=6),
       st.lists(st.sampled_from(["+", "-", "*", "/", "&", "^", "<>", ">="]), min_size=5, max_size=5))
@settings(max_examples=200, deadline=None)
def test_tokenizer_roundtrip_property(operands, ops):
    f = operands[0] + "".join(o + x for o, x in zip(ops, operands[1:]))
    assert T.render(T.tokenize(f)) == f
    P.parse(f)


def test_reference_parsing_and_r1c1():
    r = parse_ref("'Trial Balance'!$C$4:C11")
    assert r.sheet == "Trial Balance" and r.bounds() == (4, 3, 11, 3)
    assert to_r1c1(parse_ref("B5"), 5, 4) == "R[0]C[-2]"
    assert to_r1c1(parse_ref("$B$5"), 9, 9) == "R5C2"
    assert parse_ref("TotalRevenue") is None
    assert idx_to_col(28) == "AB"


def test_structural_insert_semantics():
    e = StructuralEdit("TB", "row", 5, 2)
    r = translate_formula_structural("SUM(TB!C2:C10)+TB!$C$5+TB!C4+Other!C9", "IS", e)
    assert r.text == "SUM(TB!C2:C12)+TB!$C$7+TB!C4+Other!C9"   # absolute refs move under structural edits


def test_structural_delete_creates_ref_errors_and_shrinks():
    r = translate_formula_structural("SUM(C2:C10)+C5+C12", "TB", StructuralEdit("TB", "row", 5, -2))
    assert r.text == "SUM(C2:C8)+#REF!+C10" and r.ref_errors == 1


def test_append_below_range_needs_membership_extension():
    plain = translate_formula_structural("SUM(C2:C10)", "TB", StructuralEdit("TB", "row", 11, 1))
    assert plain.text == "SUM(C2:C10)"           # Excel semantics: appended row not included
    ext = Extension("TB", 2, 10, 1, 3, 1)
    r = translate_formula_structural("SUM(C2:C10)+C10+SUM(E2:E10)", "TB", StructuralEdit("TB", "row", 11, 1, (ext,)))
    assert r.text == "SUM(C2:C11)+C10+SUM(E2:E10)" and r.extended == 1


def test_copy_moves_only_relative_parts():
    assert translate_formula_copy("B5*$C$1+Sheet2!D5+$A5", 2, 0) == "B7*$C$1+Sheet2!D7+$A7"


def test_link_retarget_preserves_spelling():
    assert rewrite_single_ref_row("-'TB'!$C5", 9) == "-'TB'!$C9"


@given(st.integers(1, 50), st.integers(1, 50), st.integers(1, 30), st.integers(1, 5))
@settings(max_examples=300, deadline=None)
def test_insert_then_delete_is_identity(r1, span, at, n):
    r2 = r1 + span
    f = f"SUM(S!B{r1}:B{r2})+S!$C${r1}"
    ins = translate_formula_structural(f, "S", StructuralEdit("S", "row", at, n))
    back = translate_formula_structural(ins.text, "S", StructuralEdit("S", "row", at, -n))
    assert back.text == f and back.ref_errors == 0


class Src:
    def __init__(self, cells, names=None):
        self.cells, self.names = cells, names or {}

    def cell(self, s, r, c):
        v = self.cells.get((s, r, c))
        if isinstance(v, str) and v.startswith("="):
            return Cell(None, v[1:])
        return Cell(v, None)

    def sheet_names(self):
        return sorted({k[0] for k in self.cells}) or ["S"]

    def defined_name(self, n, s):
        return self.names.get(n.lower())

    def used_bounds(self, s):
        ks = [k for k in self.cells if k[0] == s]
        return (max(k[1] for k in ks), max(k[2] for k in ks)) if ks else (0, 0)


def test_evaluator_excel_semantics():
    cells = {("S", 1, 1): 10.0, ("S", 2, 1): 20.0, ("S", 3, 1): "x", ("S", 4, 1): None,
             ("S", 1, 2): "=SUM(A1:A4)", ("S", 2, 2): "=A1/0", ("S", 3, 2): "=IFERROR(B2,-1)",
             ("S", 4, 2): '=SUMIF(A1:A3,">15")', ("S", 5, 2): "=ROUND(2.5,0)+ROUND(-2.5,0)",
             ("S", 6, 2): "=Total*2", ("S", 7, 2): "=A4+1", ("S", 8, 2): '=IF(A3="X","eq","ne")'}
    ev = Evaluator(Src(cells, {"total": "S!$A$1"}))
    assert ev.value("S", 1, 2) == 30.0
    assert ev.value("S", 2, 2) == ExcelError("#DIV/0!")
    assert ev.value("S", 3, 2) == -1
    assert ev.value("S", 4, 2) == 20.0
    assert ev.value("S", 5, 2) == 0.0           # half away from zero: 3 + -3
    assert ev.value("S", 6, 2) == 20.0
    assert ev.value("S", 7, 2) == 1.0
    assert ev.value("S", 8, 2) == "eq"          # case-insensitive comparison


def test_evaluator_refuses_unknown_functions():
    ev = Evaluator(Src({("S", 1, 1): "=XLOOKUP(1,A2:A3,B2:B3)", ("S", 1, 2): "=NOW()"}))
    with pytest.raises(Unverifiable):
        ev.value("S", 1, 1)
    with pytest.raises(Unverifiable):
        ev.value("S", 1, 2)


def test_dependency_graph_and_cycles():
    g = DependencyGraph()
    g.add(analyse_formula(("S", 1, 2), "A1+B2"))
    g.add(analyse_formula(("S", 2, 2), "B1*2"))
    g.add(analyse_formula(("S", 3, 2), "SUM(A1:A10)"))
    assert g.cycles() == [[("S", 1, 2), ("S", 2, 2)]]
    assert g.downstream({("S", 5, 1)}) == {("S", 3, 2)}
