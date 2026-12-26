"""Array results that fill more than one cell: dynamic arrays (Excel 365 spills) and legacy array formulas.

The writer's own engine computes no array results. Excel supplies the whole result and, for a dynamic array,
its size; the formulas engine then has to compute the same result itself (from the formula's precedents, at
the size of its own result) before any of it is certified. Excel alone never certifies an array result.

The stand-in Excel runs everywhere; the ``real_excel`` tests repeat the main cases against Microsoft Excel
(Windows with Excel, IRONXL_EXCEL=1) on references Excel itself saved.
"""
from __future__ import annotations

import importlib
import re
import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.worksheet.formula import ArrayFormula

import generator as G
import ironxl
from ironxl.formulas.evaluator import ExcelError
from test_excel_semantics import _cached, _checks, _excel_saved_reference, _run, _with_caches, real_excel

B = importlib.import_module("ironxl.verify.backends")
V = importlib.import_module("ironxl.verify.verifier")

OLD_QTY = [i * 3 for i in range(2, 7)]          # the reference's Data!B2:B6
NEW_QTY = list(range(2, 9))                     # the plan's Data!B2:B8 (seven rows)

_METADATA = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<metadata xmlns="http://schemas.'
             'openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/'
             'spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" '
             'minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" '
             'rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>'
             '</metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-'
             '496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst>'
             '</bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>')


def _reference(tmp_path: Path, arrays: list[tuple], calc: dict | None = None, caches: dict | None = None,
               values: dict | None = None) -> Path:
    """flat_table plus a Calc sheet with array formulas and their stored results.

    ``arrays``: (anchor, range, formula, stored results by row, dynamic). Dynamic arrays are marked as Excel
    marks them (cell metadata pointing at XLDAPR)."""
    ref = G.flat_table(tmp_path / "flat.xlsx", n=5)
    wb = openpyxl.load_workbook(ref)
    ws = wb.create_sheet("Calc")
    for addr, f in (calc or {}).items():
        ws[addr] = f
    for addr, v in (values or {}).items():
        ws[addr] = v
    anchor_caches = {}
    for anchor, rng, formula, stored, _dyn in arrays:
        ws[anchor] = ArrayFormula(rng, formula)
        r0, c0 = ws[anchor].row, ws[anchor].column
        for i, line in enumerate(stored):
            for j, v in enumerate(line):
                if (i, j) != (0, 0):
                    ws.cell(r0 + i, c0 + j, v)
        anchor_caches[anchor] = str(stored[0][0])
    wb.save(ref)
    _with_caches(ref, "xl/worksheets/sheet2.xml", {**anchor_caches, **(caches or {})})
    text_anchors = [a for a, _r, _f, stored, _d in arrays if isinstance(stored[0][0], str)]
    if text_anchors:                     # a text result is stored as t="str" on the formula cell
        def as_text(xml: str) -> str:
            for a in text_anchors:
                xml = re.sub(rf'<c r="{a}"', f'<c r="{a}" t="str"', xml, count=1)
            return xml
        _rewrite(ref, "xl/worksheets/sheet2.xml", as_text)
    dynamic = [a for a, *_x, dyn in arrays if dyn]
    if dynamic:
        out = ref.with_name("dyn.xlsx")
        with zipfile.ZipFile(ref) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                data = zin.read(info.filename)
                if info.filename == "xl/worksheets/sheet2.xml":
                    text = data.decode()
                    for a in dynamic:
                        text, n = re.subn(rf'<c r="{a}"', f'<c r="{a}" cm="1"', text, count=1)
                        assert n == 1
                    data = text.encode()
                elif info.filename == "[Content_Types].xml":
                    data = data.replace(b"</Types>", b'<Override PartName="/xl/metadata.xml" ContentType="application/'
                                        b'vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>')
                elif info.filename == "xl/_rels/workbook.xml.rels":
                    data = data.replace(b"</Relationships>", b'<Relationship Id="rIdMeta1" Type="http://schemas.'
                                        b'openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" '
                                        b'Target="metadata.xml"/></Relationships>')
                zout.writestr(info, data)
            zout.writestr("xl/metadata.xml", _METADATA)
        out.replace(ref)
    return ref


def _rewrite(path: Path, part: str, fn) -> None:
    raw = path.read_bytes()
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == part:
                data = fn(data.decode()).encode()
            zout.writestr(info, data)
    assert tmp.read_bytes() != raw
    tmp.replace(path)


def _col(vals) -> list:
    return [[float(v)] for v in vals]


class _FakeExcel:
    """Stands in for Excel: answers the writer's requests from ``values``/``arrays``; when verifying, agrees
    with whatever is stored unless ``verify_arrays`` says otherwise."""

    def __init__(self, values=None, arrays=None, verify_arrays=None):
        self.values, self.arrays, self.verify_arrays = values or {}, arrays or {}, verify_arrays or {}
        self.requests = []

    def compute(self, path, cells, timeout=None, arrays=None):
        self.requests.append({"cells": {s: sorted(map(tuple, ks)) for s, ks in cells.items()},
                              "arrays": {s: sorted(map(tuple, ks)) for s, ks in (arrays or {}).items()}})
        res = B.BackendResult("excel", True, mode="fake Excel")
        for s, ks in cells.items():
            for r, c in ks:
                if (s, r, c) in self.values:
                    res.values[(s, r, c)] = self.values[(s, r, c)]
        for s, ks in (arrays or {}).items():
            for r, c in ks:
                if (s, r, c) in self.arrays:
                    res.arrays[(s, r, c)] = self.arrays[(s, r, c)]
                    res.values[(s, r, c)] = self.arrays[(s, r, c)][3][0][0]
        return res

    def run(self, path, model, timeout=None):
        res = B.BackendResult("excel", True, mode="fake Excel")
        for s, r, c, ci in model.formula_cells():
            v = self.values.get((s, r, c), ci.cached)
            res.values[(s, r, c)] = str(v) if isinstance(v, ExcelError) else v      # errors arrive as codes
        for key, ((r1, c1, r2, c2), dyn) in model.array_anchors().items():
            if key in self.verify_arrays:
                res.arrays[key] = self.verify_arrays[key]
                continue
            s = key[0]
            vals = [[model.get(s, r1, c1).cached if (r, c) == (r1, c1) else model.cell(s, r, c).value
                     for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]
            res.arrays[key] = ("spill" if dyn else "array", r2 - r1 + 1, c2 - c1 + 1, vals)
        return res


@pytest.fixture
def fake_excel(monkeypatch):
    def install(**kw):
        fx = _FakeExcel(**kw)
        monkeypatch.setattr(B, "excel_compute", fx.compute)
        monkeypatch.setattr(B, "run_excel", fx.run)
        return fx
    return install


def _sheet_xml(path, part="xl/worksheets/sheet2.xml") -> str:
    return zipfile.ZipFile(path).read(part).decode()


def _stored(path, sheet, a1):
    return openpyxl.load_workbook(path)[sheet][a1].value


# --- a spill that grows -------------------------------------------------------------------------------------

DOUBLE = ("C1", "C1:C5", "=Data!B2:B6*2", _col([2 * q for q in OLD_QTY]), True)


def test_a_spill_that_grows_is_refilled_resized_and_checked_by_a_second_engine(tmp_path, fake_excel):
    # A1 reads the spill; A3 reads one of its results only; A2 reads C7, a cell the spill reaches once it grew
    ref = _reference(tmp_path, [DOUBLE], {"A1": "=SUM(C1:C10)", "A2": "=C7+0", "A3": "=C3+0"},
                     {"A1": str(2 * sum(OLD_QTY)), "A2": "0", "A3": str(2 * OLD_QTY[2])})
    fx = fake_excel(arrays={("Calc", 1, 3): ("spill", 7, 1, _col([2 * q for q in NEW_QTY]))},
                    values={("Calc", 1, 1): float(2 * sum(NEW_QTY)), ("Calc", 3, 1): float(2 * NEW_QTY[2])})
    _p, res = _run(tmp_path, ref, backends=["formulas", "excel"])
    req = fx.requests[0]
    assert req["arrays"] == {"Calc": [(1, 3)]}
    assert {(1, 1), (3, 1)} <= set(req["cells"]["Calc"])        # what read the old results is recomputed too
    assert _cached(res.output_path, "Calc", "A3") == 2 * NEW_QTY[2]
    assert len(fx.requests) == 1                    # A2 (beyond the old range) was recomputed by the writer itself
    xml = _sheet_xml(res.output_path)
    assert 'ref="C1:C7"' in xml
    assert [_stored(res.output_path, "Calc", f"C{r}") for r in range(2, 8)] == [2 * q for q in NEW_QTY[1:]]
    assert _cached(res.output_path, "Calc", "A1") == 2 * sum(NEW_QTY)
    assert _cached(res.output_path, "Calc", "A2") == 2 * NEW_QTY[6]
    c = _checks(res.report)
    assert res.report.status == "verified", res.report.human()
    assert "1 checked whole (size and every cell)" in c["calculation"].detail
    assert res.report.calc["arrays"]["checked"] == 1 and c["cell_parity"].status == "pass"


def test_a_spill_that_shrinks_leaves_no_stale_results(tmp_path, fake_excel):
    big = ("C1", "C1:C5", "=_xlfn._xlws.FILTER(Data!B2:B6,Data!B2:B6>5)", _col(OLD_QTY), True)
    ref = _reference(tmp_path, [big], {"A1": "=COUNT(C1:C10)"}, {"A1": "5"})
    fake_excel(arrays={("Calc", 1, 3): ("spill", 3, 1, _col([6, 7, 8]))}, values={("Calc", 1, 1): 3.0})
    _p, res = _run(tmp_path, ref, backends=["formulas", "excel"])
    assert 'ref="C1:C3"' in _sheet_xml(res.output_path)
    assert [_stored(res.output_path, "Calc", f"C{r}") for r in range(1, 6)][1:] == [7, 8, None, None]
    assert _cached(res.output_path, "Calc", "A1") == 3
    assert res.report.status == "verified", res.report.human()


# --- what a second engine cannot compute ----------------------------------------------------------------------

SORT = ("C1", "C1:C5", "=_xlfn._xlws.SORT(Data!B2:B6,,-1)", _col(sorted(OLD_QTY, reverse=True)), True)


def test_a_spill_only_excel_computes_is_review_not_certified(tmp_path, fake_excel):
    ref = _reference(tmp_path, [SORT], {"A1": "=C2+1"}, {"A1": str(sorted(OLD_QTY)[-2] + 1)})
    fake_excel(arrays={("Calc", 1, 3): ("spill", 7, 1, _col(sorted(NEW_QTY, reverse=True)))},
               values={("Calc", 1, 1): 8.0})
    _p, res = _run(tmp_path, ref, backends=["formulas", "excel"])
    assert [_stored(res.output_path, "Calc", f"C{r}") for r in range(2, 8)] == [7, 6, 5, 4, 3, 2]
    c = _checks(res.report)
    assert res.report.status == "review_required" and c["calculation"].status == "warn"
    assert res.report.calc["arrays"]["excel_only"] == 1 and "Calc!C1" in c["calculation"].items
    # the formulas engine has no SORT: its error for C2+1 is its limitation, not a mismatch
    assert not any("mismatch" in i or "computes" in i for i in c["calculation"].items)
    assert "not taken as evidence" in c["calculation"].detail


def test_a_wrong_spill_from_excel_is_caught_by_the_second_engine(tmp_path, fake_excel):
    ref = _reference(tmp_path, [DOUBLE])
    wrong = _col([2 * q for q in NEW_QTY])
    wrong[3] = [99.0]
    fake_excel(arrays={("Calc", 1, 3): ("spill", 7, 1, wrong)})
    with pytest.raises(ironxl.errors.VerificationError) as e:
        _run(tmp_path, ref, backends=["formulas", "excel"])
    calc = next(c for c in e.value.details["report"]["checks"] if c["id"] == "calculation")
    assert calc["status"] == "fail" and any("Calc!C4: stored 99" in i and "formulas computes" in i
                                            for i in calc["items"])


def test_a_spill_of_the_wrong_size_is_caught(tmp_path, fake_excel):
    ref = _reference(tmp_path, [DOUBLE])
    fake_excel(arrays={("Calc", 1, 3): ("spill", 6, 1, _col([2 * q for q in NEW_QTY[:6]]))})
    with pytest.raises(ironxl.errors.VerificationError) as e:
        _run(tmp_path, ref, backends=["formulas", "excel"])
    calc = next(c for c in e.value.details["report"]["checks"] if c["id"] == "calculation")
    assert any("(6 x 1) but formulas spills 7 x 1" in i for i in calc["items"])


# --- without Excel -------------------------------------------------------------------------------------------

def test_without_excel_a_recalculated_spill_is_emptied_not_left_stale(tmp_path, fake_excel):
    fx = fake_excel()
    ref = _reference(tmp_path, [DOUBLE], {"A1": "=SUM(C1:C10)"}, {"A1": str(2 * sum(OLD_QTY))})
    _p, res = _run(tmp_path, ref, backends=["formulas"])
    assert fx.requests == []
    assert [_stored(res.output_path, "Calc", f"C{r}") for r in range(2, 6)] == [None] * 4
    assert _cached(res.output_path, "Calc", "C1") is None and _cached(res.output_path, "Calc", "A1") is None
    assert res.patch["calc"]["spill_cells_cleared"] == 4
    assert res.report.status == "review_required" and res.report.calc["arrays"]["not_checked"] == 1


def test_an_untouched_spill_is_certified_by_the_second_engine_alone(tmp_path):
    header = ("F1", "F1:I1", "=TRANSPOSE(TRANSPOSE(Data!A1:D1))", [["SKU", "Qty", "Price", "Amount"]], True)
    ref = _reference(tmp_path, [header], {"A1": "=SUM(Data!D2:D6)"},
                     {"A1": str(sum(q * (9.5 + i) for q, i in zip(OLD_QTY, range(2, 7))))})
    _p, res = _run(tmp_path, ref, backends=["formulas"])
    assert res.report.status == "verified", res.report.human()
    assert res.report.calc["arrays"]["checked"] == 1


# --- legacy array formulas (fixed range) --------------------------------------------------------------------

LEGACY = ("C1", "C1:C2", "=Data!B2:B3*2", _col([2 * q for q in OLD_QTY[:2]]), False)


def test_a_legacy_array_keeps_its_range_and_is_checked_whole(tmp_path, fake_excel):
    ref = _reference(tmp_path, [LEGACY])
    fake_excel(arrays={("Calc", 1, 3): ("array", 2, 1, _col([2 * q for q in NEW_QTY[:2]]))})
    _p, res = _run(tmp_path, ref, backends=["formulas", "excel"])
    assert 'ref="C1:C2"' in _sheet_xml(res.output_path) and 'cm="' not in _sheet_xml(res.output_path)
    assert _stored(res.output_path, "Calc", "C2") == 2 * NEW_QTY[1]
    assert res.report.status == "verified", res.report.human()


def test_a_legacy_array_result_of_another_size_is_not_written(tmp_path, fake_excel):
    ref = _reference(tmp_path, [LEGACY])
    fake_excel(arrays={("Calc", 1, 3): ("array", 3, 1, _col([1, 2, 3]))})
    _p, res = _run(tmp_path, ref, backends=["formulas", "excel"])
    assert 'ref="C1:C2"' in _sheet_xml(res.output_path) and _cached(res.output_path, "Calc", "C1") is None
    assert _stored(res.output_path, "Calc", "C3") is None and res.report.status == "review_required"


# --- content in the way ---------------------------------------------------------------------------------------

def test_a_spill_is_never_written_over_content(tmp_path, fake_excel):
    ref = _reference(tmp_path, [DOUBLE], values={"C7": "note"})
    fake_excel(arrays={("Calc", 1, 3): ("spill", 7, 1, _col([2 * q for q in NEW_QTY]))})   # ignores the note
    _p, res = _run(tmp_path, ref, backends=["formulas", "excel"])
    assert _stored(res.output_path, "Calc", "C7") == "note" and 'ref="C1:C5"' in _sheet_xml(res.output_path)
    assert _cached(res.output_path, "Calc", "C1") is None and res.report.status == "review_required"


def test_a_blocked_spill_fails_verification(tmp_path, fake_excel):
    ref = _reference(tmp_path, [DOUBLE], values={"C7": "note"})
    fake_excel(arrays={("Calc", 1, 3): ("single", 1, 1, [["#SPILL!"]])},                    # as Excel answers
               values={("Calc", 1, 3): "#SPILL!"})
    with pytest.raises(ironxl.errors.VerificationError) as e:
        _run(tmp_path, ref, backends=["formulas", "excel"])
    checks = {c["id"]: c for c in e.value.details["report"]["checks"]}
    assert checks["new_errors"]["status"] == "fail" and any("#SPILL!" in i for i in checks["new_errors"]["items"])
    xml = _sheet_xml(e.value.details["quarantine"])
    assert "#SPILL!" not in xml and 'ref="C1"' in xml          # Excel cannot read #SPILL! stored as a code


def test_errors_excel_cannot_store_as_codes_are_never_written(tmp_path):
    from ironxl.writer.ooxml import Patcher
    ref = _reference(tmp_path, [DOUBLE], {"A1": "=_xlfn.LET(_xlpm.x,1,_xlpm.x)", "A2": "=1/0"}, {"A1": "1"})
    p = Patcher(ref.read_bytes())
    assert p.fill_caches({("Calc", 1, 1): "#CALC!", ("Calc", 2, 1): "#DIV/0!"}) == 1
    n, _changed = p.fill_spills({("Calc", 1, 3): ("single", 1, 1, [["#SPILL!"]])})
    out = tmp_path / "x.xlsx"
    out.write_bytes(p.save_bytes())
    xml = _sheet_xml(out)
    assert "#CALC!" not in xml and "#SPILL!" not in xml and "<v>#DIV/0!</v>" in xml
    assert n == 1 and 'ref="C1"' in xml and _stored(out, "Calc", "C2") is None


# --- the verifier on its own ----------------------------------------------------------------------------------

def _edited(src: Path, dst: Path, fn) -> Path:
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/worksheets/sheet2.xml":
                new = fn(data.decode()).encode()
                assert new != data
                data = new
            zout.writestr(info, data)
    return dst


@pytest.fixture
def grown(tmp_path, fake_excel):
    ref = _reference(tmp_path, [DOUBLE], values={"E3": "keep"})
    fake_excel(arrays={("Calc", 1, 3): ("spill", 7, 1, _col([2 * q for q in NEW_QTY]))})
    p, res = _run(tmp_path, ref, backends=["formulas", "excel"])
    assert res.report.status == "verified"
    return p, Path(res.output_path)


def test_a_stale_result_left_outside_the_range_fails(tmp_path, grown):
    p, out = grown
    bad = _edited(out, tmp_path / "bad.xlsx", lambda x: x.replace('ref="C1:C7"', 'ref="C1:C4"'))
    rep = ironxl.verify(bad, plan=p, backends=["formulas"])
    c = _checks(rep)
    assert rep.status == "failed" and c["cell_parity"].status == "fail"
    assert any("stale array result" in i for i in c["cell_parity"].items)


def test_a_spill_over_other_content_fails(tmp_path, grown):
    p, out = grown
    bad = _edited(out, tmp_path / "bad.xlsx", lambda x: x.replace('ref="C1:C7"', 'ref="C1:E7"'))
    rep = ironxl.verify(bad, plan=p, backends=["formulas"])
    c = _checks(rep)
    assert rep.status == "failed" and any("Calc!E3" in i and "overwritten by the result" in i
                                          for i in c["cell_parity"].items)


def test_a_wrong_stored_value_inside_the_spill_fails(tmp_path, grown):
    p, out = grown
    bad = _edited(out, tmp_path / "bad.xlsx", lambda x: re.sub(r'(<c r="C6"[^>]*><v>)\d+', r"\g<1>77", x))
    rep = ironxl.verify(bad, plan=p, backends=["formulas"])
    assert rep.status == "failed" and any("Calc!C6: stored 77" in i for i in _checks(rep)["calculation"].items)


def test_an_array_formula_that_reads_its_own_result_is_found():
    from ironxl.formulas.graph import DependencyGraph, analyse_formula
    g = DependencyGraph()
    g.add(analyse_formula(("S", 1, 1), "_xlfn._xlws.SORT(B1:B5)"))     # A1:A5
    g.add(analyse_formula(("S", 1, 2), "A3*2"))                         # reads A1's result; A1 reads B1
    g.add(analyse_formula(("S", 1, 4), "_xlfn._xlws.SORT(E1:E5)"))     # D1:D5, no cycle
    g.add(analyse_formula(("S", 9, 9), "D2+1"))
    anchors = {("S", 1, 1): ((1, 1, 5, 1), True), ("S", 1, 4): ((1, 4, 5, 4), True)}
    assert V._self_reading(g, anchors) == {("S", 1, 1)}


def test_replacing_part_of_a_legacy_array_is_refused_and_a_dynamic_one_takes_its_results_with_it(tmp_path):
    from ironxl.errors import UnsupportedOperationError
    from ironxl.writer.ooxml import Patcher
    ref = _reference(tmp_path, [LEGACY, ("E1", "E1:E3", "=Data!B2:B4", _col(OLD_QTY[:3]), True)])
    p = Patcher(ref.read_bytes())
    with pytest.raises(UnsupportedOperationError, match="part of the array"):
        p.set_formula("Calc", 1, 3, "1+1")
    p.set_formula("Calc", 1, 5, "1+1")
    out = tmp_path / "x.xlsx"
    out.write_bytes(p.save_bytes())
    assert [_stored(out, "Calc", f"E{r}") for r in (2, 3)] == [None, None]


# --- real Excel ----------------------------------------------------------------------------------------------

SPILLS = {"B1": "=FILTER(Data!D2:D6,Data!D2:D6>100)", "C1": "=UNIQUE(Data!C2:C6)", "F1": "=TRANSPOSE(Data!B2:B4)",
          "J1": "=Data!B2:B6*2", "A23": "=SUM(J1:J10)", "A24": "=COUNT(B1:B10)", "A25": "=C3*2"}


@real_excel
def test_real_excel_spills_grow_shrink_and_verify(tmp_path):
    ref = _excel_saved_reference(tmp_path, SPILLS)
    _p, res = _run(tmp_path, ref)
    xml = _sheet_xml(res.output_path, "xl/worksheets/sheet1.xml")
    assert 'ref="J1:J7"' in xml and 'ref="C1:C7"' in xml and 'ref="B1:B2"' in xml     # grew, grew, shrank
    c = _checks(res.report)
    assert res.report.status == "verified", res.report.human()
    assert c["excel_opens"].status == "pass" and res.report.calc["arrays"]["checked"] == 4
    assert _cached(res.output_path, "Calc", "A23") == 2 * sum(NEW_QTY)


@real_excel
def test_real_excel_damaged_spills_fail(tmp_path):
    ref = _excel_saved_reference(tmp_path, SPILLS)
    p, res = _run(tmp_path, ref)
    out = Path(res.output_path)

    def sheet1(name, fn):
        dst = tmp_path / f"{name}.xlsx"
        with zipfile.ZipFile(out) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                data = zin.read(info.filename)
                if info.filename == "xl/worksheets/sheet1.xml":
                    new = fn(data.decode()).encode()
                    assert new != data, name
                    data = new
                zout.writestr(info, data)
        return ironxl.verify(dst, plan=p)
    assert sheet1("member", lambda x: x.replace('<c r="J3"><v>8</v>', '<c r="J3"><v>9</v>')).status == "failed"
    assert sheet1("short", lambda x: x.replace('ref="J1:J7"', 'ref="J1:J6"')).status == "failed"
    rep = sheet1("stale", lambda x: re.sub(r'<c r="B3"\s*/>', '<c r="B3"><v>162</v></c>', x))
    assert rep.status == "failed" and _checks(rep)["cell_parity"].status == "fail"


@real_excel
def test_real_excel_sort_and_sequence_are_filled_but_left_for_review(tmp_path):
    ref = _excel_saved_reference(tmp_path, {"A1": "=SORT(Data!B2:B6,,-1)", "D1": "=SEQUENCE(2,2)", "A20": "=A2+1"})
    _p, res = _run(tmp_path, ref)
    assert 'ref="A1:A7"' in _sheet_xml(res.output_path, "xl/worksheets/sheet1.xml")
    assert [_stored(res.output_path, "Calc", f"A{r}") for r in range(1, 8)][1:] == [7, 6, 5, 4, 3, 2]
    assert _cached(res.output_path, "Calc", "A20") == 8
    c = _checks(res.report)
    assert res.report.status == "review_required" and c["calculation"].status == "warn"
    assert res.report.calc["arrays"]["excel_only"] == 2 and c["excel_opens"].status == "pass"


@real_excel
def test_real_excel_spill_blocked_by_content_fails(tmp_path):
    ref = _excel_saved_reference(tmp_path, {"A1": "=SORT(Data!B2:B6,,-1)", "A7": "=1+1"})
    with pytest.raises(ironxl.errors.VerificationError) as e:
        _run(tmp_path, ref)
    checks = {c["id"]: c for c in e.value.details["report"]["checks"]}
    assert checks["new_errors"]["status"] == "fail" and any("#SPILL!" in i for i in checks["new_errors"]["items"])
