"""Local-consistency mode of the independent engine (used for large workbooks).

Ground truth is the engine's own whole-workbook mode: on workbooks whose cached values are the engine's
whole-workbook results, local mode must reproduce every value exactly. Through the verifier, local mode
must certify a correct output and catch tampered caches. Gaps in what IronXL supplies must never be
certified.
"""
from __future__ import annotations

import datetime as dt
import io
import re
import shutil
import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.workbook.defined_name import DefinedName

import ironxl
from ironxl.adapters.package import SafePackage
from ironxl.inventory.cells import load_model
from ironxl.verify import backends as B
from ironxl.verify import engine_local as L
from ironxl.verify.verifier import _same

pytestmark = pytest.mark.skipif("formulas" not in B.available(), reason="independent engine not installed")

# reuse the produced output of the mutation suite
from test_verifier_mutations import SHEET, _mutate, produced  # noqa: E402,F401


@pytest.fixture
def forced_local(monkeypatch):
    monkeypatch.setattr(B, "WORKBOOK_MODE_MAX", 0)


def _diverse_workbook() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    rows = [("Rent", 1200.5, "Opex"), ("Software", 300, "Opex"), ("Sales", -5000, "Revenue"),
            ("Interest", 12.25, "Finance"), ("Utilities", None, "Opex"), ("Grant", 0, "Revenue")]
    for i, (k, v, g) in enumerate(rows, start=2):
        ws.cell(i, 1, k)
        if v is not None:
            ws.cell(i, 2, v)
        ws.cell(i, 3, g)
    ws["E1"] = "text"
    ws["E2"] = True
    calc = wb.create_sheet("Calc's")                 # apostrophe in the sheet name
    formulas = [
        "=SUM(Data!B2:B7)", "=SUM(Data!B:B)", "=AVERAGE(Data!B2:B7)", "=COUNTA(Data!A2:A7)", "=COUNT(Data!B2:B7)",
        '=SUMIF(Data!C2:C7,"Opex",Data!B2:B7)', '=VLOOKUP("Sales",Data!A2:C7,2,FALSE)',
        '=INDEX(Data!B2:B7,MATCH("Interest",Data!A2:A7,0))', '=IF(Data!B4<0,"loss","gain")',
        "=ROUND(Data!B2/7,2)", "=Data!B6", "=Data!B6+1", '=Data!A2&"-"&Data!C2', "=1/0", "=IFERROR(1/0,-1)",
        "=MAX(Data!B2:B7)-MIN(Data!B2:B7)", "=Data!E2", "=SUM(Totals)", "=A1*2", "=A19+A1",
        '=ISBLANK(Data!B6)', "=LEN(Data!E1)", "=ABS(Data!B4)", "=DATE(2026,12,31)", "=YEAR(A24)",
        '=INDIRECT("Data!B2")', "=OFFSET(Data!B2,1,0)",
    ]
    for i, f in enumerate(formulas, start=1):
        calc.cell(i, 1, f)
    wb.defined_names["Totals"] = DefinedName("Totals", attr_text="Data!$B$2:$B$4")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _inject_caches(raw: bytes, values: dict) -> bytes:
    """Write the engine's whole-workbook results as the cached values (typed), as Excel would."""
    zin = zipfile.ZipFile(io.BytesIO(raw))
    names = {n: i for i, n in enumerate(openpyxl.load_workbook(io.BytesIO(raw)).sheetnames, start=1)}
    by_part = {}
    for (s, r, c), v in values.items():
        by_part.setdefault(f"xl/worksheets/sheet{names[s]}.xml", {})[f"{openpyxl.utils.get_column_letter(c)}{r}"] = v
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename in by_part:
                cells = by_part[info.filename]

                def put(m):
                    ref = re.search(r'r="([A-Z]+\d+)"', m.group(1)).group(1)
                    if ref not in cells:
                        return m.group(0)
                    v = cells[ref]
                    tag = re.sub(r'\st="[^"]*"', "", m.group(1))[:-1]
                    if isinstance(v, bool):
                        t, txt = ' t="b"', "1" if v else "0"
                    elif isinstance(v, (int, float)):
                        t, txt = "", repr(float(v)) if isinstance(v, float) else str(v)
                    elif isinstance(v, str) and B.is_error(v):
                        t, txt = ' t="e"', v
                    elif v is None:
                        return m.group(0)
                    else:
                        t, txt = ' t="str"', str(v).replace("&", "&amp;").replace("<", "&lt;")
                    return f"{tag}{t}>{m.group(2)}<v>{txt}</v></c>"

                text = re.sub(r"(<c [^>]*>)(<f>[^<]*</f>)(?:<v>[^<]*</v>|<v/>)?</c>", put, data.decode("utf-8"))
                data = text.encode("utf-8")
            zout.writestr(info, data)
    return out.getvalue()


def _whole(path: Path, sheets) -> dict:
    res = B.run_formulas(path, sheets)
    assert not res.failed, res.failed
    return res.values


def test_local_mode_reproduces_whole_workbook_results(tmp_path):
    raw = _diverse_workbook()
    p0 = tmp_path / "w0.xlsx"
    p0.write_bytes(raw)
    sheets = ["Data", "Calc's"]
    whole = _whole(p0, sheets)
    p1 = tmp_path / "w1.xlsx"
    p1.write_bytes(_inject_caches(raw, whole))
    model = load_model(SafePackage(p1.read_bytes(), name="w1.xlsx"))
    keys = [(s, r, c) for s, r, c, _ in model.formula_cells()]
    res = B.run_formulas_local(model, keys)
    assert not res.failed
    compared = 0
    for k in keys:
        if k in res.values:
            assert k in whole and _same(res.values[k], whole[k]), (k, res.values[k], whole.get(k))
            compared += 1
    dynamic = {("Calc's", 26, 1), ("Calc's", 27, 1)}
    assert dynamic <= set(res.uncovered) and not dynamic & set(res.values)
    # everything else is covered, including the defined name, the whole-column sum and the error results
    assert compared == len(keys) - len(dynamic), res.uncovered
    assert res.values[("Calc's", 14, 1)] == "#DIV/0!"
    assert res.values[("Calc's", 18, 1)] == pytest.approx(1200.5 + 300 - 5000)


def test_local_mode_flags_a_wrong_cache_where_it_originates(tmp_path):
    raw = _diverse_workbook()
    p0 = tmp_path / "w0.xlsx"
    p0.write_bytes(raw)
    whole = _whole(p0, ["Data", "Calc's"])
    bad = dict(whole)
    bad[("Calc's", 1, 1)] = whole[("Calc's", 1, 1)] + 1      # SUM cached off by one
    p1 = tmp_path / "w1.xlsx"
    p1.write_bytes(_inject_caches(raw, bad))
    model = load_model(SafePackage(p1.read_bytes(), name="w1.xlsx"))
    keys = [(s, r, c) for s, r, c, _ in model.formula_cells()]
    res = B.run_formulas_local(model, keys)
    ci = model.get("Calc's", 1, 1)
    assert not _same(res.values[("Calc's", 1, 1)], ci.cached)          # the corrupted cell itself
    # its dependants are consistent with their (wrong) input, but the run still fails on the origin
    assert _same(res.values[("Calc's", 19, 1)], model.get("Calc's", 19, 1).cached)


def test_incomplete_supply_is_never_certified(tmp_path, monkeypatch):
    raw = _diverse_workbook()
    p0 = tmp_path / "w0.xlsx"
    p0.write_bytes(raw)
    p1 = tmp_path / "w1.xlsx"
    p1.write_bytes(_inject_caches(raw, _whole(p0, ["Data", "Calc's"])))
    model = load_model(SafePackage(p1.read_bytes(), name="w1.xlsx"))
    real = L.references_in
    # IronXL's extractor under-reads the range by one row; the engine's own parse must expose the gap
    monkeypatch.setattr(L, "references_in", lambda f: real(f.replace("B2:B7", "B2:B6")))
    key = ("Calc's", 1, 1)
    res = B.run_formulas_local(model, [key])
    assert key not in res.values and "not supplied" in res.uncovered[key]


def test_incomplete_single_cell_supply_is_never_certified(tmp_path, monkeypatch):
    raw = _diverse_workbook()
    p0 = tmp_path / "w0.xlsx"
    p0.write_bytes(raw)
    p1 = tmp_path / "w1.xlsx"
    p1.write_bytes(_inject_caches(raw, _whole(p0, ["Data", "Calc's"])))
    model = load_model(SafePackage(p1.read_bytes(), name="w1.xlsx"))
    real = L.references_in
    # the extractor names the wrong single cell (B5 for B4): the engine reads B4, which was never supplied
    monkeypatch.setattr(L, "references_in", lambda f: real(f.replace("ABS(Data!B4)", "ABS(Data!B5)")))
    key = ("Calc's", 23, 1)
    assert model.get("Calc's", 23, 1).formula == "ABS(Data!B4)"
    res = B.run_formulas_local(model, [key])
    assert key not in res.values and "Data!B4" in res.uncovered[key]
    # several formulas reading one under-supplied range in one job: none certifies (the per-job memo is safe)
    monkeypatch.setattr(L, "references_in", lambda f: real(f.replace("B2:B7", "B2:B6")))
    keys = [("Calc's", 1, 1), ("Calc's", 3, 1), ("Calc's", 5, 1), ("Calc's", 16, 1)]
    res = B.run_formulas_local(model, keys)
    assert all(k not in res.values and "not supplied" in res.uncovered[k] for k in keys)

def test_cells_on_a_cycle_are_not_covered(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["A2"], ws["A3"] = "=A2+1", "=A1+1", "=5"
    p = tmp_path / "c.xlsx"
    wb.save(p)
    model = load_model(SafePackage(p.read_bytes(), name="c.xlsx"))
    keys = [(s, r, c) for s, r, c, _ in model.formula_cells()]
    res = B.run_formulas_local(model, keys, cyclic={("Sheet", 1, 1), ("Sheet", 2, 1)})
    assert set(res.uncovered) >= {("Sheet", 1, 1), ("Sheet", 2, 1)}
    assert ("Sheet", 1, 1) not in res.values


def test_parallel_workers_match_in_process(tmp_path, monkeypatch):
    raw = _diverse_workbook()
    p0 = tmp_path / "w0.xlsx"
    p0.write_bytes(raw)
    p1 = tmp_path / "w1.xlsx"
    p1.write_bytes(_inject_caches(raw, _whole(p0, ["Data", "Calc's"])))
    model = load_model(SafePackage(p1.read_bytes(), name="w1.xlsx"))
    keys = [(s, r, c) for s, r, c, _ in model.formula_cells()]
    seq = B.run_formulas_local(model, keys)
    monkeypatch.setattr(L, "CHUNK", 4)
    monkeypatch.setenv("IRONXL_ENGINE_WORKERS", "2")
    par = B.run_formulas_local(model, keys)
    assert "2 worker processes" in par.mode
    assert par.values.keys() == seq.values.keys()
    assert all(_same(par.values[k], seq.values[k]) for k in seq.values)
    assert par.uncovered.keys() == seq.uncovered.keys()



def test_a_worker_that_dies_leaves_its_cells_uncovered(tmp_path, monkeypatch):
    raw = _diverse_workbook()
    p0 = tmp_path / "w0.xlsx"
    p0.write_bytes(raw)
    p1 = tmp_path / "w1.xlsx"
    p1.write_bytes(_inject_caches(raw, _whole(p0, ["Data", "Calc's"])))
    model = load_model(SafePackage(p1.read_bytes(), name="w1.xlsx"))
    keys = [(s, r, c) for s, r, c, _ in model.formula_cells()]
    seq = B.run_formulas_local(model, keys)
    real_init = L._WorkerPool.__init__

    def one_dead(self, size):
        real_init(self, size)
        self.procs[0].kill()              # a real worker process, killed before it receives any work
        self.procs[0].wait()

    monkeypatch.setattr(L._WorkerPool, "__init__", one_dead)
    monkeypatch.setattr(L, "CHUNK", 2)
    monkeypatch.setenv("IRONXL_ENGINE_WORKERS", "2")
    par = B.run_formulas_local(model, keys)
    failed = {k for k, why in par.uncovered.items() if str(why).startswith("worker failed")}
    assert failed                                         # the dead worker's jobs are reported, not dropped
    assert not failed & par.values.keys()                 # and none of their cells is certified
    assert par.values.keys() | par.uncovered.keys() == seq.values.keys() | seq.uncovered.keys()
    assert all(_same(par.values[k], seq.values[k]) for k in par.values)

# --- through the verifier -------------------------------------------------------------------------------
def test_local_mode_certifies_correct_output(produced, forced_local):  # noqa: F811 (fixture)
    d, plan_path, out = produced
    shutil.copyfile(out, d / "copy_local.xlsx")
    rep = ironxl.verify(d / "copy_local.xlsx", plan=plan_path, backends=["formulas"])
    eng = rep.calc["engines"][0]
    assert eng["mode"].startswith("local consistency"), eng
    assert rep.statuses["numerical"] == "verified", rep.human()
    assert rep.status == "verified"


@pytest.mark.parametrize("name,old,new", [
    ("total", "<f>SUM(B6:B7)</f><v>1141500</v>", "<f>SUM(B6:B7)</f><v>1141501</v>"),
    ("link", "<f>TB!C7</f><v>63000</v>", "<f>TB!C7</f><v>63001</v>"),
])
def test_local_mode_catches_tampered_caches(produced, forced_local, name, old, new):  # noqa: F811 (fixture)
    d, plan_path, out = produced
    dst = d / f"mut_local_{name}.xlsx"
    _mutate(out, dst, SHEET["IS"], old, new)
    rep = ironxl.verify(dst, plan=plan_path, backends=["formulas"])
    st = {c.id: c.status for c in rep.checks}
    assert st["calculation"] == "fail", rep.human()
    assert rep.status == "failed"


def _orders(tmp_path, wrong=None):
    """An Excel table with a calculated column of structured references and a summary reading it, with the
    engine's own results as caches (one replaced by ``wrong``)."""
    from openpyxl.worksheet.table import Table
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Orders"
    ws.append(["Order", "Qty", "Price", "Total"])
    for i, (q, p) in enumerate([(10, 2.5), (4, 12.0), (3, 7.0)], start=2):
        ws.append([f"SO-{i}", q, p, "=Orders[[#This Row],[Qty]]*Orders[[#This Row],[Price]]" if i < 4 else "=[@Qty]*[@Price]"])
    ws.add_table(Table(displayName="Orders", ref="A1:D4"))
    s = wb.create_sheet("Summary")
    for i, f in enumerate(["=SUM(Orders[Total])", "=COUNTA(Orders[#All])", "=SUM(Orders[[Qty]:[Price]])",
                           "=SUMPRODUCT(--(Orders[Qty]>3))", "=COUNTA(Orders[#Headers])"], start=1):
        s.cell(i, 1, f)
    p = tmp_path / "orders.xlsx"
    wb.save(p)
    want = {("Orders", 2, 4): 25.0, ("Orders", 3, 4): 48.0, ("Orders", 4, 4): 21.0, ("Summary", 1, 1): 94.0,
            ("Summary", 2, 1): 16, ("Summary", 3, 1): 38.5, ("Summary", 4, 1): 2.0, ("Summary", 5, 1): 4}
    if wrong:
        p.write_bytes(_inject_caches(p.read_bytes(), {**want, **wrong}))
    return p, want


def test_structured_references_are_evaluated_from_the_tables(tmp_path):
    p, want = _orders(tmp_path)
    res = B.run_formulas(p, ["Orders", "Summary"])
    assert not res.failed, res.failed
    assert all(_same(res.values.get(k), v) for k, v in want.items()), {k: res.values.get(k) for k in want}


def test_a_wrong_cache_next_to_a_structured_reference_is_caught(tmp_path):
    p, _ = _orders(tmp_path, wrong={("Orders", 3, 4): 49.0})
    res = B.run_formulas(p, ["Orders", "Summary"])
    assert ("Orders", 3, 4) in res.values and not _same(res.values[("Orders", 3, 4)], 49.0)


def test_a_double_negation_counts_booleans(tmp_path):
    # the engine cancels "--" and keeps a boolean, which SUMPRODUCT then ignores: Excel counts it as 1
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    for r, (a, b) in enumerate([(905, 655), (120, 180), (75, 60)], start=1):
        ws.cell(r, 1, a)
        ws.cell(r, 2, b)
    wb.defined_names["Revenue"] = DefinedName("Revenue", attr_text="Data!$A$1:$A$3")
    wb.defined_names["Costs"] = DefinedName("Costs", attr_text="Data!$B$1:$B$3")
    ws["D1"], ws["D2"], ws["D3"] = "=SUMPRODUCT(--(Revenue<Costs))", "=--TRUE+0", "=-+-(A1>A2)*2"
    p = tmp_path / "neg.xlsx"
    wb.save(p)
    res = B.run_formulas(p, ["Data"])
    assert [res.values.get(("Data", r, 4)) for r in (1, 2, 3)] == [1.0, 1.0, 2.0]


def test_local_mode_catches_a_wrong_double_negation_cache_and_reads_tables(tmp_path):
    # the engine cancels "--": a cached 0 for SUMPRODUCT(--(A<B)) (Excel: 1) would agree with it
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    for r, (a, b) in enumerate([(905, 655), (120, 180), (75, 60)], start=1):
        ws.cell(r, 1, a)
        ws.cell(r, 2, b)
    ws["D1"] = "=SUMPRODUCT(--(A1:A3<B1:B3))"
    p = tmp_path / "neg.xlsx"
    wb.save(p)
    p.write_bytes(_inject_caches(p.read_bytes(), {("Data", 1, 4): 0.0}))
    model = load_model(SafePackage(p.read_bytes(), name="neg.xlsx"))
    res = B.run_formulas_local(model, [("Data", 1, 4)])
    assert res.values.get(("Data", 1, 4)) == 1.0, res.uncovered
    t, want = _orders(tmp_path, wrong={("Orders", 3, 4): 49.0})
    model = load_model(SafePackage(t.read_bytes(), name="orders.xlsx"))
    res = B.run_formulas_local(model, [(s, r, c) for s, r, c, _ in model.formula_cells()])
    want[("Summary", 1, 1)] += 1                      # local consistency: computed from the cached (wrong) 49
    assert not res.uncovered and all(_same(res.values[k], v) for k, v in want.items()), res.values


def test_a_this_row_reference_reads_its_own_table_beside_another(tmp_path):
    from openpyxl.worksheet.table import Table
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    ws.append(["Budget", None, None, None, None, "Actual"])
    ws.append(["Item", "Qty", "Price", "Amount", None, "Item", "Qty", "Price", "Amount"])
    for r, (b, a) in enumerate([((6, 13), (6, 11)), ((4, 10), (5, 9)), ((2, 50), (2, 50))], start=3):
        ws.append(["x", *b, "=[@Qty]*[@Price]", None, "x", *a, "=[@Qty]*[@Price]"])
    ws.add_table(Table(displayName="Budget", ref="A2:D5"))
    ws.add_table(Table(displayName="Actual", ref="F2:I5"))
    ws["K1"] = "=SUM(Actual[Amount])"
    p = tmp_path / "two.xlsx"
    wb.save(p)
    want = {("S", 3, 4): 78.0, ("S", 4, 4): 40.0, ("S", 5, 4): 100.0, ("S", 3, 9): 66.0, ("S", 4, 9): 45.0,
            ("S", 5, 9): 100.0, ("S", 1, 11): 211.0}
    p.write_bytes(_inject_caches(p.read_bytes(), {**want, ("S", 3, 9): 78.0}))    # Budget's B3*C3 in Actual's I3
    whole = B.run_formulas(p, ["S"])
    model = load_model(SafePackage(p.read_bytes(), name="two.xlsx"))
    local = B.run_formulas_local(model, [(s, r, c) for s, r, c, _ in model.formula_cells()])
    for res in (whole, local):
        assert not res.failed and _same(res.values.get(("S", 3, 9)), 66.0), (res.failed, res.values)
        assert not _same(res.values[("S", 3, 9)], model.get("S", 3, 9).cached)          # the wrong cache is caught


def _dates(tmp_path, rows, caches, named=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    wb.defined_names["Age"] = DefinedName("Age", attr_text='DATEDIF(S!$A$1,S!$B$1,"YD")')
    for r, (a, b, unit) in enumerate(rows, start=1):
        ws.append([(a - dt.date(1899, 12, 30)).days, (b - dt.date(1899, 12, 30)).days, f'=DATEDIF(A{r},B{r},"{unit}")',
                   f"=IFERROR(C{r},7)", None, "=Age+0" if named else None])
    p = tmp_path / "dates.xlsx"
    wb.save(p)
    p.write_bytes(_inject_caches(p.read_bytes(), {("S", r, c): v for r, v in enumerate(caches, start=1)
                                                  for c in (3, 4)}))
    return p, load_model(SafePackage(p.read_bytes(), name=p.name))


def test_datedif_is_excels_in_both_modes_and_a_wrong_cache_is_caught(tmp_path, monkeypatch):
    # Excel's results; the engine's own DATEDIF gives #NUM! for "d" and 1, 1, 28 for these MD
    rows = [(dt.date(2026, 10, 2), dt.date(2026, 11, 30), "d"), (dt.date(2020, 1, 31), dt.date(2020, 3, 1), "MD"),
            (dt.date(2015, 1, 31), dt.date(2015, 3, 1), "md"), (dt.date(2020, 2, 29), dt.date(2021, 2, 28), "MD"),
            (dt.date(2020, 2, 29), dt.date(2021, 2, 28), "m")]
    excel = [59.0, -1.0, -2.0, 30.0, 11.0]
    p, model = _dates(tmp_path, rows, [58.0, *excel[1:]])          # a wrong cache for the days
    monkeypatch.setattr(L, "CHUNK", 2)
    monkeypatch.setenv("IRONXL_ENGINE_WORKERS", "2")
    for res in (B.run_formulas(p, ["S"]), B.run_formulas_local(model, [(s, r, c) for s, r, c, _ in
                                                                       model.formula_cells()])):
        assert not res.failed and not res.uncovered, (res.failed, res.uncovered)
        assert [res.values[("S", r, 3)] for r in range(1, 6)] == excel, res.values
    assert model.get("S", 1, 3).cached == 58.0 and "2 worker processes" in res.mode


def test_a_datedif_case_not_computed_exactly_is_not_covered(tmp_path):
    # Excel's YD over the end of February follows no rule found: neither it nor what reads it (IFERROR, a
    # defined name) is evidence
    p, model = _dates(tmp_path, [(dt.date(2023, 1, 24), dt.date(2023, 6, 23), "YD")], [150.0], named=True)
    whole = B.run_formulas(p, ["S"])
    assert not whole.failed and {("S", 1, 3), ("S", 1, 4), ("S", 1, 6)} <= whole.uncovered.keys(), whole.values
    local = B.run_formulas_local(model, [("S", 1, 3), ("S", 1, 6)])
    assert {("S", 1, 3), ("S", 1, 6)} <= local.uncovered.keys() and not local.values, local.values


def test_local_mode_reads_names_holding_formulas_as_whole_workbook_mode_does(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"], ws["A2"] = 45000, 3
    for n, t in {"Age": "S!$A$1+1", "Arr": "{1,2;3,4}", "Dbl": "S!$A$1:$A$2*2", "Rng": "S!$A$1:$A$2", "Txt": '"ab"',
                 "Bad": "S!$A$1/0", "Y": "SUM(Rng)*2"}.items():
        wb.defined_names[n] = DefinedName(n, attr_text=t)
    # Excel's results; local mode used to fail every one of these but SUM over a name holding a range
    want = {"Age*2+Age": 135003.0, "SUM(Arr)": 10.0, "SUM(Dbl)": 90006.0, 'Txt&"c"': "abc", "IFERROR(Bad,5)": 5.0,
            "Bad+1": "#DIV/0!", "Y+1": 90007.0, "INDEX(Dbl,2)": 6.0}
    for r, f in enumerate(want, start=1):
        ws.cell(r, 6, "=" + f)
    p = tmp_path / "names.xlsx"
    wb.save(p)
    p.write_bytes(_inject_caches(p.read_bytes(), {("S", r, 6): v for r, v in enumerate(want.values(), start=1)}
                                 | {("S", 1, 6): 135000.0}))          # a wrong cache
    model = load_model(SafePackage(p.read_bytes(), name=p.name))
    whole = B.run_formulas(p, ["S"])
    local = B.run_formulas_local(model, [(s, r, c) for s, r, c, _ in model.formula_cells()])
    for res in (whole, local):
        assert not res.uncovered and [res.values.get(("S", r, 6)) for r in range(1, 9)] == list(want.values()), res
    assert model.get("S", 1, 6).cached == 135000.0
