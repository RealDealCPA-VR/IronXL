"""Microsoft Excel as an independent calculation backend.

The decoding, refusal and process-handling logic is tested everywhere with fake workers. The tests against real
Excel run only where it is installed and opted in (IRONXL_EXCEL=1): they start hidden Excel instances.
"""
from __future__ import annotations

import importlib
import io
import json
import os
import textwrap
import zipfile
from pathlib import Path

import openpyxl
import pytest

import generator as G
import ironxl
from ironxl.adapters.package import SafePackage
from ironxl.inventory.cells import load_model

B = importlib.import_module("ironxl.verify.backends")
W = importlib.import_module("ironxl.verify.excel_worker")

real_excel = pytest.mark.skipif(os.environ.get("IRONXL_EXCEL") != "1" or not B.excel_path(),
                                reason="needs desktop Microsoft Excel and IRONXL_EXCEL=1 (starts hidden Excel)")


def _book(formulas: dict[str, str], extra_parts: dict[str, bytes] | None = None) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"], ws["A2"] = 10, 0
    for addr, f in formulas.items():
        ws[addr] = f
    buf = io.BytesIO()
    wb.save(buf)
    if not extra_parts:
        return buf.getvalue()
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(buf.getvalue())) as zin, zipfile.ZipFile(out, "w") as zout:
        for info in zin.infolist():
            zout.writestr(info, zin.read(info.filename))
        for name, data in extra_parts.items():
            zout.writestr(name, data)
    return out.getvalue()


def _model(raw: bytes):
    return load_model(SafePackage(raw, name="w.xlsx"))


# --- refusals -------------------------------------------------------------------------------------------

@pytest.mark.parametrize("part,what", [
    ("xl/externalLinks/externalLink1.xml", "external links"), ("xl/connections.xml", "data connections"),
    ("xl/richData/rdrichvalue.xml", "linked data types"), ("xl/vbaProject.bin", "VBA macros"),
    ("xl/macrosheets/sheet1.xml", "Excel 4 macro sheets"), ("xl/queryTables/queryTable1.xml", "query tables"),
    ("xl/activeX/activeX1.xml", "ActiveX controls"), ("xl/model/item.data", "a data model"),
])
def test_parts_that_could_reach_out_are_refused(tmp_path, part, what):
    raw = _book({"B1": "=A1*2"}, {part: b"<x/>"})
    p = tmp_path / "w.xlsx"
    p.write_bytes(raw)
    assert what in B.excel_refusal(p, _model(raw))


@pytest.mark.parametrize("formula", ['=WEBSERVICE("http://x")', "=_xlfn.WEBSERVICE(A1)", "=RTD(\"a\",,\"b\")",
                                     '=_xlfn.IMAGE("http://x")', "=_xlfn._xlws.PY(1)", '=CUBEVALUE("c")',
                                     '=_xlfn.STOCKHISTORY("MSFT",1)', "=SUM(A1)+CALL(1)"])
def test_network_or_code_functions_are_refused(tmp_path, formula):
    raw = _book({"B1": formula})
    p = tmp_path / "w.xlsx"
    p.write_bytes(raw)
    assert "not given to Excel" in B.excel_refusal(p, _model(raw))


def test_ordinary_workbooks_are_not_refused(tmp_path):
    raw = _book({"B1": "=A1*2", "B2": "=SUM(A1:A2)", "B3": "=MYPY(1)+RECALL"})
    p = tmp_path / "w.xlsx"
    p.write_bytes(raw)
    assert B.excel_refusal(p, _model(raw)) is None
    ref = G.annual_report(tmp_path / "ar.xlsx")
    assert B.excel_refusal(ref, _model(Path(ref).read_bytes())) is None


# --- worker decoding ------------------------------------------------------------------------------------

def test_values_and_error_codes_decode():
    base = -2146828288           # 0x800A0000 as a signed 32-bit int, as pywin32 returns VT_ERROR
    assert W._value(base + 2007) == {"error": "#DIV/0!"}
    assert W._value(base + 2042) == {"error": "#N/A"}
    assert W._value(base + 2045) == {"error": "#SPILL!"}
    assert W._value(3.0) == 3.0 and W._value("x") == "x" and W._value(True) is True and W._value(None) is None
    assert "unsupported" in W._value(object())


class _FakeSheet:
    """Range(Cells(r1,c1), Cells(r2,c2)).Value2 over a dict, recording each bulk read."""

    def __init__(self, grid):
        self.grid, self.reads = grid, []

    def Cells(self, r, c):  # noqa: N802 (COM naming)
        return (r, c)

    def Range(self, a, b):  # noqa: N802
        sheet = self

        class _R:
            @property
            def Value2(self):  # noqa: N802
                (r1, c1), (r2, c2) = a, b
                sheet.reads.append((r1, c1, r2, c2))
                rows = tuple(tuple(sheet.grid.get((r, c)) for c in range(c1, c2 + 1)) for r in range(r1, r2 + 1))
                return rows[0][0] if (r1, c1) == (r2, c2) else rows
        return _R()


@pytest.mark.parametrize("block", [1, 3, 7, 1000])
def test_block_reads_return_every_requested_cell(monkeypatch, block):
    monkeypatch.setattr(W, "_BLOCK_CELLS", block)
    grid = {(r, c): float(r * 100 + c) for r in range(1, 40) for c in range(1, 5)}
    keys = [[r, c] for r in (2, 3, 9, 10, 11, 30, 39) for c in (2, 4)] + [[5, 1]]
    ws = _FakeSheet(grid)
    got = {(r, c): v for r, c, v in W._read(ws, keys)}
    assert got == {(r, c): grid[(r, c)] for r, c in keys}
    one = _FakeSheet(grid)
    assert W._read(one, [[7, 3]]) == [[7, 3, 703.0]]          # a single cell comes back as a scalar


# --- process handling with fake workers -----------------------------------------------------------------

def _fake_worker(tmp_path, monkeypatch, body: str):
    script = tmp_path / "fake_worker.py"
    script.write_text(textwrap.dedent(body), encoding="utf-8")
    monkeypatch.setattr(B, "EXCEL_WORKER", [str(script)])
    monkeypatch.setattr(B, "excel_path", lambda: "excel.exe")


def test_worker_values_are_mapped_and_errors_decoded(tmp_path, monkeypatch):
    _fake_worker(tmp_path, monkeypatch, """
        import json, sys
        req = json.loads(sys.stdin.read())
        assert req["cells"] == {"S": [[1, 2], [2, 2]]}
        print(json.dumps({"values": {"S": [[1, 2, 20.0], [2, 2, {"error": "#DIV/0!"}]]}, "excel_version": "16.0"}))
    """)
    raw = _book({"B1": "=A1*2", "B2": "=A1/A2"})
    p = tmp_path / "w.xlsx"
    p.write_bytes(raw)
    res = B.run_excel(p, _model(raw))
    assert not res.failed and res.values == {("S", 1, 2): 20.0, ("S", 2, 2): "#DIV/0!"}
    assert "Excel 16.0" in res.mode


@pytest.mark.parametrize("body,expect", [
    ("import time; time.sleep(30)", "did not finish"),
    ("import sys; sys.stdin.read(); print('not json')", "no reply"),
    ("import sys, json; sys.stdin.read(); print(json.dumps({'error': 'COM said no'}))", "COM said no"),
    ("raise SystemExit(3)", "no reply"),
])
def test_a_failed_worker_verifies_nothing(tmp_path, monkeypatch, body, expect):
    _fake_worker(tmp_path, monkeypatch, body)
    raw = _book({"B1": "=A1*2"})
    p = tmp_path / "w.xlsx"
    p.write_bytes(raw)
    res = B.run_excel(p, _model(raw), timeout=3)
    assert expect in res.failed and res.values == {}


def test_excel_takes_part_by_default_where_installed(monkeypatch):
    monkeypatch.setattr(B, "excel_path", lambda: "excel.exe")
    monkeypatch.delenv("IRONXL_EXCEL", raising=False)
    assert "excel" in B.available() and B.excel_enabled()
    monkeypatch.setenv("IRONXL_EXCEL", "0")
    assert "excel" not in B.available() and not B.excel_enabled()
    monkeypatch.setattr(B, "excel_path", lambda: None)
    monkeypatch.delenv("IRONXL_EXCEL", raising=False)
    assert "excel" not in B.available()


# --- real Excel ------------------------------------------------------------------------------------------

def _excel_pids() -> set[int]:
    import subprocess as sp
    out = sp.run(["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"], capture_output=True,
                 text=True).stdout
    return {int(line.split('","')[1]) for line in out.splitlines() if line.startswith('"EXCEL.EXE"')}


@real_excel
def test_excel_computes_values_errors_and_leaves_no_process(tmp_path):
    raw = _book({"B1": "=A1*2", "B2": "=A1/A2", "B3": '=IFERROR(A1/A2,"none")', "B4": "=NA()",
                 "B5": "=A1>5", "B6": '="x"&A1', "B7": "=SUM(A1:A2)/3"})
    p = tmp_path / "w.xlsx"
    p.write_bytes(raw)
    before = _excel_pids()
    res = B.run_excel(p, _model(raw))
    assert not res.failed, res.failed
    assert res.values == {("S", 1, 2): 20.0, ("S", 2, 2): "#DIV/0!", ("S", 3, 2): "none", ("S", 4, 2): "#N/A",
                          ("S", 5, 2): True, ("S", 6, 2): "x10", ("S", 7, 2): 10 / 3}
    import threading
    for t in threading.enumerate():                    # Excel's shutdown is awaited in the background
        if t.name == "ironxl-excel-reaper":
            t.join()
    assert _excel_pids() <= before                     # the instance it started is gone
    assert p.read_bytes() == raw                       # the file given to it is untouched


@real_excel
def test_excel_certifies_a_correct_output_and_catches_tampering(tmp_path):
    ref = G.annual_report(tmp_path / "reference.xlsx")
    bp = tmp_path / "report.ixl"
    ironxl.learn(ref, out=bp)
    from conftest import section10_rules
    (tmp_path / "rules.json").write_text(json.dumps(section10_rules(bp)))
    ironxl.amend(bp, tmp_path / "rules.json")
    tbf = G.write_csv(tmp_path / "tb.csv", *G.tb_2026_rows(include_insurance=True))
    mon = G.write_csv(tmp_path / "monthly.csv", *G.monthly_2026_rows())
    plan_path = tmp_path / "plan.json"
    ironxl.plan(bp, [tbf, mon], period="2026", out=plan_path)
    out = tmp_path / "out.xlsx"
    ironxl.recreate(ironxl.load_plan(plan_path), out)
    rep = ironxl.verify(out, plan=plan_path, backends=["excel"])
    assert rep.statuses["numerical"] == "verified", rep.human()
    assert rep.calc["engine"] == "excel"
    bad = tmp_path / "bad.xlsx"
    with zipfile.ZipFile(out) as zin, zipfile.ZipFile(bad, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/worksheets/sheet2.xml":
                text = data.decode("utf-8")
                assert text.count("<f>SUM(B6:B7)</f><v>1141500</v>") == 1
                data = text.replace("<f>SUM(B6:B7)</f><v>1141500</v>", "<f>SUM(B6:B7)</f><v>1141501</v>").encode()
            zout.writestr(info, data)
    rep = ironxl.verify(bad, plan=plan_path, backends=["excel"])
    assert {c.id: c.status for c in rep.checks}["calculation"] == "fail"


@real_excel
def test_excel_refusal_reaches_the_report_as_review(tmp_path):
    raw = _book({"B1": '=WEBSERVICE("http://example.invalid")'})
    p = tmp_path / "w.xlsx"
    p.write_bytes(raw)
    before = _excel_pids()
    res = B.run_excel(p, _model(raw))
    assert "not given to Excel" in res.failed and not res.values
    assert _excel_pids() <= before                     # Excel was never started
