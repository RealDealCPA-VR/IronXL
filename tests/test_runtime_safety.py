"""Calculation backends and runtime layer: wrong values never certified, inputs never overwritten, nothing read or
written outside the workspace, bad input never ends a server, and no process or temp file left behind."""
from __future__ import annotations

import hashlib
import importlib
import io
import json
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import zipfile
from pathlib import Path

import openpyxl
import pytest
from lxml import etree
from openpyxl.packaging.custom import FloatProperty, StringProperty
from openpyxl.workbook.defined_name import DefinedName

from ironxl.adapters.package import SafePackage
from ironxl.errors import InvalidInputError, OutputExistsError, UnsafeInputError
from ironxl.inventory.cells import load_model
from ironxl.ir.plan_integrity import PlanIntegrityError
from ironxl.runtime import api, batch, cli, mcp_server, resources
from ironxl.runtime.export import _confidential, export_sanitized
from ironxl.ui import server
from ironxl.verify import backends as B
from ironxl.verify import engine_local as L
from ironxl.verify import excel_worker as W

M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _sha(p) -> str:
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


def _book(cells: dict, cached: dict | None = None, *, setup=None) -> bytes:
    """A one-sheet workbook ("S"); ``cached`` gives formula cells the cached result text Excel would store."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    for addr, v in cells.items():
        ws[addr] = v
    if setup:
        setup(wb)
    buf = io.BytesIO()
    wb.save(buf)
    if not cached:
        return buf.getvalue()
    out = io.BytesIO()
    with zipfile.ZipFile(buf) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                root = etree.fromstring(data)
                for c in root.iter(f"{{{M}}}c"):
                    if c.get("r") in cached:
                        for v in c.findall(f"{{{M}}}v"):
                            c.remove(v)
                        etree.SubElement(c, f"{{{M}}}v").text = cached[c.get("r")]
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(info, data)
    return out.getvalue()


def _model(raw: bytes):
    return load_model(SafePackage(raw, name="w.xlsx"))


def _keys(model):
    return [(s, r, c) for s, r, c, _ci in model.formula_cells()]


def _alive(pid: int) -> bool:
    if os.name == "nt":
        import ctypes
        k32 = ctypes.windll.kernel32
        h = k32.OpenProcess(0x1000 | 0x100000, False, pid)        # query limited information | synchronize
        if not h:
            return False
        try:
            return k32.WaitForSingleObject(h, 0) == 0x102            # WAIT_TIMEOUT: still running
        finally:
            k32.CloseHandle(h)
    try:
        os.kill(pid, 0)
    except OSError:
        return False
    return True


# --- formulas engine ------------------------------------------------------------------------------------

def test_local_mode_never_rounds_a_formula_result_it_is_given():
    # B1's cached 0 is wrong (A1 * 1e20 = 20000); rounding A1's cached 2e-16 to 0 made it look right
    raw = _book({"A1": "=2/10^16", "B1": "=A1*10^20"}, {"A1": "2E-16", "B1": "0"})
    m = _model(raw)
    res = B.run_formulas_local(m, _keys(m))
    assert res.values[("S", 1, 2)] == pytest.approx(20000.0)


def test_ranges_ending_in_the_last_row_or_column_are_not_covered_rather_than_failed(tmp_path):
    # the formulas package reads A4:A1048576 (and A4:XFD4) as A4 alone: these correct cached values must not fail
    def setup(wb):
        wb.defined_names["Amounts"] = DefinedName("Amounts", attr_text="S!$B$4:$B$1048576")
    cells = {"A1": "Title", "A3": "Account", "B3": "Amount", "E1": "=COUNTA(A4:A1048576)",
             "E2": "=COUNTA(A1:A1048576)", "E3": "=E1*2", "E4": "=COUNTA(A:A)", "E5": "=SUM(Amounts)",
             "E6": "=COUNTA(A4:XFD4)"}
    for i, (a, v) in enumerate([("Rent", 200), ("Wages", 500), ("Utilities", 60), ("Insurance", 40)], start=4):
        cells[f"A{i}"], cells[f"B{i}"] = a, v
    raw = _book(cells, {"E1": "4", "E2": "6", "E3": "8", "E4": "6", "E5": "800", "E6": "2"}, setup=setup)
    p = tmp_path / "w.xlsx"
    p.write_bytes(raw)
    m = _model(raw)
    edge = {("S", r, 5) for r in (1, 2, 5, 6)}
    whole, local = B.run_formulas(p, ["S"]), B.run_formulas_local(m, _keys(m))
    for res, misread in ((whole, edge | {("S", 3, 5)}), (local, edge)):
        assert not res.failed and misread <= set(res.uncovered) and not misread & set(res.values)
        assert res.values[("S", 4, 5)] == 6
    assert local.values[("S", 3, 5)] == 8


def test_an_array_reading_a_misread_range_is_not_evidence_in_any_result_cell(tmp_path):
    from openpyxl.worksheet.formula import ArrayFormula

    def setup(wb):
        wb["S"]["E1"] = ArrayFormula("E1:E3", "=ROW(A1:A3)*COUNTA(A1:A1048576)")
    raw = _book({"A1": "a", "A2": "b", "A3": "c", "G1": "=E2+1", "H1": "=5"}, {"E1": "3", "G1": "7", "H1": "5"},
                setup=setup)
    p = tmp_path / "w.xlsx"
    p.write_bytes(raw)
    res = B.run_formulas(p, ["S"], _model(raw))
    misread = {("S", r, 5) for r in (1, 2, 3)} | {("S", 1, 7)}     # the whole result, and G1 reading E2
    assert misread <= set(res.uncovered) and not misread & set(res.values)
    assert res.values[("S", 1, 8)] == 5


def test_hidden_defined_names_are_evaluated_and_the_workbook_is_not_changed(tmp_path):
    def setup(wb):
        wb.defined_names["Rate"] = DefinedName("Rate", attr_text="S!$B$1", hidden=True)
    p = tmp_path / "w.xlsx"
    p.write_bytes(_book({"A1": 10, "B1": 0.5, "C1": "=A1*Rate"}, setup=setup))
    h = _sha(p)
    res = B.run_formulas(p, ["S"])
    assert not res.failed and res.values[("S", 1, 3)] == 5.0
    assert _sha(p) == h


def test_a_hung_engine_worker_is_ended_and_its_cells_stay_uncovered(monkeypatch):
    monkeypatch.setattr(L, "WORKER", ["-c", "import time; time.sleep(60)"])
    monkeypatch.setattr(L, "CHUNK", 1)
    monkeypatch.setenv("IRONXL_ENGINE_WORKERS", "2")
    monkeypatch.setenv("IRONXL_ENGINE_TIMEOUT", "2")
    m = _model(_book({"A1": 1, "B1": "=A1*2", "B2": "=A1+1", "B3": "=A1-1"}, {"B1": "2", "B2": "2", "B3": "0"}))
    t0 = time.time()
    values, uncovered, _secs, mode = L.run_local(m, _keys(m), threading.Lock())
    assert time.time() - t0 < 30 and "worker processes" in mode
    assert values == {} and set(uncovered) == set(_keys(m))
    assert any("no result within" in why for why in uncovered.values())


# --- Excel ------------------------------------------------------------------------------------------------

def test_every_error_the_excel_worker_reports_is_an_error():
    assert set(W._XL_ERRORS.values()) <= set(B.ERRORS)
    assert all(B.is_error(e) for e in ("#CONNECT!", "#BLOCKED!", "#UNKNOWN!", "#FIELD!", "#BUSY!", "#calc!"))


def test_excels_private_copy_is_removed_once_released(tmp_path, monkeypatch):
    tmpdir = tmp_path / "t"
    tmpdir.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(tmpdir))
    script = tmp_path / "fake_worker.py"
    # a stand-in for Excel keeps the private copy open for a while after the worker has replied
    script.write_text(
        "import json, subprocess, sys, time\n"
        "req = json.loads(sys.stdin.read())\n"
        "holder = subprocess.Popen([sys.executable, '-c', 'import sys, time; f = open(sys.argv[1], \"rb\"); "
        "time.sleep(3)', req['path']], stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, "
        "stderr=subprocess.DEVNULL)\n"
        "time.sleep(1)\n"
        "open(req['pid_file'], 'w').write(str(holder.pid))\n"
        "print(json.dumps({'values': {'S': [[1, 2, 20.0]]}}))\n", encoding="utf-8")
    monkeypatch.setattr(B, "EXCEL_WORKER", [str(script)])
    p = tmp_path / "w.xlsx"
    p.write_bytes(_book({"A1": 10, "B1": "=A1*2"}))
    res = B.excel_compute(p, {"S": [[1, 2]]}, timeout=60)
    assert res.values == {("S", 1, 2): 20.0}
    for t in threading.enumerate():
        if t.name == "ironxl-excel-reaper":
            t.join(60)
    assert list(tmpdir.iterdir()) == []


def test_excel_path_is_looked_up_only_on_windows(monkeypatch):
    found = B.excel_path()
    assert found is None or Path(found).exists()
    monkeypatch.setattr(sys, "platform", "linux")
    assert B.excel_path() is None


# --- LibreOffice (a fake soffice: LibreOffice is not needed) ----------------------------------------------

_FAKE_SOFFICE = """
import os, pathlib, shutil, subprocess, sys, time
a = sys.argv[1:]
if os.environ.get("FAKE_SOFFICE_HANG"):       # soffice hands the work to a child (soffice.bin) and hangs
    child = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(60)"], stdin=subprocess.DEVNULL,
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    pathlib.Path(os.environ["FAKE_SOFFICE_HANG"]).write_text(str(child.pid))
    time.sleep(60)
out, src = pathlib.Path(a[a.index("--outdir") + 1]), pathlib.Path(a[-1])
shutil.copyfile(src, out / (src.stem + ".xlsx"))      # as LibreOffice names its output; cached values kept
"""


@pytest.fixture
def fake_soffice(tmp_path, monkeypatch):
    script = tmp_path / "fake_soffice.py"
    script.write_text(_FAKE_SOFFICE, encoding="utf-8")
    if os.name == "nt":
        exe = tmp_path / "fake_soffice.bat"
        exe.write_text(f'@"{sys.executable}" "{script}" %*\r\n', encoding="utf-8")
    else:
        exe = tmp_path / "fake_soffice"
        exe.write_text(f'#!/bin/sh\nexec "{sys.executable}" "{script}" "$@"\n', encoding="utf-8")
        exe.chmod(0o755)
    monkeypatch.setenv("IRONXL_SOFFICE", str(exe))
    return exe


@pytest.mark.parametrize("date1904,serial", [(False, "45292"), (True, "43830")])
@pytest.mark.parametrize("suffix", [".xlsx", ".xlsm"])
def test_libreoffice_reads_date_results_as_serials(tmp_path, fake_soffice, date1904, serial, suffix):
    def setup(wb):
        wb["S"]["A1"].number_format = "yyyy-mm-dd"
        if date1904:
            from openpyxl.utils.datetime import CALENDAR_MAC_1904
            wb.epoch = CALENDAR_MAC_1904
    p = tmp_path / ("w" + suffix)
    p.write_bytes(_book({"A1": "=DATE(2024,1,1)"}, {"A1": serial}, setup=setup))
    res = B.run_libreoffice(p)
    assert not res.failed and res.values == {("S", 1, 1): float(serial)}


def test_a_libreoffice_timeout_ends_every_process_it_started(tmp_path, fake_soffice, monkeypatch):
    pid_file = tmp_path / "child.pid"
    monkeypatch.setenv("FAKE_SOFFICE_HANG", str(pid_file))
    p = tmp_path / "w.xlsx"
    p.write_bytes(_book({"A1": "=1+1"}, {"A1": "2"}))
    t0 = time.time()
    res = B.run_libreoffice(p, timeout=5)
    assert "did not finish" in res.failed and res.values == {}
    assert time.time() - t0 < 30
    child = int(pid_file.read_text())
    for _ in range(50):
        if not _alive(child):
            break
        time.sleep(0.1)
    assert not _alive(child)


# --- sanitised export -------------------------------------------------------------------------------------

def test_values_export_leaves_no_client_value(tmp_path):
    import datetime as dt

    def setup(wb):
        ws = wb["S"]
        for i, (a, v) in enumerate([("Cash", 12345.67), ("Bank", 7654.32), ("Debtors", 9999.11)], start=2):
            ws.cell(i, 1, a)
            ws.cell(i, 2, v)
            ws.cell(i, 3, dt.datetime(2026, 3, 14))
        wb.defined_names["Rate"] = DefinedName("Rate", attr_text="0.0725")
        wb.defined_names["TaxRate"] = DefinedName("TaxRate", attr_text="{0.0625}")
        wb.defined_names["Bonus"] = DefinedName("Bonus", attr_text="48000+2500")
        ws["B6"] = "=ROUND(B5+383517,2)"
        ws.oddHeader.left.text = "Prepared for Globex Holdings"
        wb.custom_doc_props.append(FloatProperty(name="DealValue", value=4815162342.0))
        wb.custom_doc_props.append(StringProperty(name="Client", value="Acme Secret Holdings"))
        wb.iso_dates = True                                     # dates stored as t="d"
    raw = _book({"A1": "Account", "B1": "Amount", "C1": "Date", "A5": "Total", "B5": "=SUM(B2:B4)*Rate"},
                setup=setup)
    with zipfile.ZipFile(io.BytesIO(raw)) as zin, zipfile.ZipFile(tmp_path / "ref.xlsx", "w") as z:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "_rels/.rels":
                data = data.replace(b"</Relationships>", b'<Relationship Id="rId9" Type="http://schemas.'
                                    b'openxmlformats.org/package/2006/relationships/metadata/thumbnail" '
                                    b'Target="docProps/thumbnail.jpeg"/></Relationships>')
            z.writestr(info, data)
        z.writestr("docProps/thumbnail.jpeg", b"\xff\xd8\xff\xe0FAKE-THUMBNAIL")
    nums, texts, _s = _confidential((tmp_path / "ref.xlsx").read_bytes(), "values")
    assert {0.0725, 0.0625, 48000, 2500, 383517} <= nums and 2 not in nums     # the leak scan looks for them
    assert "2026-03-14" in texts and any("Globex" in t for t in texts)
    api.learn(tmp_path / "ref.xlsx", out=tmp_path / "bp.ixl")
    r = export_sanitized(tmp_path / "bp.ixl", tmp_path / "tmpl.ixl", level="values")
    assert r["leaks"] == 0
    with zipfile.ZipFile(tmp_path / "tmpl.ixl") as zb:
        name = next(n for n in zb.namelist() if n.startswith("reference/"))
        with zipfile.ZipFile(io.BytesIO(zb.read(name))) as zr:
            assert not any(n.startswith("docProps/thumbnail") for n in zr.namelist())
            blob = b"".join(zr.read(n) for n in zr.namelist())
    for needle in (b"12345.67", b"0.0725", b"0.0625", b"48000", b"2500", b"383517", b"Globex", b"4815162342",
                   b"Acme Secret", b"2026-03-14", b"FAKE-THUMBNAIL", b"thumbnail"):
        assert needle not in blob, needle
    assert b"ROUND(B5+0,2)" in blob                               # structural arguments kept


# --- api: inputs and the workspace ----------------------------------------------------------------------

def _tb_inputs(d: Path) -> tuple[Path, Path]:
    raw = _book({"A1": "Account", "B1": "Amount", "A2": "Cash", "B2": 5, "A3": "Bank", "B3": 7,
                 "A4": "Total", "B4": "=SUM(B2:B3)"}, {"B4": "12"})
    (d / "ref.xlsx").write_bytes(raw)
    (d / "tb.csv").write_text("Account,Amount\nCash,6\nBank,8\n", encoding="utf-8")
    return d / "ref.xlsx", d / "tb.csv"


def test_learn_and_plan_never_write_over_an_input(tmp_path, monkeypatch):
    ref, csv = _tb_inputs(tmp_path)
    before = {p: _sha(p) for p in (ref, csv)}
    with pytest.raises(OutputExistsError):
        api.learn(ref, out=ref)
    with pytest.raises(OutputExistsError):
        api.learn(ref, examples=[str(csv)], out=tmp_path / "." / "tb.csv")
    bp = tmp_path / "bp.ixl"
    api.learn(ref, out=bp)
    before[bp] = _sha(bp)
    for out in (bp, csv):
        with pytest.raises(OutputExistsError):
            api.plan(bp, [csv], out=out)
    with pytest.raises(OutputExistsError):
        api.plan(bp, [], history={"2025": str(csv)}, out=csv)
    plan = tmp_path / "plan.json"
    api.plan(bp, [csv], out=plan)
    before[plan] = _sha(plan)
    for f in (bp, csv, plan):
        with pytest.raises(OutputExistsError):
            api.verify(tmp_path / "o.xlsx", plan=plan, report_out=f)
        with pytest.raises(OutputExistsError):
            api.recreate(plan, f, overwrite=True, allow_partial=True)
        with pytest.raises(OutputExistsError):
            api.recreate(plan, tmp_path / "o.xlsx", report_out=f, allow_partial=True)
    assert not (tmp_path / "o.xlsx").exists()
    assert {p: _sha(p) for p in before} == before
    monkeypatch.setenv("IRONXL_WORKSPACE", str(tmp_path))
    res = mcp_server.handle({"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": {
        "name": "ironxl_learn", "arguments": {"reference": str(ref), "out": str(ref)}}})
    assert res["result"]["isError"] is True and _sha(ref) == before[ref]


def test_amend_merges_every_rule_learn_accepts(tmp_path):
    ref, csv = _tb_inputs(tmp_path)
    csv.write_text("Account,Amount,Note\nCash,6,x\nBank,8,y\n", encoding="utf-8")
    bp = tmp_path / "bp.ixl"
    rid = api.learn(ref, out=bp).blueprint.regions[0].id
    assert "unconsumed_column" in [e.kind for e in api.plan(bp, [csv]).exceptions]
    b = api.amend(bp, {"ignore_columns": {"*": ["Note"]}, "key_fields": {rid: ["key"]}})
    assert b.blueprint.rules.ignore_columns == {"*": ["Note"]} and b.blueprint.rules.key_fields == {rid: ["key"]}
    assert "unconsumed_column" not in [e.kind for e in api.plan(bp, [csv]).exceptions]
    b = api.amend(bp, {"ignore_columns": {"*": ["Memo"]}})                # merged, not replaced
    assert b.blueprint.rules.ignore_columns == {"*": ["Memo", "Note"]}
    assert b.blueprint.rules.key_fields == {rid: ["key"]}


def test_amend_stores_a_label_field_binding_and_the_plan_uses_it(tmp_path):
    (tmp_path / "ref.xlsx").write_bytes(_book({
        "A1": "Code", "B1": "Account", "C1": "Amount", "A2": "1000", "B2": "Cash", "C2": 5, "A3": "2000", "B3": "Bank",
        "C3": 7, "A4": "3000", "B4": "Debtors", "C4": 9, "B5": "Total", "C5": "=SUM(C2:C4)"}, {"C5": "21"}))
    (tmp_path / "tb.csv").write_text("Code,Name,Title,Amount\n1000,Cash,X1,6\n2000,Bank,X2,8\n3000,Debtors,X3,10\n",
                                     encoding="utf-8")
    bp = tmp_path / "bp.ixl"
    reg = api.learn(tmp_path / "ref.xlsx", out=bp).blueprint.regions[0]
    label = next(f.id for f in reg.fields if f.role == "label")
    assert api.plan(bp, [tmp_path / "tb.csv"]).bindings[0].label_columns == {label: "Name"}     # by header
    b = api.amend(bp, {"field_bindings": {reg.id: {label: "Title"}}})
    assert b.blueprint.rules.field_bindings == {reg.id: {label: "Title"}}
    assert api.plan(bp, [tmp_path / "tb.csv"]).bindings[0].label_columns == {label: "Title"}


def test_paths_in_a_plan_are_opened_where_they_were_checked(tmp_path, monkeypatch):
    ws, cwd = tmp_path / "ws", tmp_path / "elsewhere"
    ws.mkdir()
    cwd.mkdir()
    monkeypatch.chdir(ws)
    _tb_inputs(ws)
    api.learn("ref.xlsx", out="bp.ixl")
    api.plan("bp.ixl", ["tb.csv"], out="plan.json")          # the plan names its files relative to ws
    for f in ("bp.ixl", "tb.csv"):                              # identical copies outside the workspace
        shutil.copyfile(ws / f, cwd / f)
    monkeypatch.chdir(cwd)
    with pytest.raises(PlanIntegrityError, match="outside the workspace"):
        api.recreate(ws / "plan.json", ws / "o.xlsx", workspace=ws)
    with pytest.raises(PlanIntegrityError, match="outside the workspace"):
        api.verify(ws / "o.xlsx", plan=ws / "plan.json", workspace=ws)
    assert not (ws / "o.xlsx").exists()
    monkeypatch.chdir(ws)
    escaped = tmp_path / "escaped.report.json"
    with pytest.raises(PlanIntegrityError, match="outside the workspace"):
        api.recreate("plan.json", "o.xlsx", workspace=ws, report_out=escaped)
    with pytest.raises(PlanIntegrityError, match="outside the workspace"):
        api.verify("o.xlsx", plan="plan.json", workspace=ws, report_out=escaped)
    assert not escaped.exists() and not (ws / "o.xlsx").exists()


def test_verify_re_derives_a_plan_read_from_a_file(tmp_path):
    from ironxl.ir.plan_integrity import seal
    from ironxl.ir.schema import pretty_json
    ref, csv = _tb_inputs(tmp_path)
    api.learn(ref, out=tmp_path / "bp.ixl")
    api.plan(tmp_path / "bp.ixl", [csv], out=tmp_path / "plan.json")
    api.verify(ref, plan=tmp_path / "plan.json", backends=[])          # a genuine plan is accepted
    p = api.load_plan(tmp_path / "plan.json")
    p.operations.append({"op": "set_value", "sheet": "S", "row": 1, "col": 1, "cell": "A1", "type": "text",
                         "value": "Forged", "reason": "x"})
    seal(p)                                                            # anyone can reseal: it is a plain hash
    (tmp_path / "forged.json").write_bytes(pretty_json(p).encode("utf-8"))
    with pytest.raises(PlanIntegrityError, match="does not match what the planner derives"):
        api.verify(ref, plan=tmp_path / "forged.json", backends=[])


R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _repackaged(raw: bytes, edit: dict, extra: dict) -> bytes:
    """``edit``: part -> (old, new) text replacement; ``extra``: new parts."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw)) as zin, zipfile.ZipFile(out, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename in edit:
                old, new = edit[info.filename]
                assert old in data
                data = data.replace(old, new)
            zout.writestr(info, data)
        for n, d in extra.items():
            zout.writestr(n, d)
    return out.getvalue()


def test_a_link_under_any_part_name_is_never_followed(tmp_path, fake_soffice):
    secret = tmp_path / "secret.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet1"
    wb.active["A1"] = 4242
    wb.save(secret)
    raw = _repackaged(_book({"A1": "=[1]Sheet1!A1"}, {"A1": "0"}), {
        "xl/workbook.xml": (b"<sheets>", f'<externalReferences><externalReference xmlns:r="{R_NS}" r:id="rId99"/>'
                                         f'</externalReferences><sheets>'.encode()),
        "xl/_rels/workbook.xml.rels": (b"</Relationships>", f'<Relationship Id="rId99" Type="{R_NS}/externalLink" '
                                                            f'Target="links/l1.xml"/></Relationships>'.encode()),
    }, {
        "xl/links/l1.xml": f'<externalLink xmlns="{M}" xmlns:r="{R_NS}"><externalBook r:id="rId1"><sheetNames>'
                           f'<sheetName val="Sheet1"/></sheetNames></externalBook></externalLink>'.encode(),
        "xl/links/_rels/l1.xml.rels": f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
                                      f'relationships"><Relationship Id="rId1" Type="{R_NS}/externalLinkPath" '
                                      f'Target="{secret.as_posix()}" TargetMode="External"/></Relationships>'.encode(),
    })
    p = tmp_path / "w.xlsx"
    p.write_bytes(raw)
    for res in (B.run_formulas(p, ["S"]), B.run_libreoffice(p)):
        assert "external links" in res.failed and 4242 not in res.values.values()
    assert "external links" in B.excel_refusal(p, _model(raw))


def test_macros_are_found_by_content_type_whatever_the_part_is_called(tmp_path):
    raw = _repackaged(_book({"A1": "=1+1"}), {"[Content_Types].xml": (
        b"</Types>", b'<Override PartName="/xl/stuff.bin" ContentType="application/vnd.ms-office.vbaProject"/>'
                     b'</Types>')}, {"xl/stuff.bin": b"\0" * 16})
    p = tmp_path / "w.xlsx"
    p.write_bytes(raw)
    assert "VBA macros" in B.excel_refusal(p, _model(raw))
    assert B.reaches_out(p) is None                    # the formulas engine and LibreOffice never run macros


def test_mcp_and_cli_never_replace_a_file_named_as_output(tmp_path, monkeypatch, capsys):
    ref, csv = _tb_inputs(tmp_path)
    final = tmp_path / "final_2026.xlsx"
    shutil.copyfile(ref, final)
    before = {p: _sha(p) for p in (final, csv)}
    monkeypatch.setenv("IRONXL_WORKSPACE", str(tmp_path))
    assert _call("ironxl_learn", {"reference": "ref.xlsx", "out": "final_2026.xlsx"})["result"]["isError"] is True
    assert _call("ironxl_learn", {"reference": "ref.xlsx", "out": "bp.ixl"})["result"]["isError"] is False
    assert _call("ironxl_plan", {"blueprint": "bp.ixl", "data": ["ref.xlsx"], "out": "tb.csv"})["result"]["isError"]
    for argv in (["learn", str(ref), "--out", str(final)], ["plan", str(tmp_path / "bp.ixl"), "--data", str(ref),
                 "--out", str(csv)], ["export", str(tmp_path / "bp.ixl"), "--out", str(final)]):
        assert cli.main(argv) == 5
    assert {p: _sha(p) for p in before} == before


def test_an_existing_report_is_never_replaced(tmp_path, monkeypatch):
    ws, cwd = tmp_path / "ws", tmp_path / "elsewhere"
    ws.mkdir()
    cwd.mkdir()
    ref, csv = _tb_inputs(ws)
    api.learn(ref, out=ws / "bp.ixl")
    api.plan(ws / "bp.ixl", [csv], out=ws / "plan.json")
    for name in ("o.xlsx.report.json", "r.json"):
        (ws / name).write_text("keep", encoding="utf-8")
    with pytest.raises(OutputExistsError):                           # the default report next to the output
        api.recreate(ws / "plan.json", ws / "o.xlsx", allow_partial=True)
    with pytest.raises(OutputExistsError):
        api.verify(ref, plan=ws / "plan.json", report_out=ws / "r.json")
    monkeypatch.chdir(cwd)                                           # relative to the workspace, not the cwd
    assert cli.main(["verify", str(ref), "--plan", str(ws / "plan.json"), "--report", "r.json",
                     "--workspace", str(ws)]) == 5
    assert {f.read_text() for f in (ws / "o.xlsx.report.json", ws / "r.json")} == {"keep"}
    assert not (ws / "o.xlsx").exists()


def test_an_unsafe_input_exits_3_as_documented(tmp_path):
    assert UnsafeInputError("x").exit_code == 3
    bad = tmp_path / "bad.ixl"
    with zipfile.ZipFile(bad, "w") as z:
        z.writestr("../evil.json", b"{}")
    assert cli.main(["inspect", str(bad)]) == 3


# --- MCP server -------------------------------------------------------------------------------------------

def _call(name: str, arguments) -> dict:
    return mcp_server.handle({"jsonrpc": "2.0", "id": 7, "method": "tools/call",
                              "params": {"name": name, "arguments": arguments}})


def test_mcp_bad_input_is_an_error_result_never_a_crash(tmp_path, monkeypatch):
    monkeypatch.setenv("IRONXL_WORKSPACE", str(tmp_path))
    assert mcp_server.handle([1, 2])["error"]["code"] == -32600
    assert _call("ironxl_plan", {"blueprint": "b.ixl", "data": ["a.csv"], "out": "p.json",
                                 "history": ["2025"]})["result"]["isError"] is True
    assert _call("ironxl_learn", {"reference": 5, "out": "x.ixl"})["result"]["isError"] is True
    outside = tmp_path.parent / "outside_rules.json"
    outside.write_text('{"ignore_keys": ["SECRET"]}', encoding="utf-8")
    res = _call("ironxl_amend", {"blueprint": "b.ixl", "rules": str(outside)})
    assert res["result"]["isError"] is True and "rules must be a JSON object" in res["result"]["content"][0]["text"]


def test_mcp_main_answers_every_line(tmp_path, monkeypatch, capsys):
    monkeypatch.setenv("IRONXL_WORKSPACE", str(tmp_path))
    lines = ["[1,2]", "not json", "",
             json.dumps({"jsonrpc": "2.0", "id": 1, "method": "tools/call",
                         "params": {"name": "ironxl_learn", "arguments": {"reference": 5, "out": "x.ixl"}}}),
             json.dumps({"jsonrpc": "2.0", "id": 2, "method": "ping"})]
    monkeypatch.setattr(sys, "stdin", io.StringIO("\n".join(lines) + "\n"))
    mcp_server.main()
    out = [json.loads(line) for line in capsys.readouterr().out.splitlines()]
    assert [o.get("error", {}).get("code") for o in out] == [-32600, -32700, None, None]
    assert out[2]["result"]["isError"] is True and out[3] == {"jsonrpc": "2.0", "id": 2, "result": {}}


# --- UI server --------------------------------------------------------------------------------------------

def test_importing_the_ui_creates_no_workspace(tmp_path, monkeypatch):
    monkeypatch.setattr(tempfile, "tempdir", str(tmp_path))
    importlib.reload(server)
    assert list(tmp_path.iterdir()) == []


def _raw_post(port: int, head: bytes) -> bytes:
    with socket.create_connection(("127.0.0.1", port)) as s:
        s.sendall(head + b"\r\n")
        s.shutdown(socket.SHUT_WR)
        return s.recv(4096).split(b"\r\n", 1)[0]


def test_ui_limits_uploads_and_cleans_up(tmp_path, monkeypatch):
    import urllib.request
    monkeypatch.setattr(tempfile, "tempdir", str(tmp_path))
    monkeypatch.setattr(server._State, "workspace", None)
    monkeypatch.setattr(server, "MAX_UPLOAD", 1000)
    httpd = server.serve(port=0, open_browser=False, block=False)
    ws = server._State.workspace
    port = httpd.server_address[1]
    threading.Thread(target=httpd.serve_forever, daemon=True).start()

    def post(path, obj):
        req = urllib.request.Request(f"http://127.0.0.1:{port}{path}", data=json.dumps(obj).encode(), method="POST")
        try:
            return json.loads(urllib.request.urlopen(req).read())
        except urllib.error.HTTPError as exc:        # a malformed request: 400 with the error
            return json.loads(exc.read())
    try:
        assert ws.is_dir() and ws.parent == tmp_path
        up = b"POST /api/upload?name=big.bin HTTP/1.1\r\nHost: 127.0.0.1\r\n"
        assert b" 411 " in _raw_post(port, up + b"Content-Length: -1\r\n")       # read(-1) would read to EOF
        assert b" 411 " in _raw_post(port, up + b"Content-Length: 1e3\r\n")
        assert b" 411 " in _raw_post(port, up)
        assert b" 413 " in _raw_post(port, up + b"Content-Length: 5000\r\n")
        assert not (ws / "big.bin").exists()
        (ws / "bad.xlsx").write_bytes(b"not a zip")
        assert "error" in post("/api/learn", {"reference": "bad.xlsx"})
        assert sorted(p.name for p in ws.iterdir()) == ["bad.xlsx"]        # no empty placeholder .ixl
        outside = tmp_path / "outside_rules.json"
        outside.write_text('{"ignore_keys": ["SECRET"]}', encoding="utf-8")
        j = post("/api/amend", {"blueprint": "x.ixl", "rules": str(outside)})
        assert j["error"]["message"] == "'rules' must be a dict"
    finally:
        httpd.shutdown()
        httpd.server_close()
    assert not ws.exists() and server._State.workspace is None


# --- batch ------------------------------------------------------------------------------------------------

def test_batch_key_covers_the_engines_and_data_must_be_a_list(tmp_path):
    ref, csv = _tb_inputs(tmp_path)
    job = {"id": "j", "blueprint": str(ref), "data": [str(csv)], "period": None, "history": {},
           "allow_partial": False}
    keys = {batch.job_key(job), batch.job_key(job, ["formulas"]), batch.job_key(job, ["libreoffice"])}
    assert len(keys) == 3 and batch.job_key(job, ["excel", "formulas"]) == batch.job_key(job, ["formulas", "excel"])
    m = tmp_path / "m.json"
    m.write_text(json.dumps({"jobs": [{"id": "j", "blueprint": "ref.xlsx", "data": "tb.csv"}]}), encoding="utf-8")
    with pytest.raises(InvalidInputError, match="must be a list"):
        batch.load_manifest(m)
    m.write_text(json.dumps({"jobs": [{"id": "j", "blueprint": "ref.xlsx", "data": ["tb.csv"]}],
                             "backends": "formulas"}), encoding="utf-8")
    with pytest.raises(InvalidInputError, match="must be a list"):
        batch.load_manifest(m)


def test_peak_rss_is_reported():
    assert resources.peak_rss_mb() > 1


def test_misspelt_or_malformed_region_policies_are_refused(tmp_path):
    wb = openpyxl.Workbook()
    for r in [["Rates FY2025"], [], ["Tier", "Rate"], ["A", 0.1], ["B", 0.2]]:
        wb.active.append(r)
    wb.save(tmp_path / "r.xlsx")
    bp = api.learn(tmp_path / "r.xlsx").blueprint
    rid, fid = bp.regions[0].id, bp.regions[0].fields[0].id
    api.validate_rules(bp, api._rules({"region_policies": {rid: {"source": "none", "reclassify": {"x": "COGS"},
                                                                 "fields": {fid: {"null_policy": "zero"}}}}}))
    for rules in ({"region_policies": {rid: {"sourse": "none"}}}, {"region_policies": {rid: {"source": "keep"}}},
                  {"region_policies": {rid: {"reclassify": ["x"]}}}, {"region_policies": {rid: "none"}},
                  {"region_policies": {rid: {"absence": ["remove"]}}}, {"historical": {f"{rid}:x": "retain"}},
                  {"region_policies": {rid: {"fields": {fid: "zero"}}}},
                  {"region_policies": {rid: {"sections": {"x": [rid]}}}}):     # (the proposal's shape: choose one)
        with pytest.raises(InvalidInputError):            # refused as invalid, never a crash of another type
            api.validate_rules(bp, api._rules(rules))


def test_python_dash_m_ironxl_runs_the_command_line():
    root = Path(__file__).resolve().parents[1]
    r = subprocess.run([sys.executable, "-m", "ironxl", "capabilities"], cwd=root, capture_output=True, text=True,
                       env=dict(os.environ, IRONXL_EXCEL="0"), timeout=120)
    assert r.returncode == 0, r.stderr


def test_inspect_of_a_cell_without_its_sheet_is_a_usage_error(tmp_path, capsys):
    ref, _csv = _tb_inputs(tmp_path)
    api.learn(ref, out=tmp_path / "bp.ixl")
    assert cli.main(["inspect", str(tmp_path / "bp.ixl"), "--cell", "B5"]) == 5
    err = json.loads(capsys.readouterr().err)
    assert err["error"] == "invalid_input" and "TB!C5" in err["message"]


def test_history_for_the_plan_period_or_later_is_refused(tmp_path, capsys):
    ref, csv = _tb_inputs(tmp_path)
    api.learn(ref, out=tmp_path / "bp.ixl")
    for year in ("2026", "2027"):
        args = ["plan", str(tmp_path / "bp.ixl"), "--data", str(csv), "--period", "2026", "--history",
                f"{year}={csv}", "--out", str(tmp_path / f"p{year}.json")]
        assert cli.main(args) == 5 and not (tmp_path / f"p{year}.json").exists()
        assert "not earlier than the plan period" in json.loads(capsys.readouterr().err)["message"]
    assert cli.main(["plan", str(tmp_path / "bp.ixl"), "--data", str(csv), "--period", "2026", "--history",
                     f"2025={csv}", "--out", str(tmp_path / "ok.json")]) in (0, 2)


def test_a_batch_job_lives_in_exactly_one_place(tmp_path):
    out = tmp_path / "out"
    for st in batch.STATES:
        (out / st).mkdir(parents=True)
    (out / "rejected" / "j1").mkdir()                       # an earlier run rejected j1, then one sent it to review
    (out / "review" / "j1.xlsx").write_bytes(b"draft")
    (out / "review" / "j1.report.json").write_text("{}")
    staged = tmp_path / "stage"
    staged.mkdir()
    (staged / "o.xlsx").write_bytes(b"ok")
    batch._publish(out, {"id": "j1", "status": "verified", "output": str(staged / "o.xlsx"), "report": None,
                         "staging": str(staged)})
    assert sorted(p.relative_to(out).as_posix() for p in out.rglob("*")) == [
        "rejected", "review", "verified", "verified/j1.xlsx"]


def test_diff_shows_every_formula_with_its_equals_sign(tmp_path):
    a, b = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    a.write_bytes(_book({"A1": 1, "B1": "=A1*2", "C1": "=A1+1"}))
    b.write_bytes(_book({"A1": 1, "B1": "=A1*3", "D1": "=A1-1"}))
    got = {c["cell"]: (c["change"], c.get("old"), c.get("new")) for c in api.diff(a, b)["cells"]}
    assert got == {"S!B1": ("modified", "=A1*2", "=A1*3"), "S!C1": ("removed", "=A1+1", None),
                   "S!D1": ("added", None, "=A1-1")}


def _two_input_fields(d: Path):
    (d / "ref.xlsx").write_bytes(_book({"A1": "Account", "B1": "Jan", "C1": "Feb", "A2": "Cash", "B2": 5, "C2": 6,
                                        "A3": "Bank", "B3": 7, "C3": 8, "A4": "Total", "B4": "=SUM(B2:B3)",
                                        "C4": "=SUM(C2:C3)"}, {"B4": "12", "C4": "14"}))
    bp = d / "bp.ixl"
    reg = api.learn(d / "ref.xlsx", out=bp).blueprint.regions[0]
    return bp, reg.id, [f.id for f in reg.fields if f.role == "input"]


def test_one_source_column_cannot_feed_two_fields_of_a_region(tmp_path):
    bp, rid, (jan, feb) = _two_input_fields(tmp_path)
    with pytest.raises(InvalidInputError, match="feeds one field"):
        api.amend(bp, {"field_bindings": {rid: {jan: "Amount", feb: "Amount"}}})
    api.amend(bp, {"field_bindings": {rid: {jan: "Amount"}}})
    h = _sha(bp)
    with pytest.raises(InvalidInputError, match="feeds one field"):        # also across two amendments
        api.amend(bp, {"field_bindings": {rid: {feb: "Amount"}}})
    assert _sha(bp) == h


def test_a_bound_column_cannot_also_be_ignored(tmp_path):
    bp, rid, (jan, _feb) = _two_input_fields(tmp_path)
    for ign in ({"*": ["Amount"]}, {"tb": ["Amount"]}):
        with pytest.raises(InvalidInputError, match="also in ignore_columns"):
            api.amend(bp, {"field_bindings": {rid: {jan: "Amount"}}, "ignore_columns": ign})
    api.amend(bp, {"field_bindings": {rid: {jan: "Amount"}}, "table_bindings": {rid: "tb"},
                   "ignore_columns": {"budget": ["Amount"]}})              # another table's column: no conflict
    with pytest.raises(InvalidInputError, match="also in ignore_columns"):
        api.amend(bp, {"ignore_columns": {"tb": ["Amount"]}})


def test_a_key_cannot_be_both_aliased_and_ignored(tmp_path):
    bp, _rid, _f = _two_input_fields(tmp_path)
    with pytest.raises(InvalidInputError, match="also in ignore_keys"):
        api.amend(bp, {"aliases": {"*": {"Office Rent": "Rent"}}, "ignore_keys": ["office rent"]})


def test_a_misspelt_region_or_field_in_any_rule_is_refused(tmp_path):
    bp, rid, (jan, _feb) = _two_input_fields(tmp_path)
    h = _sha(bp)
    for rules in ({"table_bindings": {"nope": "tb"}}, {"key_fields": {"nope": ["key"]}},
                  {"key_fields": {rid: ["kee"]}}, {"field_bindings": {"nope": {jan: "A"}}},
                  {"field_bindings": {rid: {jan + "x": "A"}}}, {"historical": {f"{rid}:nope": {"policy": "retain"}}},
                  {"historical": {f"{rid}:{jan}": {"policy": "retain"}}},          # not a historical field
                  {"role_overrides": {"S!Z99": "assumption"}}):
        with pytest.raises(InvalidInputError):
            api.amend(bp, rules)
    assert _sha(bp) == h
    api.amend(bp, {"key_fields": {rid: ["key"]}, "field_bindings": {rid: {jan: "A"}}, "table_bindings": {rid: "tb"}})


def test_ui_refuses_a_malformed_request_with_400_and_plans_with_history(tmp_path, monkeypatch):
    import urllib.error
    import urllib.request
    monkeypatch.setattr(tempfile, "tempdir", str(tmp_path))
    monkeypatch.setattr(server._State, "workspace", None)
    httpd = server.serve(port=0, open_browser=False, block=False)
    ws, port = server._State.workspace, httpd.server_address[1]
    threading.Thread(target=httpd.serve_forever, daemon=True).start()

    def post(path, body: bytes):
        try:
            r = urllib.request.urlopen(urllib.request.Request(f"http://127.0.0.1:{port}{path}", data=body,
                                                              method="POST"))
            return r.status, json.loads(r.read())
        except urllib.error.HTTPError as exc:
            return exc.code, json.loads(exc.read())
    try:
        for path, body in (("/api/learn", b"{not json"), ("/api/learn", b"[1]"), ("/api/learn", b"{}"),
                           ("/api/plan", b'{"blueprint": "bp.ixl"}'), ("/api/plan", b'{"blueprint": "bp.ixl", "data": "x"}'),
                           ("/api/recreate", b"{}")):
            code, j = post(path, body)
            assert code == 400 and j["error"]["error"] == "invalid_input", (path, body, code, j)
        assert not (ws / "jobs").exists()                    # no job directory for a refused request
        _tb_inputs(ws)
        api.learn(ws / "ref.xlsx", out=ws / "bp.ixl")
        code, j = post("/api/plan", json.dumps({"blueprint": "bp.ixl", "data": ["tb.csv"], "period": "2026",
                                                "history": {"2025": ["tb.csv"]}}).encode())
        assert code == 200 and "error" not in j
        roles = [i["role"] for i in json.loads((ws / j["plan"]).read_text())["inputs"]]
        assert any(r.startswith("history") for r in roles)
    finally:
        httpd.shutdown()
        httpd.server_close()


def test_amend_accepts_and_merges_an_empty_region_approval_and_refuses_a_bad_value(tmp_path):
    bp, rid, _f = _two_input_fields(tmp_path)
    for bad in ({"region_policies": {rid: {"empty": "yes"}}}, {"region_policies": {"nope": {"empty": "allowed"}}}):
        with pytest.raises(InvalidInputError):
            api.amend(bp, bad)
    api.amend(bp, {"region_policies": {rid: {"empty": "allowed"}}})
    b = api.amend(bp, {"region_policies": {rid: {"duplicates": "sum"}}})          # merged, not replaced
    assert b.blueprint.rules.region_policies[rid] == {"empty": "allowed", "duplicates": "sum"}


def test_amend_accepts_a_date_order_of_dmy_or_mdy_only(tmp_path):
    bp, rid, _f = _two_input_fields(tmp_path)
    for bad in ("ymd", "DMY", 1):
        with pytest.raises(InvalidInputError, match="date_order"):
            api.amend(bp, {"region_policies": {rid: {"date_order": bad}}})
    for ok in ("dmy", "mdy"):
        b = api.amend(bp, {"region_policies": {rid: {"date_order": ok}}})
        assert b.blueprint.rules.region_policies[rid]["date_order"] == ok
