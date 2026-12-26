"""Independent calculation backends for numerical verification.

IronXL's writer refreshes cached values with its built-in evaluator. Checking those caches with the *same*
evaluator would only prove self-consistency, so numerical verification requires at least one engine that
shares no code with the writer:

* ``formulas``    - the open-source ``formulas`` package (pure Python Excel engine, different authors).
* ``libreoffice`` - LibreOffice Calc, headless: the file is recalculated with the user profile forced to
                    "always recalculate" OOXML on load, saved, and its cached results are read back.

* ``excel``       - Microsoft Excel (Windows desktop, COM automation), used wherever it is installed unless
                    IRONXL_EXCEL=0: a separate hidden instance in a
                    worker process opens a private read-only copy with macros forced off and links never
                    updated, recalculates it fully and reads the results back. Workbooks that could make Excel
                    reach the network or run code are refused before Excel sees them.

Each backend returns values for every formula cell it evaluated; a backend that is missing, times out or
cannot evaluate a cell leaves those cells *unverified*, never verified.
"""
from __future__ import annotations

import datetime as dt
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
from dataclasses import dataclass, field
from pathlib import Path

# the formulas package (and schedula underneath) is neither import- nor evaluation-thread-safe: concurrent
# first imports leave a partially initialised module. All use of it is serialised.
_FORMULAS_LOCK = threading.Lock()

ERRORS = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!",
          "#CALC!", "#CONNECT!", "#BLOCKED!", "#UNKNOWN!", "#FIELD!", "#BUSY!")


@dataclass
class BackendResult:
    name: str
    available: bool
    values: dict = field(default_factory=dict)      # (sheet, row, col) -> value | ("#ERR",)
    failed: str = ""
    seconds: float = 0.0
    mode: str = "whole workbook"
    worker_peak_mb: float = 0.0                     # summed peak memory of engine worker processes
    uncovered: dict = field(default_factory=dict)   # (sheet, row, col) -> why the engine did not cover it
    open_failed: bool = False                       # Excel itself refused to open the file
    # array formula anchor (sheet, row, col) -> (kind, rows, cols, values as rows of cells): the whole result
    # of the formula, with the size the engine itself gave it ("spill" / "array" / "single" as Excel reports)
    arrays: dict = field(default_factory=dict)


# Above this many formulas the formulas engine is run in local-consistency mode (engine_local.py): a
# whole-workbook graph costs ~40 KB and 0.75 ms per formula and would not fit a million-cell workbook.
WORKBOOK_MODE_MAX = 20_000


def is_error(v) -> bool:
    return isinstance(v, str) and v.upper() in ERRORS


def _formulas_missing() -> str | None:
    """Why the ``formulas`` package cannot be used, or None."""
    try:
        with _FORMULAS_LOCK:
            os.environ.setdefault("TQDM_DISABLE", "1")
            import formulas  # noqa: F401
    except Exception as exc:
        return f"not installed: {exc}"
    return None


def available() -> list[str]:
    out = [] if _formulas_missing() else ["formulas"]
    if soffice_path():
        out.append("libreoffice")
    if excel_enabled():
        out.append("excel")
    return out


def excel_enabled() -> bool:
    """Microsoft Excel takes part wherever it is installed, unless IRONXL_EXCEL=0."""
    return os.environ.get("IRONXL_EXCEL", "1") != "0" and excel_path() is not None


def excel_path() -> str | None:
    """Path of a desktop Excel registered for automation, when pywin32 is installed (Windows only)."""
    if sys.platform != "win32":
        return None
    try:
        import importlib.util
        if importlib.util.find_spec("win32com") is None:
            return None
        import winreg
        for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(root, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe") as k:
                    exe = winreg.QueryValue(k, None)
                if exe and Path(exe).exists():
                    with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID"):
                        return exe
            except OSError:
                continue
    except Exception:
        return None
    return None


# What could make Excel reach the network, refresh external data or run code: refused before Excel opens the
# file (the cells go to review). Parts by prefix, functions by name (with or without _xlfn./_xlws. prefixes).
_EXCEL_REFUSED_PARTS = {
    "xl/externalLinks/": "external links", "xl/connections.xml": "data connections",
    "xl/queryTables/": "query tables", "xl/richData/": "linked data types", "xl/vbaProject.bin": "VBA macros",
    "xl/macrosheets/": "Excel 4 macro sheets", "xl/activeX/": "ActiveX controls", "xl/embeddings/": "embedded objects",
    "xl/model/": "a data model",
}
_EXCEL_REFUSED_FUNCS = re.compile(
    r"(?<![A-Za-z0-9_])(?:_xlfn\.|_xlws\.)*(WEBSERVICE|RTD|CALL|REGISTER(?:\.ID)?|IMAGE|STOCKHISTORY|TRANSLATE|"
    r"DETECTLANGUAGE|PY|COPILOT|CUBE[A-Z]*)\s*\(", re.I)


def reaches_out(path: str | Path, macros: bool = False) -> str | None:
    """What could make an engine open another file or reach the network (with ``macros``: run code), found by
    relationship and content type, whatever the parts are called. None when nothing is found."""
    import zipfile
    from lxml import etree
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if not (n.endswith(".rels") or n == "[Content_Types].xml"):
                continue
            for el in etree.fromstring(z.read(n), etree.XMLParser(resolve_entities=False, no_network=True)):
                kind = (el.get("Type") or el.get("ContentType") or "").lower()
                if "externallink" in kind:
                    return "external links"
                if el.get("TargetMode") == "External" and not kind.endswith("/hyperlink"):
                    return f"an external target ({el.get('Target')})"
                if macros and ("vbaproject" in kind or "macroenabled" in kind):
                    return "VBA macros"
    return None


def excel_refusal(path: str | Path, model) -> str | None:
    """Why this workbook must not be given to Excel, or None."""
    import zipfile
    what = reaches_out(path, macros=True)
    if what:
        return f"workbook has {what}; not given to Excel (it could reach the network or run code)"
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
    for prefix, what in _EXCEL_REFUSED_PARTS.items():
        if any(n.startswith(prefix) for n in names):
            return f"workbook has {what}; not given to Excel (it could reach the network or run code)"
    for s, r, c, ci in model.formula_cells():
        m = _EXCEL_REFUSED_FUNCS.search(ci.formula or "")
        if m:
            return f"{s} row {r} col {c} uses {m.group(1).upper()}; not given to Excel (network or code)"
    return None


EXCEL_WORKER = ["-m", "ironxl.verify.excel_worker"]      # interpreter arguments that start the worker


def run_excel(path: str | Path, model, timeout: float | None = None) -> BackendResult:
    if not excel_path():
        return BackendResult("excel", False, failed="Microsoft Excel with pywin32 not found (Windows desktop only)")
    why = excel_refusal(path, model)
    if why:
        return BackendResult("excel", True, failed=why)
    cells: dict[str, list] = {}
    arrays: dict[str, list] = {}
    for s, r, c, ci in model.formula_cells():
        cells.setdefault(s, []).append([r, c])
        if ci.formula_type == "array":
            arrays.setdefault(s, []).append([r, c])
    return excel_compute(path, cells, timeout, arrays=arrays)


def excel_compute(path: str | Path, cells: dict[str, list], timeout: float | None = None,
                  arrays: dict[str, list] | None = None) -> BackendResult:
    """Recalculate a private copy of ``path`` in a new hidden Excel and return the requested cells' values,
    and for the requested array formula anchors (``arrays``) their whole result and the range it occupies.

    The caller has already refused workbooks that could reach the network or run code (``excel_refusal``)."""
    import json
    import time
    t0 = time.time()
    res = BackendResult("excel", True)
    if timeout is None:
        timeout = float(os.environ.get("IRONXL_EXCEL_TIMEOUT", 120 + sum(map(len, cells.values())) / 500))
    root = str(Path(__file__).resolve().parents[2])
    env = dict(os.environ, PYTHONPATH=os.pathsep.join([root] + [p for p in [os.environ.get("PYTHONPATH")] if p]))
    # a private copy of the confidential workbook; it is removed once the Excel instance has let go of it
    tmp = Path(tempfile.mkdtemp(prefix="ironxl-xl-"))
    pid_file = tmp / "excel.pid"
    try:
        src = tmp / ("w" + Path(path).suffix.lower())          # the output itself is never opened
        shutil.copyfile(path, src)
        req = json.dumps({"path": str(src), "cells": cells, "pid_file": str(pid_file), "arrays": arrays or {}})
        proc = subprocess.Popen([sys.executable, *EXCEL_WORKER], stdin=subprocess.PIPE,
                                stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env, cwd=root)
        try:
            out, err = proc.communicate(req.encode("utf-8"), timeout=timeout)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.communicate()
            _end_excel(pid_file, tmp, grace=0)      # hung: end the instance this run started, now
            res.failed = f"Excel did not finish within {timeout:.0f} s"
            return res
    except BaseException:
        _end_excel(pid_file, tmp, grace=0)
        raise
    _end_excel(pid_file, tmp)       # Quit() was asked for; ended only if it has not exited within 30 s
    try:
        reply = json.loads(out.decode("utf-8"))
    except ValueError:          # empty or garbled: the worker died or something else wrote to its output
        reply = {"error": f"no reply from the Excel worker (exit {proc.returncode}): "
                          f"{err.decode(errors='replace')[-300:]}"}
    if "error" in reply or "values" not in reply:
        res.failed = reply.get("error", "no values returned")
        res.open_failed = bool(reply.get("open_failed"))
        return res
    res.mode = f"Microsoft Excel {reply.get('excel_version', '?')}, full recalculation"
    res.worker_peak_mb = float(reply.get("excel_peak_mb") or 0.0)
    for sheet, triples in reply["values"].items():
        for r, c, v in triples:
            if isinstance(v, dict):
                if "error" in v:
                    res.values[(sheet, r, c)] = v["error"]
                else:
                    res.uncovered[(sheet, r, c)] = f"Excel returned an unsupported value type {v}"
            else:
                res.values[(sheet, r, c)] = v
    for sheet, items in (reply.get("arrays") or {}).items():
        for r, c, kind, rows, cols, block in items:
            if kind in ("foreign", "too_large"):
                res.uncovered[(sheet, r, c)] = (f"array result of {rows} x {cols} cells is too large to read back"
                                                if kind == "too_large" else "not the anchor of its array range")
                continue
            vals = [[(v["error"] if "error" in v else _UNSUPPORTED) if isinstance(v, dict) else v for v in line]
                    for line in block]
            if any(v is _UNSUPPORTED for line in vals for v in line):
                res.uncovered[(sheet, r, c)] = "Excel returned an unsupported value type in the array result"
                continue
            res.arrays[(sheet, r, c)] = (kind, rows, cols, vals)
    res.seconds = time.time() - t0
    return res


_UNSUPPORTED = object()


def _end_excel(pid_file: Path, tmp: Path, grace: float = 30.0) -> None:
    """End the Excel instance this run started if it has not exited within ``grace`` seconds, then remove its
    private directory ``tmp`` (Excel may hold the copy open until it exits).

    Its handle is opened now (so its process id cannot be reused meanwhile); the wait happens on a
    non-daemon thread, so callers do not pay for Excel's shutdown and the interpreter still waits for it.
    """
    h = None
    try:
        pid = int(pid_file.read_text(encoding="utf-8").strip())
        import win32api
        import win32con
        h = win32api.OpenProcess(win32con.PROCESS_TERMINATE | win32con.PROCESS_QUERY_INFORMATION |
                                 win32con.SYNCHRONIZE, False, pid)
    except Exception:
        pass                        # never started, or already gone
    if grace <= 0 or h is None:
        _reap(h, 0, tmp)
    else:
        threading.Thread(target=_reap, args=(h, grace, tmp), name="ironxl-excel-reaper", daemon=False).start()


def _reap(h, grace: float, tmp: Path) -> None:
    try:
        if h is not None:
            import win32api
            import win32event
            import win32process
            try:
                win32event.WaitForSingleObject(h, int(grace * 1000))
                if win32process.GetExitCodeProcess(h) == 259:          # STILL_ACTIVE
                    exe = win32process.GetModuleFileNameEx(h, 0)
                    if exe.lower().endswith("excel.exe"):                # never anything else
                        win32api.TerminateProcess(h, 1)
                        win32event.WaitForSingleObject(h, 10_000)
            finally:
                win32api.CloseHandle(h)
    except Exception:
        pass
    finally:
        _rmtree(tmp)


def _rmtree(d: Path, tries: int = 50) -> None:
    """Remove a private directory; a file another process still holds open is retried for a while."""
    import time
    for _ in range(tries):
        shutil.rmtree(d, ignore_errors=True)
        if not d.exists():
            return
        time.sleep(0.2)


def soffice_path() -> str | None:
    env = os.environ.get("IRONXL_SOFFICE")
    if env and Path(env).exists():
        return env
    for cand in ("soffice", "libreoffice"):
        p = shutil.which(cand)
        if p:
            return p
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if Path(p).exists():
            return p
    return None


def _a1_to_rc(a1: str) -> tuple[int, int]:
    col = row = 0
    for ch in a1:
        if ch.isalpha():
            col = col * 26 + ord(ch.upper()) - 64
        elif ch.isdigit():
            row = row * 10 + int(ch)
    return row, col


def run_formulas(path: str | Path, sheet_names: list[str], model=None) -> BackendResult:
    import time
    t0 = time.time()
    res = BackendResult("formulas", True)
    what = reaches_out(path)
    if what:          # the engine would open the linked workbooks from disk or the network: never follow them
        res.failed = f"workbook has {what}; not evaluated (IronXL never opens linked files)"
        return res
    missing = _formulas_missing()
    if missing:
        return BackendResult("formulas", False, failed=missing)
    import formulas
    with _FORMULAS_LOCK, tempfile.TemporaryDirectory(prefix="ironxl-fx-") as tmp:
        try:
            book = _engine_copy(_unhide_names(path, Path(tmp)), Path(tmp))
            refused = engine_functions()
            engine = formulas.ExcelModel().loads(str(book)).finish()
            sol = engine.calculate()
            refused = DATEDIF_REFUSED[0] > refused
        except Exception as exc:     # the engine refused the workbook: nothing is verified by it
            res.failed = f"{type(exc).__name__}: {exc}"
            res.seconds = time.time() - t0
            return res
    upper = {s.upper(): s for s in sheet_names}
    for key, rng in sol.items():
        k = str(key)
        if "!" not in k or ":" in k.split("!", 1)[1]:
            continue
        book_sheet, cell = k.rsplit("!", 1)
        sheet_u = book_sheet.strip("'").split("]", 1)[-1]
        sheet = upper.get(sheet_u.upper())
        if sheet is None:
            continue
        try:
            v = rng.value[0][0] if hasattr(rng, "value") else rng
        except Exception:
            continue
        res.values[(sheet, *_a1_to_rc(cell))] = _norm(v)
    for k, why in _misread(model if model is not None else _load(path), refused).items():
        res.values.pop(k, None)
        res.uncovered[k] = why
    res.seconds = time.time() - t0
    return res


def _load(path):
    from ..adapters.package import SafePackage
    from ..inventory.cells import load_model
    return load_model(SafePackage(Path(path).read_bytes(), name=Path(path).name))


def _misread(model, datedif=False) -> dict:
    """Formula cells whose whole-workbook result from the ``formulas`` engine is not evidence: those reading a
    range it misreads (``engine_local.edge_ref``), directly or through defined names, every DATEDIF when one was
    refused (``datedif``), and everything computed from them."""
    from ..formulas.graph import DependencyGraph, analyse_formula
    from ..formulas.translate import names_in, references_in
    from .engine_local import EDGE, edge_ref

    def reads(text, sheet, seen, hit):
        if hit(text):
            return True
        for n in names_in(text):
            target = model.defined_name(n, sheet)
            if target and n.lower() not in seen:
                seen.add(n.lower())
                if reads(target.lstrip("="), sheet, seen, hit):
                    return True
        return False

    def edge(text):
        return any(edge_ref(ref) for ref in references_in(text))

    def refused(text):
        return datedif and "DATEDIF(" in text.upper()

    cells = list(model.formula_cells())
    seeds = {}
    for s, r, c, ci in cells:
        if reads(ci.formula or "", s, set(), edge):
            seeds[(s, r, c)] = EDGE
        elif reads(ci.formula or "", s, set(), refused):
            seeds[(s, r, c)] = "a DATEDIF case IronXL does not compute exactly"
    if not seeds:
        return {}
    g = DependencyGraph()
    for s, r, c, ci in cells:
        g.add(analyse_formula((s, r, c), ci.formula or "", model.defined_name))
    anchors = model.array_anchors()
    bad, frontier = set(seeds), set(seeds)
    while frontier:                 # an array's whole result is wrong, and so is everything reading any of it
        for s, r, c in [k for k in frontier if k in anchors]:
            r1, c1, r2, c2 = anchors[(s, r, c)][0]
            frontier |= {(s, rr, cc) for rr in range(r1, r2 + 1) for cc in range(c1, c2 + 1)}
        frontier |= g.downstream(frontier)
        frontier -= bad
        bad |= frontier
    return dict.fromkeys(bad - seeds.keys(), "computed from a cell the formulas engine misreads") | seeds


DATEDIF_REFUSED = [0]      # DATEDIF cases the engine met that IronXL cannot compute exactly (a running count)


def engine_functions() -> int:
    """Give the ``formulas`` engine Excel's DATEDIF (its own is wrong in MD, YD and for a lowercase "d").
    A case IronXL cannot compute exactly gives #VALUE! and is counted; returns the count before evaluating."""
    import math
    import formulas
    import numpy as np
    from formulas.functions import Error, wrap_ufunc
    from ..formulas.evaluator import NUM, Unverifiable
    from ..formulas.functions_ext import _EPOCH, datedif

    def excel_datedif(start, end, unit):
        try:
            if not all(isinstance(x, (int, float, np.integer, np.floating)) and not isinstance(x, (bool, np.bool_))
                       and 61 <= x < 2958466 for x in (start, end)):
                raise Unverifiable("DATEDIF date outside the serials checked")
            v = datedif(*(_EPOCH + dt.timedelta(days=math.floor(x)) for x in (start, end)), unit)
        except Unverifiable:
            DATEDIF_REFUSED[0] += 1
            return Error.errors["#VALUE!"]
        return Error.errors["#NUM!"] if v is NUM else v
    formulas.get_functions()["DATEDIF"] = wrap_ufunc(excel_datedif, input_parser=lambda *a: a)
    return DATEDIF_REFUSED[0]


def _unhide_names(path: str | Path, tmp: Path) -> Path:
    """The workbook as the engine should read it. The engine ignores hidden defined names, so formulas using
    one would evaluate to #REF!: those are given to it, unhidden, in a private copy (built-in ``_xl`` names
    stay hidden). The workbook itself is never changed."""
    import zipfile
    from lxml import etree
    part = "xl/workbook.xml"
    with zipfile.ZipFile(path) as z:
        if part not in z.namelist():
            return Path(path)
        root = etree.fromstring(z.read(part), etree.XMLParser(resolve_entities=False, no_network=True))
        hidden = [el for el in root.iter() if isinstance(el.tag, str) and el.tag.endswith("}definedName")
                  and el.get("hidden") is not None and not (el.get("name") or "").startswith("_xl")]
        if not hidden:
            return Path(path)
        for el in hidden:
            del el.attrib["hidden"]
        copy = tmp / ("w" + Path(path).suffix.lower())
        with zipfile.ZipFile(copy, "w", zipfile.ZIP_DEFLATED) as out:
            for info in z.infolist():
                out.writestr(info, etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                             if info.filename == part else z.read(info.filename))
    return copy


def _engine_copy(path: Path, tmp: Path) -> Path:
    """The workbook with each cell formula as the engine must read it (``engine_form``: structured references as
    the A1 ranges of the workbook's own tables, double negations nested), in a private copy. A structured
    reference that cannot be placed stays, and the engine refuses it; a double negation that cannot be nested
    fails the run (the engine would compute it wrongly)."""
    import zipfile
    from ..adapters.package import SafePackage, serialize_xml
    from ..formulas.engine_form import double_negation, engine_formula, table_from_xml
    from ..formulas.references import split_cell
    pkg = SafePackage(Path(path).read_bytes(), name=Path(path).name)
    sheets = [(sh["name"], sh["part"]) for sh in pkg.sheet_parts() if sh["part"] and pkg.has(sh["part"])]
    tables = {t.name.upper(): t for t in (table_from_xml(name, pkg.xml(rel["part"])) for name, part in sheets
                                          for rel in pkg.rels(part) if rel["type"].endswith("/table")
                                          and rel["part"] and pkg.has(rel["part"]))}
    changed = {}
    for name, part in sheets:
        root, touched = pkg.xml(part), False
        for f in root.iter("{*}f"):
            if not f.text:
                continue
            at = f.getparent().get("r")
            row, col = split_cell(at) if at and f.get("t") != "shared" else (None, None)    # a shared formula: no one cell
            new = engine_formula(f.text, name, row, tables, col)
            if new is None and double_negation(f.text):
                raise ValueError(f"{name}!{at}: a double negation the engine would read wrongly")
            if new is not None and new != f.text:
                f.text, touched = new, True
        if touched:
            changed[part] = serialize_xml(root)
    if not changed:
        return Path(path)
    copy = tmp / ("e" + Path(path).suffix.lower())
    with zipfile.ZipFile(path) as z, zipfile.ZipFile(copy, "w", zipfile.ZIP_DEFLATED) as out:
        for info in z.infolist():
            out.writestr(info, changed.get(info.filename) or z.read(info.filename))
    return copy


_XCU = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema"
 xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""


def run_libreoffice(path: str | Path, timeout: int = 180) -> BackendResult:
    import time
    t0 = time.time()
    exe = soffice_path()
    if not exe:
        return BackendResult("libreoffice", False, failed="soffice not found (set IRONXL_SOFFICE)")
    res = BackendResult("libreoffice", True)
    what = reaches_out(path)
    if what:
        res.failed = f"workbook has {what}; not given to LibreOffice (IronXL never opens linked files)"
        return res
    with tempfile.TemporaryDirectory(prefix="ironxl-lo-") as tmp:
        prof = Path(tmp) / "profile"
        (prof / "user").mkdir(parents=True)
        (prof / "user" / "registrymodifications.xcu").write_text(_XCU, encoding="utf-8")
        src = Path(tmp) / "in" / Path(path).name
        src.parent.mkdir()
        shutil.copyfile(path, src)
        outdir = Path(tmp) / "out"
        outdir.mkdir()
        cmd = [exe, f"-env:UserInstallation={prof.resolve().as_uri()}", "--headless", "--norestore",
               "--nolockcheck", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(outdir), str(src)]
        try:
            proc = subprocess.Popen(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                    start_new_session=os.name != "nt")
        except OSError as exc:
            res.failed = f"{type(exc).__name__}: {exc}"
            return res
        try:
            _out, err = proc.communicate(timeout=timeout)
        except subprocess.TimeoutExpired:
            _kill_tree(proc)
            res.failed = f"LibreOffice did not finish within {timeout} s"
            return res
        produced = outdir / (src.stem + ".xlsx")
        if not produced.exists():
            res.failed = f"conversion produced no file (exit {proc.returncode}): {err.decode(errors='replace')[:300]}"
            return res
        import openpyxl
        from openpyxl.utils.datetime import to_excel
        wb_f = openpyxl.load_workbook(produced, data_only=False)
        wb_v = openpyxl.load_workbook(produced, data_only=True)
        for ws in wb_f.worksheets:
            wv = wb_v[ws.title]
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        v = wv.cell(c.row, c.column).value
                        if isinstance(v, (dt.datetime, dt.date, dt.time, dt.timedelta)):
                            v = to_excel(v, wb_v.epoch)    # date-formatted results: the serial number stored
                        res.values[(ws.title, c.row, c.column)] = _norm(v)
    res.seconds = time.time() - t0
    return res


def _norm(v):
    """Normalise backend values to python scalars; errors to their code string."""
    try:
        import numpy as np
        if isinstance(v, np.generic):
            v = v.item()
    except Exception:
        pass
    name = type(v).__name__
    if name == "XlError" or (isinstance(v, str) and v.upper() in ERRORS):
        return str(v).upper()
    if name in ("_Empty", "Empty", "EmptyType") or v is None:
        return None
    return v


def _kill_tree(proc: subprocess.Popen) -> None:
    """End a process and every process it started (soffice hands the work to a soffice.bin child)."""
    if os.name == "nt":
        subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)], capture_output=True, check=False)
    else:
        import signal
        try:
            os.killpg(proc.pid, signal.SIGKILL)
        except OSError:
            pass
    proc.kill()
    proc.communicate()


def run_formulas_local(model, keys, cyclic=frozenset()) -> BackendResult:
    res = BackendResult("formulas", True)
    missing = _formulas_missing()
    if missing:
        return BackendResult("formulas", False, failed=missing)
    from . import engine_local
    keys = list(keys)
    todo = [k for k in keys if k not in cyclic]
    try:
        stats: dict = {}
        values, uncovered, secs, mode = engine_local.run_local(model, todo, _FORMULAS_LOCK, stats)
        res.worker_peak_mb = stats.get("worker_peak_mb", 0.0)
    except Exception as exc:     # nothing is verified by an engine run that did not complete
        res.failed = f"{type(exc).__name__}: {exc}"
        return res
    for k in keys:
        if k in cyclic:
            uncovered[k] = "on a circular reference (local consistency proves nothing there)"
    res.values, res.uncovered, res.seconds, res.mode = values, uncovered, secs, mode
    return res


def run_formulas_arrays(model, anchors, cyclic=frozenset()) -> BackendResult:
    """Each array formula's whole result as the ``formulas`` engine computes it from its precedents' stored
    values, at the size of the engine's own result (its whole-workbook mode fits results into the stored range,
    so it cannot tell whether a spill has the right size)."""
    res = BackendResult("formulas", True, mode="array formulas: local consistency")
    missing = _formulas_missing()
    if missing:
        return BackendResult("formulas", False, failed=missing)
    from . import engine_local
    todo = [k for k in anchors if k not in cyclic]
    try:
        arrays, uncovered, res.seconds = engine_local.run_arrays(model, todo, _FORMULAS_LOCK)
    except Exception as exc:
        res.failed = f"{type(exc).__name__}: {exc}"
        return res
    for k in anchors:
        if k in cyclic:
            uncovered[k] = "on a circular reference"
    res.arrays = {k: ("computed", rows, cols, vals) for k, (rows, cols, vals) in arrays.items()}
    res.uncovered = uncovered
    return res


def run(name: str, path: str | Path, sheet_names: list[str], model=None, cyclic=frozenset()) -> BackendResult:
    if name == "formulas":
        if model is not None:
            keys = [(s, r, c) for s, r, c, _ci in model.formula_cells()]
            if len(keys) > WORKBOOK_MODE_MAX:
                return run_formulas_local(model, keys, cyclic)
        return run_formulas(path, sheet_names, model)
    if name == "libreoffice":
        return run_libreoffice(path)
    if name == "excel":
        return run_excel(path, model if model is not None else _load(path))
    return BackendResult(name, False, failed="unknown backend")


__all__ = ["available", "run", "run_formulas_arrays", "BackendResult", "is_error", "ERRORS", "soffice_path", "excel_path", "excel_enabled", "excel_compute"]
