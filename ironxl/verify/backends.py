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
          "#CALC!")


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


def available() -> list[str]:
    out = []
    try:
        with _FORMULAS_LOCK:
            import formulas  # noqa: F401
        out.append("formulas")
    except Exception:
        pass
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
    "xl/model/": "a data model", "customXml/": None,
}
_EXCEL_REFUSED_FUNCS = re.compile(
    r"(?<![A-Za-z0-9_])(?:_xlfn\.|_xlws\.)*(WEBSERVICE|RTD|CALL|REGISTER(?:\.ID)?|IMAGE|STOCKHISTORY|TRANSLATE|"
    r"DETECTLANGUAGE|PY|COPILOT|CUBE[A-Z]*)\s*\(", re.I)


def excel_refusal(path: str | Path, model) -> str | None:
    """Why this workbook must not be given to Excel, or None."""
    import zipfile
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
    for prefix, what in _EXCEL_REFUSED_PARTS.items():
        if what and any(n == prefix or n.startswith(prefix) for n in names):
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
    with tempfile.TemporaryDirectory(prefix="ironxl-xl-", ignore_cleanup_errors=True) as tmp:
        src = Path(tmp) / ("w" + Path(path).suffix.lower())     # a private copy; the output is never opened
        shutil.copyfile(path, src)
        pid_file = Path(tmp) / "excel.pid"
        req = json.dumps({"path": str(src), "cells": cells, "pid_file": str(pid_file), "arrays": arrays or {}})
        proc = subprocess.Popen([sys.executable, *EXCEL_WORKER], stdin=subprocess.PIPE,
                                stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env, cwd=root)
        try:
            out, err = proc.communicate(req.encode("utf-8"), timeout=timeout)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.communicate()
            _end_excel(pid_file, grace=0)      # hung: end the instance this run started, now
            res.failed = f"Excel did not finish within {timeout:.0f} s"
            return res
        _end_excel(pid_file)       # Quit() was asked for; ended only if it has not exited within 30 s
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


def _end_excel(pid_file: Path, grace: float = 30.0) -> None:
    """End the Excel instance this run started if it has not exited within ``grace`` seconds.

    Its handle is opened now (so its process id cannot be reused meanwhile); the wait happens on a
    non-daemon thread, so callers do not pay for Excel's shutdown and the interpreter still waits for it.
    """
    try:
        pid = int(pid_file.read_text(encoding="utf-8").strip())
    except (OSError, ValueError):
        return
    try:
        import win32api
        import win32con
        h = win32api.OpenProcess(win32con.PROCESS_TERMINATE | win32con.PROCESS_QUERY_INFORMATION |
                                 win32con.SYNCHRONIZE, False, pid)
    except Exception:
        return                      # already gone
    if grace <= 0:
        _reap(h, 0)
    else:
        import threading
        threading.Thread(target=_reap, args=(h, grace), name="ironxl-excel-reaper", daemon=False).start()


def _reap(h, grace: float) -> None:
    try:
        import win32api
        import win32event
        import win32process
        try:
            win32event.WaitForSingleObject(h, int(grace * 1000))
            if win32process.GetExitCodeProcess(h) == 259:          # STILL_ACTIVE
                exe = win32process.GetModuleFileNameEx(h, 0)
                if exe.lower().endswith("excel.exe"):                # never anything else
                    win32api.TerminateProcess(h, 1)
        finally:
            win32api.CloseHandle(h)
    except Exception:
        pass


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


def run_formulas(path: str | Path, sheet_names: list[str], timeout_cells: int = 250_000) -> BackendResult:
    import time
    t0 = time.time()
    res = BackendResult("formulas", True)
    import zipfile
    with zipfile.ZipFile(path) as z:
        if any(n.startswith("xl/externalLinks/") for n in z.namelist()):
            # the engine would try to open the linked workbooks from disk: never follow them
            res.failed = "workbook has external links; not evaluated (IronXL never opens linked files)"
            return res
    os.environ.setdefault("TQDM_DISABLE", "1")
    with _FORMULAS_LOCK:
        try:
            import formulas
        except Exception as exc:
            return BackendResult("formulas", False, failed=f"not installed: {exc}")
        try:
            model = formulas.ExcelModel().loads(str(path)).finish()
            sol = model.calculate()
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
    res.seconds = time.time() - t0
    return res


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
            proc = subprocess.run(cmd, capture_output=True, timeout=timeout, check=False)
        except (OSError, subprocess.TimeoutExpired) as exc:
            res.failed = f"{type(exc).__name__}: {exc}"
            return res
        produced = outdir / src.name
        if not produced.exists():
            res.failed = f"conversion produced no file (exit {proc.returncode}): {proc.stderr.decode(errors='replace')[:300]}"
            return res
        import openpyxl
        wb_f = openpyxl.load_workbook(produced, data_only=False)
        wb_v = openpyxl.load_workbook(produced, data_only=True)
        for ws in wb_f.worksheets:
            wv = wb_v[ws.title]
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        res.values[(ws.title, c.row, c.column)] = _norm(wv.cell(c.row, c.column).value)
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
    if isinstance(v, dt.datetime):
        return v
    return v


def run_formulas_local(model, keys, cyclic=frozenset()) -> BackendResult:
    res = BackendResult("formulas", True)
    try:
        with _FORMULAS_LOCK:
            os.environ.setdefault("TQDM_DISABLE", "1")
            import formulas  # noqa: F401
    except Exception as exc:
        return BackendResult("formulas", False, failed=f"not installed: {exc}")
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
    try:
        with _FORMULAS_LOCK:
            os.environ.setdefault("TQDM_DISABLE", "1")
            import formulas  # noqa: F401
    except Exception as exc:
        return BackendResult("formulas", False, failed=f"not installed: {exc}")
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
        return run_formulas(path, sheet_names)
    if name == "libreoffice":
        return run_libreoffice(path)
    if name == "excel":
        if model is None:
            from ..adapters.package import SafePackage
            from ..inventory.cells import load_model
            model = load_model(SafePackage(Path(path).read_bytes(), name=Path(path).name))
        return run_excel(path, model)
    return BackendResult(name, False, failed="unknown backend")


__all__ = ["available", "run", "run_formulas_arrays", "BackendResult", "is_error", "ERRORS", "soffice_path", "excel_path", "excel_enabled", "excel_compute"]
