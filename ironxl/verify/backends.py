"""Independent calculation backends for numerical verification.

IronXL's writer refreshes cached values with its built-in evaluator. Checking those caches with the *same*
evaluator would only prove self-consistency, so numerical verification requires at least one engine that
shares no code with the writer:

* ``formulas``    - the open-source ``formulas`` package (pure Python Excel engine, different authors).
* ``libreoffice`` - LibreOffice Calc, headless: the file is recalculated with the user profile forced to
                    "always recalculate" OOXML on load, saved, and its cached results are read back.

Microsoft Excel itself is not driven (no automation on this platform without Excel installed); the
capability matrix states this. Each backend returns values for every formula cell it evaluated; a backend
that is missing, times out or cannot evaluate a cell leaves those cells *unverified*, never verified.
"""
from __future__ import annotations

import datetime as dt
import os
import shutil
import subprocess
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
    return out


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


def run(name: str, path: str | Path, sheet_names: list[str], model=None, cyclic=frozenset()) -> BackendResult:
    if name == "formulas":
        if model is not None:
            keys = [(s, r, c) for s, r, c, _ci in model.formula_cells()]
            if len(keys) > WORKBOOK_MODE_MAX:
                return run_formulas_local(model, keys, cyclic)
        return run_formulas(path, sheet_names)
    if name == "libreoffice":
        return run_libreoffice(path)
    return BackendResult(name, False, failed="unknown backend")


__all__ = ["available", "run", "BackendResult", "is_error", "ERRORS", "soffice_path"]
