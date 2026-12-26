"""Microsoft Excel calculation worker (Windows, desktop Excel, COM automation).

Run by ``backends.run_excel`` as ``python -m ironxl.verify.excel_worker``; never imported by the parent for
automation. Reads one JSON request on stdin, writes one JSON reply on stdout:

    request: {"path": <private copy of the workbook>, "cells": {sheet: [[row, col], ...]}, "pid_file": <path>,
              "arrays": {sheet: [[row, col], ...]}}                    (array formula anchors; optional)
    reply:   {"values": {sheet: [[row, col, value], ...]}, "excel_version": "...", "excel_peak_mb": <float>,
              "arrays": {sheet: [[row, col, kind, rows, cols, [[value, ...], ...]], ...]}}
             or {"error": "...", "open_failed": true}         (Excel refused to open the file)
             or {"error": "..."}

For an array anchor, ``kind`` is "spill" (a dynamic array and the range it spilled to), "array" (a legacy
array formula and its fixed range) or "single" (a dynamic array whose result is one value, or whose spill is
blocked: its value is then #SPILL!).

Excel is started as a separate, hidden instance (never the user's running Excel), with macros forced off,
events and alerts off, and links never updated. The workbook is opened read-only, fully recalculated
(``CalculateFullRebuild``) and closed without saving. The Excel process id is written to ``pid_file`` as soon
as it is known, so the parent can end exactly that process if anything hangs.
"""
from __future__ import annotations

import json
import sys

# Excel error values arrive over COM as VT_ERROR, which pywin32 returns as a Python int (0x800A0000 | code);
# cell numbers always arrive as float (VT_R8), so an int is never a number.
_XL_ERRORS = {2000: "#NULL!", 2007: "#DIV/0!", 2015: "#VALUE!", 2023: "#REF!", 2029: "#NAME?", 2036: "#NUM!",
              2042: "#N/A", 2043: "#GETTING_DATA", 2045: "#SPILL!", 2046: "#CONNECT!", 2047: "#BLOCKED!",
              2048: "#UNKNOWN!", 2049: "#FIELD!", 2050: "#CALC!"}

_MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
_BLOCK_CELLS = 250_000          # cells per bulk read
_MAX_ARRAY_CELLS = 2_000_000    # result cells read back per array formula (a larger one is reported, not read)


def _value(v):
    if isinstance(v, bool) or v is None or isinstance(v, (float, str)):
        return v
    if isinstance(v, int):
        return {"error": _XL_ERRORS.get(v & 0xFFFF, f"#ERR{v & 0xFFFF}")}
    return {"unsupported": type(v).__name__}


def _read(ws, keys: list[list[int]]) -> list[list]:
    """Values of the requested cells, read in rectangular blocks with Range.Value2."""
    want: dict[int, list[int]] = {}
    for r, c in keys:
        want.setdefault(r, []).append(c)
    rows = sorted(want)
    c1 = min(c for cs in want.values() for c in cs)
    c2 = max(c for cs in want.values() for c in cs)
    ncols = c2 - c1 + 1
    step = max(1, _BLOCK_CELLS // ncols)
    out = []
    i = 0
    while i < len(rows):
        r1 = rows[i]
        r2 = r1 + step - 1
        j = i
        while j < len(rows) and rows[j] <= r2:
            j += 1
        r2 = rows[j - 1]
        block = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2)).Value2
        if not isinstance(block, tuple):                   # a single cell comes back as a scalar
            block = ((block,),)
        for r in rows[i:j]:
            line = block[r - r1]
            for c in want[r]:
                out.append([r, c, _value(line[c - c1])])
        i = j
    return out


def _array(ws, r: int, c: int) -> list:
    """[row, col, kind, rows, cols, values] for the array formula anchored at (r, c)."""
    cell = ws.Cells(r, c)
    kind, rng = "single", cell
    try:
        if cell.HasSpill:                       # Excel 365: the range a dynamic array spilled to
            kind, rng = "spill", cell.SpillingToRange
    except Exception:                           # older Excel has no dynamic arrays
        pass
    if kind == "single" and cell.HasArray:
        kind, rng = "array", cell.CurrentArray
    if rng.Row != r or rng.Column != c:         # not this formula's own range
        return [r, c, "foreign", 0, 0, []]
    rows, cols = int(rng.Rows.Count), int(rng.Columns.Count)
    if rows * cols > _MAX_ARRAY_CELLS:
        return [r, c, "too_large", rows, cols, []]
    block = rng.Value2
    if not isinstance(block, tuple):
        block = ((block,),)
    return [r, c, kind, rows, cols, [[_value(v) for v in line] for line in block]]


def _peak_mb(pid) -> float:
    try:
        import win32api
        import win32con
        import win32process
        h = win32api.OpenProcess(win32con.PROCESS_QUERY_INFORMATION | win32con.PROCESS_VM_READ, False, pid)
        try:
            return round(win32process.GetProcessMemoryInfo(h)["PeakWorkingSetSize"] / 2**20, 1)
        finally:
            win32api.CloseHandle(h)
    except Exception:
        return 0.0


def main() -> int:
    req = json.loads(sys.stdin.read())
    import pythoncom
    import win32com.client
    import win32process

    pythoncom.CoInitialize()
    xl = wb = None
    pid = None
    try:
        xl = win32com.client.DispatchEx("Excel.Application")     # a new instance, never the user's
        try:
            pid = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
            with open(req["pid_file"], "w", encoding="utf-8") as fh:
                fh.write(str(pid))
        except Exception:
            pass
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.ScreenUpdating = False
        xl.EnableEvents = False
        xl.AskToUpdateLinks = False
        xl.AutomationSecurity = _MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        for attempt in (1, 2):         # a damaged file fails both times; a transient refusal does not
            try:
                wb = xl.Workbooks.Open(req["path"], UpdateLinks=0, ReadOnly=True, IgnoreReadOnlyRecommended=True,
                                       Notify=False, AddToMru=False)
                break
            except Exception as exc:
                if attempt == 2:
                    sys.stdout.write(json.dumps({"error": f"Excel could not open the file: {exc}"[:500],
                                                 "open_failed": True}))
                    return 0
        xl.CalculateFullRebuild()
        values = {}
        names = {str(ws.Name): ws for ws in wb.Worksheets}
        for sheet, keys in req["cells"].items():
            ws = names.get(sheet)
            if ws is None:
                continue
            values[sheet] = _read(ws, keys)
        arrays = {}
        for sheet, keys in (req.get("arrays") or {}).items():
            ws = names.get(sheet)
            if ws is not None:
                arrays[sheet] = [_array(ws, r, c) for r, c in keys]
        reply = {"values": values, "arrays": arrays, "excel_version": str(xl.Version),
                 "excel_peak_mb": _peak_mb(pid)}
    except Exception as exc:          # nothing is verified by a run that did not complete
        reply = {"error": f"{type(exc).__name__}: {exc}"[:500]}
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if xl is not None:
                xl.Quit()
        except Exception:
            pass
        wb = xl = None
        pythoncom.CoUninitialize()
    sys.stdout.write(json.dumps(reply))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
