"""Synthetic workbook generator + latency harness.

Builds a ledger-style workbook with N accounts across K sheets (records region, linked mirror
statement, totals), then times learn / plan / recreate / verify on a dataset that renames, adds and
drops accounts. Prints a markdown table; numbers are measurements on the machine that ran them,
not claims.

    python benchmarks/bench.py --rows 1000 5000 20000
    python benchmarks/bench.py --cells 1000000        # ~5 workbook cells per account

``recreate`` includes the full independent verification (recreate never publishes unverified output);
the ``verify`` column is a second, standalone verification of the published file.
"""
from __future__ import annotations

import argparse
import csv
import os
import platform
import random
import sys
import tempfile
import time
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import ironxl  # noqa: E402


def make_workbook(path: Path, n: int, seed: int = 7) -> list[tuple[str, str, float]]:
    rnd = random.Random(seed)
    groups = ["Revenue", "COGS", "Expense"]
    rows = [(f"Account {i:06d}", groups[i % 3], round(rnd.uniform(100, 100000), 2)) for i in range(n)]
    wb = Workbook()
    ws = wb.active
    ws.title = "Ledger"
    ws.append(["Account", "Type", "Balance"])
    for r in rows:
        ws.append(list(r))
    ws.cell(n + 2, 1, "Total")
    ws.cell(n + 2, 3, f"=SUM(C2:C{n + 1})")
    st = wb.create_sheet("Statement")
    st.append(["Line", "Amount"])
    for i in range(n):
        st.cell(i + 2, 1, rows[i][0])
        st.cell(i + 2, 2, f"=Ledger!C{i + 2}")
    st.cell(n + 2, 1, "Total")
    st.cell(n + 2, 2, f"=SUM(B2:B{n + 1})")
    wb.save(path)
    return rows


def peak_rss_mb() -> float:
    """Peak resident memory of this process (MiB), without third-party packages."""
    if sys.platform == "win32":
        import ctypes
        from ctypes import wintypes

        class PMC(ctypes.Structure):
            _fields_ = [("cb", wintypes.DWORD), ("PageFaultCount", wintypes.DWORD),
                        ("PeakWorkingSetSize", ctypes.c_size_t), ("WorkingSetSize", ctypes.c_size_t),
                        ("QuotaPeakPagedPoolUsage", ctypes.c_size_t), ("QuotaPagedPoolUsage", ctypes.c_size_t),
                        ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t), ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
                        ("PagefileUsage", ctypes.c_size_t), ("PeakPagefileUsage", ctypes.c_size_t)]
        pmc = PMC()
        pmc.cb = ctypes.sizeof(PMC)
        k32, psapi = ctypes.windll.kernel32, ctypes.windll.psapi
        k32.GetCurrentProcess.restype = wintypes.HANDLE
        psapi.GetProcessMemoryInfo.argtypes = [wintypes.HANDLE, ctypes.POINTER(PMC), wintypes.DWORD]
        if not psapi.GetProcessMemoryInfo(k32.GetCurrentProcess(), ctypes.byref(pmc), pmc.cb):
            return float("nan")
        return pmc.PeakWorkingSetSize / 2**20
    import resource
    r = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    return r / 2**20 if sys.platform == "darwin" else r / 1024


def make_data(path: Path, rows, seed: int = 11) -> None:
    rnd = random.Random(seed)
    out = [[r[0], r[1], round(r[2] * rnd.uniform(0.9, 1.1), 2)] for r in rows]
    out.append(["Account NEW-1", "Expense", 1234.56])
    with open(path, "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["balance", "name", "type"])
        for r in out:
            w.writerow([r[2], r[0], r[1]])


def bench(n: int, tmp: Path) -> dict:
    ref, data = tmp / f"ref_{n}.xlsx", tmp / f"data_{n}.csv"
    rows = make_workbook(ref, n)
    make_data(data, rows)
    t = {}
    s = time.perf_counter()
    b = ironxl.learn(ref, out=tmp / f"b_{n}.ixl")
    t["learn"] = time.perf_counter() - s
    rid = b.blueprint.regions[0].id
    ironxl.amend(tmp / f"b_{n}.ixl", {"region_policies": {rid: {"expansion": "authorized"}}})
    s = time.perf_counter()
    p = ironxl.plan(tmp / f"b_{n}.ixl", [data])
    t["plan"] = time.perf_counter() - s
    s = time.perf_counter()
    res = ironxl.recreate(p, tmp / f"out_{n}.xlsx", allow_partial=True)
    t["recreate"] = time.perf_counter() - s
    s = time.perf_counter()
    rep = ironxl.verify(res)
    t["verify"] = time.perf_counter() - s
    t["cells"] = len(b.blueprint.cells)
    t["workbook_cells"] = 5 * n + 6
    t["status"] = rep.status
    t["peak_mb"] = peak_rss_mb()
    t["engines"] = ",".join(e["name"] for e in rep.calc.get("engines", []) if not e.get("failed")) or "none"
    return t


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--rows", type=int, nargs="+", default=[1000, 5000])
    ap.add_argument("--cells", type=int, nargs="+", help="target workbook cell counts (overrides --rows)")
    args = ap.parse_args()
    if args.cells:
        args.rows = [max(1, c // 5) for c in args.cells]
    with tempfile.TemporaryDirectory() as d:
        tmp = Path(d)
        print(f"machine: {platform.processor() or platform.machine()} | cpus {os.cpu_count()} | "
              f"python {platform.python_version()} | {platform.system()}")
        print("| accounts | workbook cells | learn s | plan s | recreate+verify s | re-verify s | peak MiB | status | engine |")
        print("|---:|---:|---:|---:|---:|---:|---:|---|---|")
        for n in args.rows:
            t = bench(n, tmp)
            print(f"| {n:,} | {t['workbook_cells']:,} | {t['learn']:.2f} | {t['plan']:.2f} | {t['recreate']:.2f} | "
                  f"{t['verify']:.2f} | {t['peak_mb']:,.0f} | {t['status']} | {t['engines']} |", flush=True)


if __name__ == "__main__":
    main()
