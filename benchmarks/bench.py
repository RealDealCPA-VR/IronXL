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


from ironxl.runtime.resources import peak_rss_mb  # noqa: E402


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
    t["cells"] = len(b.blueprint.cells)
    del b       # each phase loads what it needs, as separate CLI commands would; do not hold the learned blueprint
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
    workers = max([e.get("worker_peak_mb", 0.0) for r in (res.report, rep) for e in r.calc.get("engines", [])]
                  or [0.0])
    t["workbook_cells"] = 5 * n + 6
    t["status"] = rep.status
    t["peak_mb"] = peak_rss_mb()
    t["worker_mb"] = workers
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
        print("| accounts | workbook cells | learn s | plan s | recreate+verify s | re-verify s | total s | "
              "peak MiB (main + engine workers) | status | engine |")
        print("|---:|---:|---:|---:|---:|---:|---:|---:|---|---|")
        for n in args.rows:
            t = bench(n, tmp)
            print(f"| {n:,} | {t['workbook_cells']:,} | {t['learn']:.2f} | {t['plan']:.2f} | {t['recreate']:.2f} | "
                  f"{t['verify']:.2f} | {t['learn'] + t['plan'] + t['recreate']:.1f} | "
                  f"{t['peak_mb']:,.0f} + {t['worker_mb']:,.0f} | {t['status']} | {t['engines']} |", flush=True)


if __name__ == "__main__":
    main()
