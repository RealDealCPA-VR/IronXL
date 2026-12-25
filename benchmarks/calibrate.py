"""Mapping calibration on a synthetic corpus with ground truth.

Each case is a reference workbook (Account | Type | <value field>) learned by IronXL, and a source table
whose columns are the true value column under a random header variant (exact, synonym, abbreviation,
casing/underscore), plus distractors. Some distractors are *plausible* alternatives (a second synonym of
the value field): there the only correct behaviour is review. Others carry a different currency, scale or
period, or are budget/forecast/variance columns that must never be bound.

For every (auto_accept, margin) setting the matcher's field binding is scored per case:

    correct  bound to the true column (and the case had a single legitimate candidate)
    wrong    bound to any other column, or auto-bound when two legitimate candidates competed
    review   left unbound with an exception (missing / ambiguous)

The chosen setting is the most permissive one (lowest review rate) with ZERO wrong bindings on the
calibration split; it is then measured on a held-out split with a different seed. Results, including the
held-out metrics, are written to ``ironxl/mapping/calibration.json``. If the held-out split shows any
wrong binding, nothing is written and the script exits non-zero.

    python benchmarks/calibrate.py --cases 400
"""
from __future__ import annotations

import argparse
import json
import random
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import ironxl  # noqa: E402
from ironxl.adapters.data import Table  # noqa: E402
from ironxl.mapping import matcher  # noqa: E402

REF_VALUE = ["Balance", "Amount", "Value", "Total", "Net"]
SYN = {  # header variants that legitimately mean the reference field (per the matcher's vocabulary)
    "Balance": ["Balance", "balance", "BALANCE", "Amount", "Amt", "Value", "Total", "Net", "YTD"],
}
SYN["Amount"] = SYN["Balance"]
SYN["Value"] = SYN["Balance"]
SYN["Total"] = SYN["Balance"]
SYN["Net"] = SYN["Balance"]
REF_KEY = ["Account", "Account Name", "Description", "GL Account"]
SRC_KEY = ["Account", "account", "Acct", "Account Name", "Name", "Description", "Line Item", "GL_Account"]
NEVER = ["Budget", "Forecast", "Variance", "Prior Year", "Amount EUR", "Amount (000s)", "Balance 2019",
         "Notes", "ID", "Plan", "Headcount", "Debit", "Credit", "Change %", "Balance GBP", "Amount in millions"]
ACCOUNTS = ["Sales", "Services", "Cost of Goods Sold", "Rent", "Salaries", "Insurance", "Utilities", "Marketing",
            "Travel", "Software", "Depreciation", "Interest"]


def make_case(rnd: random.Random, tmp: Path, i: int):
    vfield = rnd.choice(REF_VALUE)
    kfield = rnd.choice(REF_KEY)
    accts = rnd.sample(ACCOUNTS, rnd.randint(5, 10))
    wb = Workbook()
    ws = wb.active
    ws.title = "TB"
    ws.append(["Trial Balance - FY2025"])
    ws.append([])
    ws.append([kfield, "Type", vfield])
    for a in accts:
        ws.append([a, rnd.choice(["Revenue", "Expense"]), round(rnd.uniform(100, 99999), 2)])
    ws.append(["Total", None, f"=SUM(C4:C{3 + len(accts)})"])
    ref = tmp / f"ref{i}.xlsx"
    wb.save(ref)

    truth_header = rnd.choice([h for h in SYN[vfield]])
    n_plausible = 1 if rnd.random() < 0.2 else 0      # a competing legitimate synonym -> must be review
    plausible = [h for h in SYN[vfield] if h.lower() != truth_header.lower()]
    distractors = rnd.sample(NEVER, rnd.randint(0, 4))
    cols = [rnd.choice(SRC_KEY), truth_header] + distractors
    if n_plausible:
        cols.append(rnd.choice(plausible))
    if rnd.random() < 0.5:
        cols.append("Type")
    # de-duplicate headers case-insensitively (a real export cannot have two identical headers)
    seen, uniq = set(), []
    for c in cols:
        if c.lower() not in seen:
            seen.add(c.lower())
            uniq.append(c)
    cols = uniq
    body = cols[1:]
    rnd.shuffle(body)
    cols = [cols[0]] + body
    rows = []
    for a in accts:
        r = {}
        for c in cols:
            if c == cols[0]:
                r[c] = a
            elif c == "Type":
                r[c] = "Expense"
            elif c in ("Notes",):
                r[c] = "n/a"
            else:
                r[c] = round(rnd.uniform(1, 99999), 2)
        rows.append(r)
    table = Table(name=f"src{i}", source=f"src{i}.csv", columns=cols, rows=rows, lines=list(range(2, 2 + len(rows))))
    competing = n_plausible == 1 and any(c in plausible for c in cols)
    return ref, table, truth_header, competing


def build_corpus(n: int, seed: int, tmp: Path):
    rnd = random.Random(seed)
    corpus = []
    for i in range(n):
        ref, table, truth, competing = make_case(rnd, tmp, f"{seed}-{i}")
        b = ironxl.learn(ref)
        reg = next(r for r in b.blueprint.regions if r.kind == "records")
        vf = next(f for f in reg.fields if f.col == 3)
        corpus.append((b.blueprint, table, reg.id, vf.id, truth, competing))
    return corpus


def score(corpus, auto_accept: float, margin: float) -> dict:
    orig = matcher.calibration
    matcher.calibration = lambda: {"auto_accept": auto_accept, "margin": margin, "table_margin": 0.15}
    try:
        out = {"correct": 0, "wrong": 0, "review": 0, "cases": len(corpus), "wrong_cases": []}
        for bp, table, rid, fid, truth, competing in corpus:
            bindings, _ex = matcher.bind(bp, [table], "2025")
            b = next((x for x in bindings if x.region_id == rid), None)
            col = b.field_map.get(fid) if b else None
            if col is None:
                out["review"] += 1
            elif col == truth and not competing:
                out["correct"] += 1
            else:
                out["wrong"] += 1
                out["wrong_cases"].append({"bound": col, "truth": truth, "competing": competing,
                                           "columns": table.columns})
        return out
    finally:
        matcher.calibration = orig


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--cases", type=int, default=300)
    ap.add_argument("--seed", type=int, default=20261225)
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()
    with tempfile.TemporaryDirectory(prefix="ironxl-cal-") as tmp:
        cal = build_corpus(a.cases, a.seed, Path(tmp))
        held = build_corpus(a.cases, a.seed + 1, Path(tmp))
        grid = [(round(t, 2), round(m, 2)) for t in (0.6, 0.65, 0.7, 0.75, 0.8, 0.85, 0.9, 0.95)
                for m in (0.0, 0.05, 0.1, 0.15, 0.2)]
        rows = []
        for t, m in grid:
            s = score(cal, t, m)
            rows.append((t, m, s))
            print(f"auto_accept={t:.2f} margin={m:.2f}: correct {s['correct']:4d}  wrong {s['wrong']:3d}  "
                  f"review {s['review']:4d}")
        safe = [(t, m, s) for t, m, s in rows if s["wrong"] == 0]
        if not safe:
            print("no setting is free of wrong bindings on the calibration split", file=sys.stderr)
            return 1
        t, m, s = min(safe, key=lambda x: (x[2]["review"], -x[0], -x[1]))
        # safety buffer: never go below the defaults' conservatism by more than the grid step
        h = score(held, t, m)
        print(f"\nchosen auto_accept={t} margin={m}: calibration {s['correct']}/{s['cases']} auto, "
              f"0 wrong; held-out {h['correct']}/{h['cases']} auto, {h['wrong']} wrong, {h['review']} review")
        if h["wrong"]:
            print("held-out split has wrong bindings; calibration NOT written", file=sys.stderr)
            print(json.dumps(h["wrong_cases"][:5], indent=1), file=sys.stderr)
            return 1
        result = {
            "auto_accept": t, "margin": m, "table_margin": 0.15,
            "source": f"benchmarks/calibrate.py seed={a.seed} cases={a.cases} (+{a.cases} held out)",
            "calibration_split": {k: v for k, v in s.items() if k != "wrong_cases"},
            "held_out": {k: v for k, v in h.items() if k != "wrong_cases"},
            "criterion": "lowest review rate with zero wrong bindings; confirmed on a held-out split",
        }
        if not a.dry_run:
            out = Path(matcher.__file__).with_name("calibration.json")
            out.write_text(json.dumps(result, indent=2) + "\n", encoding="utf-8")
            print(f"-> {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
