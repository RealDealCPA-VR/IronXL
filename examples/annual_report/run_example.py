"""PRD section-10 walkthrough. Regenerates every file in this folder:

    python examples/annual_report/run_example.py

1. learn  reference.xlsx (FY2025 package)            -> report.ixl (blueprint v1)
2. plan   tb_2026.csv + monthly_2026.csv             -> REVIEW: alias proposal, Software quarantined, Insurance missing
3. amend  rules.json (alias, authorise expansion, rollforward comparatives, drop absent months) -> v2
4. plan + recreate draft                             -> draft_2026.xlsx  (REVIEW REQUIRED: Insurance unknown)
5. supply Insurance (tb_2026_full.csv)               -> recreated_2026.xlsx (VERIFIED) + evidence JSON
"""
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[1]))
sys.path.insert(0, str(HERE.parents[1] / "tests" / "fixtures"))

import generator as G  # noqa: E402

import ironxl  # noqa: E402
from ironxl.ir.schema import pretty_json  # noqa: E402


def main():
    for f in [*HERE.glob("*.xlsx"), *HERE.glob("*.report.json")]:
        f.unlink()
    ref = G.annual_report(HERE / "reference.xlsx")
    G.write_csv(HERE / "tb_2026.csv", *G.tb_2026_rows())
    G.write_csv(HERE / "tb_2026_full.csv", *G.tb_2026_rows(include_insurance=True))
    G.write_csv(HERE / "monthly_2026.csv", *G.monthly_2026_rows())

    print("== 1. learn")
    b = ironxl.learn(ref, out=HERE / "report.ixl")
    for r in b.blueprint.regions:
        print(f"   {r.kind:8} {r.sheet:17} rows {r.first_row:>2}-{r.last_row:<2} {r.title or ''}")

    print("== 2. first plan (no rules yet)")
    p = ironxl.plan(HERE / "report.ixl", [HERE / "tb_2026.csv", HERE / "monthly_2026.csv"], period="2026",
                    out=HERE / "plan_initial.json")
    print("   status:", p.status)
    for e in p.exceptions:
        if e.severity != "info":
            print("   -", e.message)

    print("== 3. approve rules -> blueprint v2")
    ids = {(r.sheet, r.title): r.id for r in b.blueprint.regions}
    tb = next(v for (s, _t), v in ids.items() if s == "TB")
    mon = next(v for (s, _t), v in ids.items() if s == "Monthly")
    rules = {
        "aliases": {tb: {"Office Rent": "Rent"}},
        "region_policies": {tb: {"expansion": "authorized"}, mon: {"absence": "remove"}},
        "historical": {f"{rid}:fy2024": {"policy": "rollforward"} for (s, _t), rid in ids.items()
                       if s == "Income Statement"},
    }
    (HERE / "rules.json").write_text(json.dumps(rules, indent=2))
    b2 = ironxl.amend(HERE / "report.ixl", HERE / "rules.json", note="FY2026 close: approved corrections")
    print("   version:", b2.blueprint.version)

    print("== 4. draft with Insurance still missing")
    p = ironxl.plan(HERE / "report.ixl", [HERE / "tb_2026.csv", HERE / "monthly_2026.csv"], period="2026",
                    out=HERE / "plan_draft.json")
    res = ironxl.recreate(p, HERE / "draft_2026.xlsx", allow_partial=True)
    rep = ironxl.verify(res, report_out=HERE / "draft_2026.report.json")
    print(rep.human())

    print("== 5. Insurance supplied")
    p = ironxl.plan(HERE / "report.ixl", [HERE / "tb_2026_full.csv", HERE / "monthly_2026.csv"], period="2026",
                    out=HERE / "plan_final.json")
    res = ironxl.recreate(p, HERE / "recreated_2026.xlsx")
    rep = ironxl.verify(res, report_out=HERE / "recreated_2026.report.json")
    print(rep.human())
    (HERE / "diff_reference_vs_2026.json").write_text(pretty_json(ironxl.diff(ref, res.output_path)))


if __name__ == "__main__":
    main()
