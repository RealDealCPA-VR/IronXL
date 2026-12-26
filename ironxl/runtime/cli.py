"""ironxl command line. Exit codes: 0 verified, 2 review, 3 unsupported/unsafe, 4 verification failure, 5 invalid."""
from __future__ import annotations

import argparse
import json
import sys

from .. import errors as E
from ..inventory.capability import matrix_markdown
from ..ir.schema import pretty_json, to_jsonable
from ..version import __version__
from . import api


def _print(obj, as_json: bool, human: str | None = None) -> None:
    if as_json or human is None:
        print(pretty_json(obj) if not isinstance(obj, str) else obj)
    else:
        print(human)


def _plan_human(p) -> str:
    counts = {}
    for e in p.ledger:
        counts[e.status] = counts.get(e.status, 0) + 1
    ops = {}
    for o in p.operations:
        ops[o["op"]] = ops.get(o["op"], 0) + 1
    lines = [f"plan {p.plan_id}  status: {p.status.upper()}",
             "  records: " + ", ".join(f"{k} {v}" for k, v in sorted(counts.items())),
             "  operations: " + ", ".join(f"{k} {v}" for k, v in sorted(ops.items()))]
    for e in p.exceptions:
        lines.append(f"  [{e.severity}] {e.kind}: {e.message}")
    return "\n".join(lines)


def _learn_human(b) -> str:
    bp = b.blueprint
    lines = [f"blueprint {bp.blueprint_id} v{bp.version}  ({bp.source.file_name})",
             f"  sheets {len(bp.sheets)} | relevant cells {len(bp.cells)} | formulas {bp.formula_stats.get('formulas', 0)}"
             f" | regions {len(bp.regions)} | period {bp.period.reference}"]
    for r in bp.regions:
        lines.append(f"  - {r.id}: {r.kind} on {r.sheet} rows {r.first_row}-{r.last_row} "
                     f"({len(r.rows)} records, confidence {r.confidence})")
    for c in bp.capabilities:
        lines.append(f"  * {c.feature} x{c.count}: {c.status}")
    for e in bp.exceptions:
        if e.get("severity") != "info":
            lines.append(f"  ! {e['message']}")
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(prog="ironxl", description="IronXL - Semantic Workbook Compiler")
    ap.add_argument("--version", action="version", version=f"ironxl {__version__}")
    sub = ap.add_subparsers(dest="cmd", required=True)

    s = sub.add_parser("learn", help="compile a reference workbook into a blueprint bundle")
    s.add_argument("reference")
    s.add_argument("--out", required=True)
    s.add_argument("--examples", nargs="*", default=[])
    s.add_argument("--policy", default="strict", choices=["strict", "lenient"])
    s.add_argument("--rules")
    s.add_argument("--json", action="store_true")

    s = sub.add_parser("inspect", help="show a blueprint's regions, roles, capabilities and evidence")
    s.add_argument("blueprint")
    s.add_argument("--cell", help="explain one cell, e.g. 'TB!C5'")
    s.add_argument("--json", action="store_true", help="accepted for compatibility: inspect always prints JSON")

    s = sub.add_parser("plan", help="dry-run: map new data and produce an edit plan")
    s.add_argument("blueprint")
    s.add_argument("--data", nargs="+", required=True)
    s.add_argument("--period")
    s.add_argument("--policy", choices=["strict", "lenient"])
    s.add_argument("--out", required=True)
    s.add_argument("--allow-macro-structural", action="store_true")
    s.add_argument("--history", action="append", default=[], metavar="YEAR=FILE",
                   help="data for an earlier period (repeatable), used for comparative columns")
    s.add_argument("--json", action="store_true")

    s = sub.add_parser("recreate", help="apply a plan to a fresh copy of the reference")
    s.add_argument("plan")
    s.add_argument("--out", required=True)
    s.add_argument("--allow-partial", action="store_true", help="write a draft for a plan that needs review")
    s.add_argument("--overwrite", action="store_true")
    s.add_argument("--verify", action="store_true", help=argparse.SUPPRESS)   # always verified now
    s.add_argument("--workspace", help="refuse any plan, input or output path outside this directory")
    s.add_argument("--report", help="evidence file (default <out>.report.json)")
    s.add_argument("--backend", action="append", choices=["formulas", "libreoffice", "excel"],
                   help="independent calculation engine(s) (default: every one available)")
    s.add_argument("--json", action="store_true")

    s = sub.add_parser("verify", help="independently verify an output against its plan")
    s.add_argument("output")
    s.add_argument("--plan", required=True)
    s.add_argument("--report")
    s.add_argument("--workspace")
    s.add_argument("--backend", action="append", choices=["formulas", "libreoffice", "excel"])
    s.add_argument("--json", action="store_true")

    s = sub.add_parser("export", help="write a sanitised, data-free template bundle")
    s.add_argument("blueprint")
    s.add_argument("--out", required=True)
    s.add_argument("--level", default="values", choices=["values", "labels"])
    s.add_argument("--json", action="store_true")

    s = sub.add_parser("batch", help="run a manifest of jobs with isolation, checkpoints and routing")
    s.add_argument("manifest")
    s.add_argument("--concurrency", type=int)
    s.add_argument("--json", action="store_true")

    s = sub.add_parser("diff", help="diff two workbooks (parts and cells)")
    s.add_argument("a")
    s.add_argument("b")
    s.add_argument("--json", action="store_true")

    s = sub.add_parser("amend", help="fold approved rules into a new blueprint version")
    s.add_argument("blueprint")
    s.add_argument("--rules", required=True)
    s.add_argument("--out")
    s.add_argument("--note", default="rules amended")
    s.add_argument("--json", action="store_true")

    s = sub.add_parser("rollback", help="restore an earlier blueprint version as a new version")
    s.add_argument("blueprint")
    s.add_argument("--to", type=int, required=True)
    s.add_argument("--out")

    s = sub.add_parser("capabilities", help="print the feature capability matrix")
    s.add_argument("--json", action="store_true")

    s = sub.add_parser("ui", help="start the local Learn / Recreate / Results UI")
    s.add_argument("--port", type=int, default=8765)
    s.add_argument("--no-browser", action="store_true")

    sub.add_parser("mcp", help="run the MCP server on stdio")
    return ap


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        return _run(args)
    except E.IronXLError as exc:
        print(json.dumps(exc.to_dict(), indent=2, default=str), file=sys.stderr)
        return exc.exit_code
    except (OSError, ValueError) as exc:
        print(json.dumps({"error": "io_error", "message": str(exc), "exit_code": E.EXIT_INVALID}), file=sys.stderr)
        return E.EXIT_INVALID


def _run(a) -> int:
    if getattr(a, "out", None) and a.cmd != "recreate":     # never replace a file the caller names (recreate and
        api.new_file(a.out)                                  # every report: checked where the path is resolved)
    if a.cmd == "learn":
        b = api.learn(a.reference, examples=a.examples, policy=a.policy, rules=a.rules, out=a.out)
        _print(api.inspect(b), a.json, _learn_human(b) + f"\n  -> {a.out}")
        return E.EXIT_VERIFIED
    if a.cmd == "inspect":
        _print(api.explain_cell(a.blueprint, a.cell) if a.cell else api.inspect(a.blueprint), True)
        return E.EXIT_VERIFIED
    if a.cmd == "plan":
        hist: dict[str, list[str]] = {}
        for h in a.history:
            year, sep, f = h.partition("=")
            if not sep or not year.strip().isdigit():
                raise E.InvalidInputError(f"--history expects YEAR=FILE, got {h!r}")
            hist.setdefault(year.strip(), []).append(f)
        p = api.plan(a.blueprint, a.data, period=a.period, policy=a.policy, out=a.out, history=hist or None,
                     options={"allow_macro_structural": True} if a.allow_macro_structural else None)
        _print(to_jsonable(p), a.json, _plan_human(p) + f"\n  -> {a.out}")
        return {"ready": E.EXIT_VERIFIED, "review": E.EXIT_REVIEW, "blocked": E.EXIT_UNSAFE}[p.status]
    if a.cmd == "recreate":
        res = api.recreate(a.plan, a.out, allow_partial=a.allow_partial, overwrite=a.overwrite,
                           workspace=a.workspace, report_out=a.report, backends=a.backend)
        rep = res.report
        _print(to_jsonable(rep), a.json, rep.human() + f"\n  -> {res.output_path}"
               + ("  [DRAFT - review required, not certified]" if rep.status != "verified" else ""))
        return _status_code(rep.status)
    if a.cmd == "verify":
        rep = api.verify(a.output, plan=a.plan, report_out=a.report, workspace=a.workspace, backends=a.backend)
        _print(to_jsonable(rep), a.json, rep.human())
        return _status_code(rep.status)
    if a.cmd == "export":
        from .export import export_sanitized
        r = export_sanitized(a.blueprint, a.out, level=a.level)
        _print(r, a.json, f"sanitised ({a.level}) template -> {a.out}: {r['checked_numbers']} numbers and "
                          f"{r['checked_texts']} labels scanned, 0 leaks")
        return E.EXIT_VERIFIED
    if a.cmd == "batch":
        from .batch import run_batch
        s_ = run_batch(a.manifest, concurrency=a.concurrency)
        c = s_["counts"]
        human = (f"batch {s_['run_id']}: {c['verified']} verified, {c['review']} review, {c['rejected']} rejected, "
                 f"{c['skipped']} unchanged" + ("" if s_["published"] else " - ATOMIC BATCH ROLLED BACK") + "\n" +
                 "\n".join(f"  {j['id']:<24} {('skipped' if j.get('skipped') else j['status']):<9} "
                           f"{j.get('reason') or j.get('final') or ''}" for j in s_["jobs"]))
        _print(s_, a.json, human)
        if any(j["status"] == "rejected" and not j.get("needs_review") for j in s_["jobs"]):
            return E.EXIT_VERIFY_FAILED
        review = c["review"] or any(j.get("needs_review") for j in s_["jobs"]) or not s_["published"]
        return E.EXIT_REVIEW if review else E.EXIT_VERIFIED
    if a.cmd == "diff":
        d = api.diff(a.a, a.b)
        human = (f"parts: +{len(d['parts']['added'])} -{len(d['parts']['removed'])} ~{len(d['parts']['changed'])}; "
                 f"cell changes: {d['cell_changes']}\n" + "\n".join(
                     f"  {c.get('cell', c.get('sheet'))}: {c['change']} {c.get('old', '')!s} -> {c.get('new', '')!s}"
                     for c in d["cells"][:60]))
        _print(d, a.json, human)
        return E.EXIT_VERIFIED
    if a.cmd == "amend":
        b = api.amend(a.blueprint, a.rules, out=a.out, note=a.note)
        _print({"blueprint_id": b.blueprint.blueprint_id, "version": b.blueprint.version,
                "out": a.out or a.blueprint}, a.json,
               f"blueprint {b.blueprint.blueprint_id} -> v{b.blueprint.version} ({a.out or a.blueprint})")
        return E.EXIT_VERIFIED
    if a.cmd == "rollback":
        b = api.rollback(a.blueprint, a.to, out=a.out)
        print(f"restored v{a.to} as v{b.blueprint.version}")
        return E.EXIT_VERIFIED
    if a.cmd == "capabilities":
        from ..inventory.capability import MATRIX
        _print({k: {"status": v[0], "note": v[1], "blocks_structural": v[2]} for k, v in MATRIX.items()},
               a.json, matrix_markdown())
        return E.EXIT_VERIFIED
    if a.cmd == "ui":
        from ..ui.server import serve
        serve(port=a.port, open_browser=not a.no_browser)
        return E.EXIT_VERIFIED
    if a.cmd == "mcp":
        from .mcp_server import main as mcp_main
        mcp_main()
        return E.EXIT_VERIFIED
    raise E.InvalidInputError(f"unknown command {a.cmd}")


def _status_code(status: str) -> int:
    return {"verified": E.EXIT_VERIFIED, "review_required": E.EXIT_REVIEW,
            "failed": E.EXIT_VERIFY_FAILED}[status]


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
