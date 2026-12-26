"""Execute an approved plan against a fresh copy of the reference package (copy-on-write)."""
from __future__ import annotations

import itertools
import uuid
from dataclasses import dataclass, field
from pathlib import Path

from ..adapters.package import sha256_bytes, sha256_file
from ..errors import (IronXLError, OutputExistsError, PreconditionError, UnsupportedOperationError,
                      EXIT_REVIEW)
from ..formulas.translate import Extension, _shift_index, rewrite_single_ref_row, translate_formula_copy
from ..ir.bundle import Bundle, atomic_write
from ..ir.schema import Plan
from .ooxml import Patcher, q


class ReviewRequiredError(IronXLError):
    code = "review_required"
    exit_code = EXIT_REVIEW


@dataclass
class RecreateResult:
    run_id: str
    output_path: str
    output_sha256: str
    plan_id: str
    partial: bool
    patch: dict = field(default_factory=dict)


def check_preconditions(plan: Plan, bundle: Bundle, bundle_path: str | None) -> None:
    if bundle.reference_sha256 != plan.reference_sha256:
        raise PreconditionError("reference package changed since the plan was made",
                                details={"expected": plan.reference_sha256, "actual": bundle.reference_sha256})
    if bundle.blueprint.blueprint_id != plan.blueprint_id or bundle.blueprint.version != plan.blueprint_version:
        raise PreconditionError("blueprint id/version differs from the plan's")
    if plan.blueprint_sha256 and bundle_path and Path(bundle_path).exists() and \
            sha256_file(bundle_path) != plan.blueprint_sha256:
        raise PreconditionError("blueprint bundle bytes changed since the plan was made")
    for inp in plan.inputs:
        src = inp.get("source")
        if src and src != "<python>" and Path(src).exists() and sha256_file(src) != inp.get("sha256"):
            raise PreconditionError(f"input {src} changed since the plan was made")


def execute(plan: Plan, bundle: Bundle, output: str | Path, *, bundle_path: str | None = None,
            allow_partial: bool = False, overwrite: bool = False, reference_path: str | None = None,
            excel: bool = False) -> RecreateResult:
    """With ``excel``, results the built-in engine cannot compute (and TODAY/NOW/RAND results) are taken from
    Microsoft Excel; the verifier then accepts them only when an engine other than Excel agrees."""
    out = Path(output)
    if reference_path and out.resolve() == Path(reference_path).resolve():
        raise OutputExistsError("refusing to write over the reference workbook")
    if out.exists() and not overwrite:
        raise OutputExistsError(f"{out} already exists (pass overwrite to replace it)")
    if plan.status == "blocked":
        blockers = [e.message for e in plan.exceptions if e.severity == "blocking"]
        raise UnsupportedOperationError("plan is blocked: " + "; ".join(blockers[:5]), details={"blocking": blockers})
    if plan.status == "review" and not allow_partial:
        raise ReviewRequiredError("plan requires review; resolve exceptions or pass allow_partial to write a draft "
                                  "that is marked incomplete and can never be certified",
                                  details={"exceptions": [e.message for e in plan.exceptions
                                                          if e.severity == "review"][:20]})
    check_preconditions(plan, bundle, bundle_path)
    p = Patcher(bundle.reference, name=bundle.reference_name)
    apply_operations(p, plan.operations)
    p.refresh_caches(unrepeatable=excel)
    if excel and p.uncomputed:
        p.log.calc["excel_fill"] = _fill_from_excel(p)
    data = p.save_bytes()
    atomic_write(out, data)
    return RecreateResult("run-" + uuid.uuid4().hex[:12], str(out), sha256_bytes(data), plan.plan_id,
                          plan.status != "ready", p.log.to_dict())


def apply_operations(p: Patcher, operations: list[dict]) -> None:
    early = _early_fills(operations)
    for i, op in enumerate(operations):
        kind = op["op"]
        if kind == "fill_formula" and "from_reference_row" in op:
            continue                        # done with the insert that made its row
        if kind == "insert_rows":
            exts = [Extension(**e) for e in op.get("extensions", [])]
            p.insert_rows(op["sheet"], op["at"], op["count"], op.get("exemplar_row"), exts)
            for fill in early.get(i, ()):
                apply_operations(p, [fill])
        elif kind == "delete_rows":         # a run of deletions on one sheet is handed over whole, at its first
            if i and operations[i - 1]["op"] == "delete_rows" and operations[i - 1]["sheet"] == op["sheet"]:
                continue
            run = itertools.takewhile(lambda o: o["op"] == "delete_rows" and o["sheet"] == op["sheet"], operations[i:])
            p.delete_row_runs(op["sheet"], [(o["at"], o["count"]) for o in run])
        elif kind == "set_value":
            value = op["value"]
            if op["type"] == "number" and value is not None:
                from decimal import Decimal
                value = Decimal(value)
            p.set_value(op["sheet"], op["row"], op["col"], value, op["type"])
        elif kind in ("fill_formula", "link_formula"):
            src = _formula_at(p, op["sheet"], op["from_row"], op["col"])
            if src is None:
                raise UnsupportedOperationError(f"exemplar {op['sheet']} row {op['from_row']} col {op['col']} has no "
                                                "formula to repeat")
            if kind == "fill_formula":
                text = translate_formula_copy(src, op["row"] - op["from_row"], 0)
            else:
                text = rewrite_single_ref_row(src, op["target_row"])
            p.set_formula(op["sheet"], op["row"], op["col"], text, style_from=(op["from_row"], op["col"]))
        else:
            raise UnsupportedOperationError(f"unknown plan operation {kind!r}")


def _early_fills(operations: list[dict]) -> dict[int, list[dict]]:
    """fill_formula ops naming their exemplar by its row in the reference (``from_reference_row``: a row the plan
    may delete): each is done right after the insert that makes its row, while the exemplar still stands, as
    Excel would copy it then; later row edits move the copy like any formula. {insert's index: fills, in the rows
    of that moment}."""
    edits = [(i, o) for i, o in enumerate(operations) if o["op"] in ("insert_rows", "delete_rows")]
    out: dict[int, list[dict]] = {}
    for op in operations:
        if op["op"] != "fill_formula" or "from_reference_row" not in op:
            continue
        row, j = op["row"], len(edits)
        while j:                            # back from the final rows to the insert that made this one
            j -= 1
            e = edits[j][1]
            if e["sheet"] != op["sheet"]:
                continue
            if e["op"] == "insert_rows" and e["at"] <= row < e["at"] + e["count"]:
                break
            row += (-e["count"] if row >= e["at"] + e["count"] else 0) if e["op"] == "insert_rows" else \
                (e["count"] if row >= e["at"] else 0)
        else:
            raise UnsupportedOperationError(f"{op['sheet']} row {op['row']} is not a row the plan inserts: it has "
                                            "no moment to copy a formula from reference row "
                                            f"{op['from_reference_row']}")
        src = op["from_reference_row"]
        for _, e in edits[:j + 1]:
            if e["sheet"] == op["sheet"]:
                src, gone = _shift_index(src, e["at"], e["count"] if e["op"] == "insert_rows" else -e["count"])
                if gone:
                    raise UnsupportedOperationError(f"exemplar {op['sheet']} row {op['from_reference_row']} is "
                                                    f"deleted before row {op['row']} is inserted")
        fill = {k: v for k, v in op.items() if k != "from_reference_row"}
        out.setdefault(edits[j][0], []).append({**fill, "row": row, "from_row": src})
    return out


def preflight(reference: bytes, operations: list[dict]) -> list[str]:
    """The writer refusal recreate would raise for ``operations`` on ``reference`` (the package bytes), found by
    running the same edits and the dependency analysis of refresh_caches (its only refusals) in memory without
    writing anything; [] when none. Only the first refusal is reported: later steps would run on a half-edited
    package."""
    try:
        p = Patcher(reference)
        apply_operations(p, operations)
        p._calc_state()
    except UnsupportedOperationError as e:
        return [e.message]
    except Exception as e:                  # a malformed plan: recreate would crash, so the plan is not ready
        return [f"the writer failed: {type(e).__name__}: {e}"]
    return []


_FILL_ROUNDS = 3


def _fill_from_excel(p: Patcher) -> dict:
    """Have Excel compute the results the built-in engine could not, on a private draft, and store them.

    Array formulas get their whole result and, for a dynamic array, the size Excel gave it. When a spill grew
    or shrank, what reads the cells it now reaches (or no longer reaches) is recomputed; anything the
    built-in engine cannot compute then goes back to Excel (a few rounds at most). Whatever is still not
    computed is left without a stored result (review), never with a stale one."""
    import tempfile
    from ..adapters.package import SafePackage
    from ..inventory.cells import load_model
    from ..verify import backends as B
    report: dict = {"requested": 0, "filled": 0, "arrays_filled": 0, "rounds": 0}
    done: set = set()
    while p.uncomputed and report["rounds"] < _FILL_ROUNDS:
        report["rounds"] += 1
        keys = sorted(set(p.uncomputed))
        anchors = p.array_anchors()
        with tempfile.TemporaryDirectory(prefix="ironxl-fill-") as tmp:
            draft = Path(tmp) / "draft.xlsx"
            data = p.save_bytes()
            draft.write_bytes(data)
            why = B.excel_refusal(draft, load_model(SafePackage(data, name="draft.xlsx")))
            if why:
                report.update(requested=report["requested"] + len(keys), refused=why)
                break
            cells: dict[str, list] = {}
            arrays: dict[str, list] = {}
            for s, r, c in keys:
                cells.setdefault(s, []).append([r, c])
                if (s, r, c) in anchors:
                    arrays.setdefault(s, []).append([r, c])
            res = B.excel_compute(draft, cells, arrays=arrays)
        report["requested"] += len(keys)
        if res.failed:
            report["failed"] = res.failed
            break
        report["engine"] = res.mode
        report["filled"] += p.fill_caches({k: res.values[k] for k in keys
                                           if k in res.values and k not in anchors})
        n, changed = p.fill_spills({k: res.arrays[k] for k in keys if k in anchors and k in res.arrays})
        report["arrays_filled"] += n
        report["filled"] += n
        done |= set(keys)                  # Excel recalculated the whole workbook: these results are final
        p.uncomputed = []
        if changed:
            p.refresh_after_spills(changed, done)
    left = sorted(set(p.uncomputed))
    if left:
        report["not_filled"] = len(left)
    return report


def _formula_at(p: Patcher, sheet: str, row: int, col: int) -> str | None:
    c = p.cell_at(p.sheet_root(sheet), row, col)
    f = c.find(q("f")) if c is not None else None
    if f is not None and f.get("t") == "shared" and not f.text:
        p.deshare_all(sheet)                 # a shared formula's other cells take their text from its master
    return f.text if f is not None and f.text else None


__all__ = ["execute", "RecreateResult", "ReviewRequiredError"]
