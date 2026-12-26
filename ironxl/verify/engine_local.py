"""Local-consistency recomputation with the independent ``formulas`` engine, for large workbooks.

The whole-workbook mode of the ``formulas`` package builds one dependency graph holding every cell (about
40 KB and 0.75 ms per formula), which does not fit a million-cell workbook in memory. This mode instead
asks the engine to recompute every formula *from the cached values of its precedents*, one formula at a
time, in parallel worker processes.

Soundness. In an acyclic workbook, if every formula's cached value equals the engine's result computed from
its precedents' cached values (constants for inputs), then every cached value equals the engine's
whole-workbook result: by induction over the dependency order, each formula's precedents already hold their
recomputed values, so its own value is the recomputed one. Cells on a cycle are never certified this way.

Independence. The engine parses, compiles and evaluates each formula itself. IronXL only *supplies* values
(read by the verifier's reader), choosing them with its own reference extractor; the engine's own parse
then decides which ranges the formula reads, and every non-empty cell inside those ranges must have been
supplied. A formula whose engine-requested ranges were not completely supplied is reported as not covered
(review), never as verified. Array formulas are recomputed whole (``run_arrays``). Formulas whose references
are only known at run time (INDIRECT, OFFSET, CELL, INFO), data-table formulas, external and 3-D references are
not covered in this mode.
"""
from __future__ import annotations

import bisect
import os
import pickle
import queue
import re
import struct
import subprocess
import sys
import threading
import time
from pathlib import Path

from ..formulas.engine_form import double_negation, engine_formula
from ..formulas.evaluator import ExcelError
from ..formulas.references import MAX_COL, MAX_ROW, cell_name
from ..formulas.translate import names_in, references_in

BOOK = "w.xlsx"
_CTX = {"directory": "", "filename": BOOK, "excel": BOOK.upper()}
_DYNAMIC = re.compile(r"\b(INDIRECT|OFFSET|CELL|INFO)\s*\(", re.I)
MAX_AREA = 5_000_000          # cells in one engine-requested range (arrays are materialised)
CHUNK = 2_000                 # formulas per job
PARALLEL_MIN = 20_000         # below this many formulas, evaluate in-process
EDGE = "reads a range ending in the last row or column, which the formulas engine reads as its first cell"


def edge_ref(ref) -> bool:
    """Whether the ``formulas`` package (1.3.4) misreads ``ref``: naming a range it drops row 1048576 and
    column XFD, so A4:A1048576 becomes A4:A, read back as A4 (A4:XFD4 likewise). Whole columns and rows
    (A:A, 1:1) are unaffected."""
    return any(c is not None and (c.row == MAX_ROW or c.col == MAX_COL) for c in (ref.start, ref.end))


class _Index:
    """Non-empty cells of a model, by sheet and column, with their engine values."""

    def __init__(self, model):
        self.model = model
        self.cols: dict[str, dict[int, list[int]]] = {}
        self.colkeys: dict[str, list[int]] = {}
        self.upper = {s.name.upper(): s.name for s in model.sheets}
        for sd in model.sheets:
            per: dict[int, list[int]] = {}
            for (r, c), ci in sd.cells.items():
                if ci.kind != "blank":
                    per.setdefault(c, []).append(r)
            for rows in per.values():
                rows.sort()
            self.cols[sd.name] = per
            self.colkeys[sd.name] = sorted(per)

    def cells_in(self, sheet: str, r1: int, c1: int, r2: int, c2: int):
        per = self.cols.get(sheet)
        if not per:
            return
        keys = self.colkeys[sheet]
        for c in keys[bisect.bisect_left(keys, c1):bisect.bisect_right(keys, c2)]:
            rows = per[c]
            for r in rows[bisect.bisect_left(rows, r1):bisect.bisect_right(rows, r2)]:
                yield r, c

    def value(self, sheet: str, r: int, c: int):
        """(engine value, problem). Values travel as plain picklable data; errors as ("#ERR", code)."""
        ci = self.model.get(sheet, r, c)
        if ci.kind == "f":
            if ci.cached is None:
                return None, f"{sheet}!{cell_name(r, c)} has no cached value"
            v = ci.cached             # a formula result is never rounded: it stands for the formula
        else:
            v = self.model.cell(sheet, r, c).value
            if isinstance(v, float):
                v = round(v, 15)      # constants only, as the engine's own workbook loader does
        if isinstance(v, ExcelError):
            return ("#ERR", str(v)), None
        return v, None


def _name_targets(model, name: str, depth: int = 0) -> list[tuple[str, object]] | None:
    """Global defined name -> its references (sheet, Ref); None when it cannot be supplied safely."""
    text = model.names.get((name.lower(), None))
    if text is None or depth > 5:
        return None
    out = []
    for ref in references_in(text):
        if ref.is_external or ref.is_3d or ref.is_error or ref.sheet is None:
            return None
        out.append((ref.sheet, ref))
    for n in names_in(text):
        sub = _name_targets(model, n, depth + 1)
        if sub is None:
            return None
        out.extend(sub)
    return out


def build_jobs(model, keys, arrays: bool = False):
    """(jobs of up to CHUNK formulas, formulas this mode does not cover with the reason, the cell index).

    With ``arrays`` the keys are array formula anchors, and each job returns their whole result."""
    idx = _Index(model)
    tables = model.table_defs() if hasattr(model, "table_defs") else {}
    uncovered: dict[tuple, str] = {}
    jobs = []
    cur, vals, names = [], {}, {}

    def flush():
        nonlocal cur, vals, names
        if cur:
            jobs.append({"cells": cur, "values": vals, "names": names, "array": arrays})
        cur, vals, names = [], {}, {}

    for key in keys:
        s, r, c = key
        ci = model.get(s, r, c)
        f = ci.formula or ""
        if ci.formula_type != ("array" if arrays else "normal"):
            uncovered[key] = f"{ci.formula_type} formula"
            continue
        if arrays and "ANCHORARRAY" in f.upper():
            uncovered[key] = "reads another formula's spilled range (#)"
            continue
        if _DYNAMIC.search(f):
            uncovered[key] = "reference known only at run time"
            continue
        g = engine_formula(f, s, None if arrays else r, tables, c)     # as the engine must read it (engine_form)
        if g is None and double_negation(f):
            uncovered[key] = "double negation (--) the engine would read wrongly"
            continue
        f = g if g is not None else f
        refs = [(ref.resolved_sheet(s), ref) for ref in references_in(f)]
        problem = None
        cell_names = {}

        def add_name(n, depth=0):           # the names it reads first: they are evaluated before it
            text = model.names.get((n.lower(), None))
            if text is not None and depth <= 5:
                for m in names_in(text):
                    add_name(m, depth + 1)
                cell_names.setdefault(n.upper(), text)
        for n in names_in(f):
            targets = _name_targets(model, n)
            if targets is None:
                problem = f"defined name {n} not suppliable"
                break
            add_name(n)
            refs.extend(targets)
        supply = {}
        if problem is None:
            for sh, ref in refs:
                if ref.is_external or ref.is_3d:
                    problem = "external or 3-D reference"
                    break
                if ref.is_error:
                    continue
                if edge_ref(ref):
                    problem = EDGE
                    break
                sheet = idx.upper.get(sh.upper())
                if sheet is None:
                    continue
                r1, c1, r2, c2 = ref.bounds()
                for rr, cc in idx.cells_in(sheet, r1, c1, r2, c2):
                    k = (sheet.upper(), rr, cc)
                    if k in supply or k in vals:
                        continue
                    v, why = idx.value(sheet, rr, cc)
                    if why:
                        problem = why
                        break
                    supply[k] = v
                if problem:
                    break
        if problem:
            uncovered[key] = problem
            continue
        cur.append((s, r, c, f))
        vals.update(supply)
        names.update(cell_names)
        if len(cur) >= CHUNK:
            flush()
    flush()
    return jobs, uncovered, idx


# --- worker side -----------------------------------------------------------------------------------
def _worker_init():
    os.environ.setdefault("TQDM_DISABLE", "1")
    import formulas  # noqa: F401  (import once per worker)


def eval_job(job: dict) -> list[tuple]:
    """Evaluate each formula of a job from the supplied values. Returns (sheet, row, col, value, bounds, error)
    per formula; ``bounds`` are the ranges the engine itself read, as (SHEET, r1, c1, r2, c2)."""
    os.environ.setdefault("TQDM_DISABLE", "1")
    import numpy as np
    import schedula as sh
    from formulas.cell import Cell, Ref, format_output
    from formulas.functions import replace_empty
    from formulas.ranges import Ranges, _shape
    from formulas.tokens.operand import Error, XlError
    from . import backends

    values, _norm = job["values"], backends._norm
    if any("DATEDIF" in t.upper() for t in [*job["names"].values(), *(c[3] for c in job["cells"])]):
        backends.engine_functions()       # loads the engine's whole library: only where a formula needs it

    def engine_value(v):
        if isinstance(v, tuple) and len(v) == 2 and v[0] == "#ERR":
            return Error.errors.get(v[1], v[1])
        return v

    def range_arg(name):
        # shaped exactly as the engine's own RangesAssembler shapes it (whole rows/columns included)
        rng = Ranges.get_range(name, _CTX)
        sheet = rng["sheet"]
        rows, cols = _shape(**rng)
        r1 = 1 if int(rng["r1"]) == 0 else int(rng["r1"])
        c1 = 1 if int(rng["n1"]) == 0 else int(rng["n1"])
        r2, c2 = r1 + rows - 1, c1 + cols - 1
        if rows * cols > MAX_AREA:
            raise OverflowError(f"range {name} too large for local evaluation")
        arr = np.empty((rows, cols), object)
        arr[:] = sh.EMPTY
        if (r2 - r1 + 1) * (c2 - c1 + 1) <= len(values):
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    v = values.get((sheet, r, c))
                    if v is not None:
                        arr[r - r1, c - c1] = engine_value(v)
        else:
            for (s, r, c), v in values.items():
                if s == sheet and r1 <= r <= r2 and c1 <= c <= c2:
                    arr[r - r1, c - c1] = engine_value(v)
        return Ranges().push(name, arr), (sheet, r1, c1, r2, c2)

    def arg(k, bounds):
        if isinstance(k, XlError):
            return Ranges().push("A1:", np.asarray([[k]], object))
        if k in bad_names:
            raise ValueError(bad_names[k])
        if k in name_values:
            v, b = name_values[k]
            bounds.extend(b)
            return v
        val, b = range_arg(k)
        bounds.append(b)
        return val

    # defined names: compiled by the engine (as its workbook loader does for global names) and evaluated
    # once; as in whole-workbook mode, a name holding a range is a reference and any other is an input
    name_values: dict = {}
    bad_names: dict = {}            # name -> why formulas reading it are not covered
    for nm, text in job["names"].items():
        ref = Ref(nm, "=" + text.lstrip("="), context=_CTX).compile(context=_CTX)
        nb: list = []
        refused = backends.DATEDIF_REFUSED[0]
        try:
            name_values[ref.output] = (ref.func(*[arg(i, nb) for i in ref.inputs]), nb)
            if backends.DATEDIF_REFUSED[0] > refused:
                bad_names[ref.output] = "a DATEDIF case IronXL does not compute exactly"
        except Exception as exc:
            bad_names[ref.output] = f"defined name {nm}: {type(exc).__name__}: {exc}"
    name_refs = {k: v if isinstance(v, Ranges) else None for k, (v, _b) in name_values.items()} | dict.fromkeys(bad_names)

    out = []
    for s, r, c, f in job["cells"]:
        text = "=" + f
        if text[:2] == "==":
            text = text[1:]
        sheet_q = s.upper().replace("'", "''")
        bounds: list = []
        refused = backends.DATEDIF_REFUSED[0]
        try:
            cell = Cell(f"'[{BOOK}]{sheet_q}'!{cell_name(r, c)}", text, context=_CTX)
            cell.compile(references=name_refs, context=_CTX)
            if cell.func is None:          # not a formula to the engine
                raise ValueError("engine did not compile a formula")
            res = cell.func(*[arg(k, bounds) for k in cell.inputs])
            if backends.DATEDIF_REFUSED[0] > refused:
                raise ValueError("a DATEDIF case IronXL does not compute exactly")
            if job.get("array"):          # the whole result, at the size the engine gave it
                a = np.asarray(replace_empty(res), object)
                if a.ndim == 0:
                    a = a.reshape(1, 1)
                elif a.ndim == 1:
                    a = a.reshape(1, -1)
                if a.ndim != 2:
                    raise ValueError(f"array result of {a.ndim} dimensions")
                v = ("#ARRAY", a.shape[0], a.shape[1], [[_norm(x) for x in line] for line in a.tolist()])
                out.append((s, r, c, v, bounds, None))
                continue
            v = format_output(cell.range.ranges[0], replace_empty(res)).value[0][0]
            out.append((s, r, c, _norm(v), bounds, None))
        except Exception as exc:          # the engine refused this formula: not covered
            out.append((s, r, c, None, bounds, f"{type(exc).__name__}: {exc}"[:200]))
    return out


# --- worker processes ----------------------------------------------------------------------------------
# Workers are started as ``python -m ironxl.verify.engine_local`` and exchange length-prefixed pickles over
# their own pipes. multiprocessing is deliberately not used: its spawn start method re-imports the caller's
# main script in every worker, which re-runs any library user's script that lacks a __main__ guard.
def _send(stream, obj) -> None:
    data = pickle.dumps(obj, protocol=pickle.HIGHEST_PROTOCOL)
    stream.write(struct.pack("<Q", len(data)))
    stream.write(data)
    stream.flush()


def _recv(stream):
    head = stream.read(8)
    if len(head) < 8:
        raise EOFError("worker stream closed")
    (n,) = struct.unpack("<Q", head)
    data = stream.read(n)
    if len(data) < n:
        raise EOFError("worker stream truncated")
    return pickle.loads(data)


def _serve() -> None:
    _worker_init()
    inp, out = sys.stdin.buffer, sys.stdout.buffer
    sys.stdout = sys.stderr           # nothing but results may reach the result stream
    while True:
        try:
            job = _recv(inp)
        except EOFError:
            return
        from ..runtime.resources import peak_rss_mb
        try:
            _send(out, ("ok", (eval_job(job), peak_rss_mb())))
        except Exception as exc:
            _send(out, ("err", f"{type(exc).__name__}: {exc}"[:200]))


WORKER = ["-m", "ironxl.verify.engine_local"]      # interpreter arguments that start a worker


class _WorkerPool:
    def __init__(self, size: int):
        root = str(Path(__file__).resolve().parents[2])
        env = dict(os.environ, TQDM_DISABLE="1",
                   PYTHONPATH=os.pathsep.join([root] + [p for p in [os.environ.get("PYTHONPATH")] if p]))
        # seconds one job may take; a worker that exceeds it is ended and its cells stay uncovered
        self.timeout = float(os.environ.get("IRONXL_ENGINE_TIMEOUT", 600))
        self.expired: set[int] = set()
        self.procs = []
        try:
            for _ in range(size):
                self.procs.append(subprocess.Popen(
                    [sys.executable, *WORKER], stdin=subprocess.PIPE,
                    stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, env=env, cwd=root))
        except Exception:
            self.close()
            raise
        self.size = len(self.procs)
        self.peaks: dict[int, float] = {}

    def _expire(self, proc) -> None:
        self.expired.add(proc.pid)
        proc.kill()

    def map(self, jobs):
        """Yield (job, results, error) as workers finish; one thread feeds each worker."""
        todo: queue.Queue = queue.Queue()
        for j in jobs:
            todo.put(j)
        done: queue.Queue = queue.Queue()

        def feed(proc):
            while True:
                try:
                    job = todo.get_nowait()
                except queue.Empty:
                    return
                timer = threading.Timer(self.timeout, self._expire, args=(proc,))
                timer.start()
                try:
                    _send(proc.stdin, job)
                    status, payload = _recv(proc.stdout)
                    if status == "ok":
                        results, peak = payload
                        self.peaks[proc.pid] = max(self.peaks.get(proc.pid, 0.0), peak)
                        done.put((job, results, None))
                    else:
                        done.put((job, None, payload))
                except Exception as exc:          # worker died or was ended: fail this job, leave the rest
                    done.put((job, None, f"no result within {self.timeout:g} s" if proc.pid in self.expired
                              else type(exc).__name__))
                    return
                finally:
                    timer.cancel()

        threads = [threading.Thread(target=feed, args=(p,), daemon=True) for p in self.procs]
        for t in threads:
            t.start()
        for _ in range(len(jobs)):
            while True:
                try:
                    yield done.get(timeout=1.0)
                    break
                except queue.Empty:
                    if not any(t.is_alive() for t in threads) and done.empty():
                        # every worker is gone; whatever is left was never evaluated
                        while True:
                            try:
                                job = todo.get_nowait()
                            except queue.Empty:
                                return
                            yield job, None, "no worker left"

    def close(self) -> None:
        for p in self.procs:
            try:
                p.stdin.close()
            except Exception:
                pass
        for p in self.procs:
            try:
                p.wait(timeout=10)
            except Exception:
                p.kill()
                p.wait()

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()


# --- driver ----------------------------------------------------------------------------------------
def _workers(n_formulas: int) -> int:
    env = os.environ.get("IRONXL_ENGINE_WORKERS")
    if env and env.isdigit():
        return max(1, int(env))
    if n_formulas < PARALLEL_MIN:
        return 1
    return max(1, min(8, (os.cpu_count() or 2) - 1))


def _complete(idx: _Index, job: dict, bounds: list, memo: dict | None = None) -> str | None:
    """Every non-empty cell inside the engine-requested ranges must have been supplied.

    ``memo`` caches the answer for a range within one job (the supplied values are per job)."""
    supplied = job["values"]
    for b in bounds:
        sheet_u, r1, c1, r2, c2 = b
        sheet = idx.upper.get(sheet_u)
        if sheet is None:
            continue
        if r1 == r2 and c1 == c2:            # one cell: a direct lookup instead of a range walk
            ci = idx.model.by_name[sheet].cells.get((r1, c1))
            if ci is not None and ci.kind != "blank" and (sheet_u, r1, c1) not in supplied:
                return f"engine read {sheet}!{cell_name(r1, c1)}, which was not supplied"
            continue
        if memo is not None and b in memo:
            gap = memo[b]
        else:
            gap = None
            for r, c in idx.cells_in(sheet, r1, c1, r2, c2):
                if (sheet_u, r, c) not in supplied:
                    gap = f"engine read {sheet}!{cell_name(r, c)}, which was not supplied"
                    break
            if memo is not None:
                memo[b] = gap
        if gap:
            return gap
    return None


def _absorb(idx: _Index, job: dict, results: list, values: dict, uncovered: dict) -> None:
    """Each result of a job into ``values``, or into ``uncovered`` when the engine failed or read an unsupplied
    cell."""
    memo: dict = {}
    for s, r, c, v, bounds, err in results:
        gap = err or _complete(idx, job, bounds, memo)
        if gap:
            uncovered[(s, r, c)] = gap
        else:
            values[(s, r, c)] = v


def run_local(model, keys, lock, stats: dict | None = None) -> tuple[dict, dict, float, str]:
    """Recompute the given formula cells. Returns (values, uncovered reasons, seconds, mode description).
    ``stats`` (optional) receives ``worker_peak_mb``: the summed peak memory of the worker processes."""
    t0 = time.time()
    keys = list(keys)
    jobs, uncovered, idx = build_jobs(model, keys)
    values: dict = {}
    nw = _workers(len(keys))

    mode = "local consistency, in-process"
    pool = None
    if nw > 1 and len(jobs) > 1:
        try:
            pool = _WorkerPool(min(nw, len(jobs)))
            mode = f"local consistency, {pool.size} worker processes"
        except Exception:
            pool = None
    if pool is None:
        with lock:
            for job in jobs:
                _absorb(idx, job, eval_job(job), values, uncovered)
    else:
        with pool:
            for job, results, err in pool.map(jobs):
                if err:                   # a worker failed: nothing in that job is covered
                    for s, r, c, _f in job["cells"]:
                        uncovered[(s, r, c)] = f"worker failed: {err}"
                else:
                    _absorb(idx, job, results, values, uncovered)
        if stats is not None:
            stats["worker_peak_mb"] = round(sum(pool.peaks.values()), 1)
    return values, uncovered, time.time() - t0, mode


def run_arrays(model, keys, lock) -> tuple[dict, dict, float]:
    """Recompute array formulas from their precedents' stored values, each at the size of its own result.

    Returns ({anchor: (rows, cols, values)}, uncovered reasons, seconds). Evaluated in-process."""
    t0 = time.time()
    jobs, uncovered, idx = build_jobs(model, list(keys), arrays=True)
    out: dict = {}
    with lock:
        for job in jobs:
            _absorb(idx, job, eval_job(job), out, uncovered)
    return {k: v[1:] for k, v in out.items()}, uncovered, time.time() - t0


if __name__ == "__main__":
    _serve()
