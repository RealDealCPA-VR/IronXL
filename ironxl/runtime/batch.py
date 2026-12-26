"""Autonomous batch execution.

A manifest lists jobs (blueprint + data [+ period, history]). Each job is planned, recreated and verified in
its own staging directory, then routed by outcome:

    <out>/verified/<job>.xlsx     certified results
    <out>/review/<job>.xlsx       drafts (only for jobs with allow_partial) - never certified
    <out>/rejected/<job>/         failed verification, blocked plans, errors - with the evidence

Guarantees
* isolation    - every job runs in a private staging directory; nothing is written to a shared name.
* idempotency  - a job's key hashes the bytes of its blueprint and inputs, its parameters and the engine
                 version. A job already completed with the same key, whose routed output still has the
                 recorded hash, is not run again.
* checkpoints  - an append-only, fsync'd journal records each finished job; an interrupted batch resumes.
* concurrency  - jobs run in worker processes (``concurrency``).
* atomic mode  - with ``"atomic": true`` nothing is published unless every job verifies; otherwise all
                 staged results are rolled back into ``.ironxl-batch/rolled-back/<run>``.
* containment  - every path in the manifest must resolve inside the manifest's workspace.
"""
from __future__ import annotations

import concurrent.futures as cf
import hashlib
import json
import os
import shutil
import time
import uuid
from pathlib import Path

from .. import errors as E
from ..adapters.package import sha256_file as _sha
from ..version import __version__
from .api import _contained

STATES = ("verified", "review", "rejected")


def load_manifest(path: str | Path) -> dict:
    mp = Path(path).resolve()
    m = json.loads(mp.read_text(encoding="utf-8"))
    if not isinstance(m, dict) or not isinstance(m.get("jobs"), list) or not m["jobs"]:
        raise E.InvalidInputError("batch manifest needs a non-empty 'jobs' list")
    unknown = set(m) - {"workspace", "out", "concurrency", "atomic", "jobs", "backends"}
    if unknown:
        raise E.InvalidInputError(f"unknown manifest keys {sorted(unknown)}")
    root = (mp.parent / m.get("workspace", ".")).resolve()
    jobs, seen = [], set()
    for j in m["jobs"]:
        jid = str(j.get("id", ""))
        if not jid or not all(ch.isalnum() or ch in "-_." for ch in jid) or jid in seen:
            raise E.InvalidInputError(f"job ids must be unique and use [A-Za-z0-9-_.]: {jid!r}")
        seen.add(jid)
        bad = set(j) - {"id", "blueprint", "data", "period", "history", "allow_partial"}
        if bad:
            raise E.InvalidInputError(f"job {jid}: unknown keys {sorted(bad)}")
        if not isinstance(j.get("data"), list):
            raise E.InvalidInputError(f"job {jid}: 'data' must be a list of files")
        jobs.append({
            "id": jid,
            "blueprint": str(_contained(j["blueprint"], root, "blueprint")),
            "data": [str(_contained(d, root, "data")) for d in j["data"]],
            "period": str(j["period"]) if j.get("period") is not None else None,
            "history": {str(y): [str(_contained(f, root, "history")) for f in (fs if isinstance(fs, list) else [fs])]
                        for y, fs in (j.get("history") or {}).items()},
            "allow_partial": bool(j.get("allow_partial", False)),
        })
    out = _contained(m.get("out", "out"), root, "out")
    if m.get("backends") is not None and not isinstance(m["backends"], list):
        raise E.InvalidInputError("'backends' must be a list of engine names")
    return {"root": str(root), "out": str(out), "concurrency": max(1, int(m.get("concurrency", os.cpu_count() or 1))),
            "atomic": bool(m.get("atomic", False)), "backends": m.get("backends"), "jobs": jobs}


def job_key(job: dict, backends: list | None = None) -> str:
    """A result verified by other engines is not a result of this run: the engines are part of the key."""
    h = hashlib.sha256()
    h.update(f"ironxl/{__version__}\0{job['period']}\0{job['allow_partial']}\0".encode())
    h.update(json.dumps(sorted(backends) if backends is not None else None).encode())
    h.update(_sha(Path(job["blueprint"])).encode())
    for d in job["data"]:
        h.update(b"\0data\0" + _sha(Path(d)).encode())
    for y in sorted(job["history"]):
        for f in job["history"][y]:
            h.update(f"\0hist{y}\0".encode() + _sha(Path(f)).encode())
    return h.hexdigest()


def _journal(out: Path) -> Path:
    return out / ".ironxl-batch" / "journal.jsonl"


def _read_journal(out: Path) -> dict[str, dict]:
    done = {}
    jp = _journal(out)
    if jp.exists():
        for line in jp.read_text(encoding="utf-8").splitlines():
            try:
                e = json.loads(line)
            except json.JSONDecodeError:
                continue            # a torn final line from a crash: ignored, the job reruns
            done[e["id"]] = e
    return done


def _append(out: Path, entry: dict) -> None:
    jp = _journal(out)
    jp.parent.mkdir(parents=True, exist_ok=True)
    with open(jp, "a", encoding="utf-8") as f:
        f.write(json.dumps(entry, sort_keys=True) + "\n")
        f.flush()
        os.fsync(f.fileno())


def _run_job(job: dict, staging: str, root: str, backends) -> dict:
    """Runs in a worker process. Returns a JSON-able outcome; never raises."""
    from . import api
    from ..writer.recreate import ReviewRequiredError
    t0 = time.time()
    sd = Path(staging)
    sd.mkdir(parents=True, exist_ok=True)
    res = {"id": job["id"], "staging": staging, "status": "rejected", "reason": "", "report": None,
           "output": None}
    try:
        p = api.plan(job["blueprint"], job["data"], period=job["period"], out=sd / "plan.json",
                     history=job["history"] or None)
        res["plan_status"] = p.status
        if p.status == "blocked":
            res["reason"] = "plan blocked: " + "; ".join(e.message for e in p.exceptions
                                                        if e.severity == "blocking")[:500]
            return res
        if p.status == "review" and not job["allow_partial"]:
            res["needs_review"] = True
            res["reason"] = "plan requires review (job does not allow partial results)"
            res["exceptions"] = [e.message for e in p.exceptions if e.severity in ("blocking", "review")][:20]
            return res
        out = sd / f"{job['id']}.xlsx"
        r = api.recreate(sd / "plan.json", out, allow_partial=job["allow_partial"], workspace=root,
                         report_out=sd / f"{job['id']}.report.json", backends=backends)
        res["status"] = "verified" if r.report.status == "verified" else "review"
        res["output"] = str(out)
        res["report"] = str(sd / f"{job['id']}.report.json")
        res["statuses"] = r.report.statuses
    except (E.VerificationError, ReviewRequiredError) as exc:
        res["needs_review"] = isinstance(exc, ReviewRequiredError)     # not a failure: rejected only for review
        res["reason"] = str(exc)[:500]
        q = (exc.details or {}).get("quarantine")
        if q:
            res["output"] = q
    except E.IronXLError as exc:
        res["reason"] = f"{exc.code}: {exc}"[:500]
    except Exception as exc:  # a worker crash is a rejected job, never a success
        res["reason"] = f"internal error: {type(exc).__name__}: {exc}"[:500]
    res["seconds"] = round(time.time() - t0, 2)
    return res


def run_batch(manifest: str | Path, *, concurrency: int | None = None, executor: str = "process") -> dict:
    m = load_manifest(manifest)
    out = Path(m["out"])
    for d in STATES:
        (out / d).mkdir(parents=True, exist_ok=True)
    run_id = "batch-" + uuid.uuid4().hex[:10]
    stage_root = out / ".ironxl-batch" / "staging" / run_id
    journal = _read_journal(out)
    summary = {"run_id": run_id, "jobs": [], "counts": {"verified": 0, "review": 0, "rejected": 0, "skipped": 0},
               "atomic": m["atomic"], "published": True}

    results: list[dict] = []

    def finished(r: dict) -> None:
        results.append(r)
        if not m["atomic"]:
            _publish(out, r)
            _append(out, r)

    todo = []
    for job in m["jobs"]:
        try:
            key = job_key(job, m["backends"])
        except OSError as exc:        # an input that cannot be read rejects that job only
            finished({"id": job["id"], "staging": str(stage_root / job["id"]), "status": "rejected", "key": None,
                      "reason": f"input not readable: {exc}"[:500], "report": None, "output": None})
            continue
        prev = journal.get(job["id"])
        if prev and prev.get("key") == key and prev.get("final") and Path(prev["final"]).exists() \
                and _sha(Path(prev["final"])) == prev.get("final_sha256") and not m["atomic"]:
            summary["counts"]["skipped"] += 1
            summary["jobs"].append({**prev, "skipped": True})
            continue
        todo.append((job, key))

    workers = concurrency or m["concurrency"]
    if executor == "thread" or workers == 1:
        pool = cf.ThreadPoolExecutor(max_workers=workers)
    else:
        pool = cf.ProcessPoolExecutor(max_workers=workers)
    with pool:
        futs = {pool.submit(_run_job, job, str(stage_root / job["id"]), m["root"], m["backends"]): (job, key)
                for job, key in todo}
        for f in cf.as_completed(futs):
            job, key = futs[f]
            r = f.result()
            r["key"] = key
            finished(r)

    if m["atomic"]:
        if results and all(r["status"] == "verified" for r in results):
            for r in results:
                _publish(out, r)
                _append(out, r)
        else:
            rb = out / ".ironxl-batch" / "rolled-back" / run_id
            rb.mkdir(parents=True, exist_ok=True)
            for r in results:
                r["rolled_back"] = True
                r["final"] = None
                if Path(r["staging"]).exists():
                    shutil.move(r["staging"], rb / r["id"])
            summary["published"] = False
            summary["rolled_back_to"] = str(rb)
    for r in results:
        summary["counts"][r["status"]] += 1
        summary["jobs"].append(r)
    shutil.rmtree(stage_root, ignore_errors=True)
    summary["jobs"].sort(key=lambda r: r["id"])
    (out / ".ironxl-batch" / f"{run_id}.summary.json").write_text(json.dumps(summary, indent=2, default=str),
                                                                  encoding="utf-8")
    return summary


def _publish(out: Path, r: dict) -> None:
    """Route a finished job. Existing results of the same job are replaced only by a newer run of it."""
    st = r["status"]
    if st in ("verified", "review") and r.get("output"):
        dst = out / st / f"{r['id']}.xlsx"
        _clear(out, r["id"], st)
        os.replace(r["output"], dst)
        if r.get("report"):
            os.replace(r["report"], out / st / f"{r['id']}.report.json")
        r["final"] = str(dst)
        r["final_sha256"] = _sha(dst)
    else:
        dst = out / "rejected" / r["id"]
        if dst.exists():
            shutil.rmtree(dst)
        if Path(r["staging"]).exists():
            shutil.move(r["staging"], dst)
        (dst).mkdir(parents=True, exist_ok=True)
        (dst / "reason.txt").write_text(r.get("reason") or "", encoding="utf-8")
        _clear(out, r["id"], "rejected")
        r["final"] = None


def _clear(out: Path, job_id: str, keep: str) -> None:
    """A job lives in exactly one place: its results in every other state are removed."""
    for st in set(STATES) - {keep}:
        if st == "rejected":
            shutil.rmtree(out / st / job_id, ignore_errors=True)
        else:
            for name in (f"{job_id}.xlsx", f"{job_id}.report.json"):
                (out / st / name).unlink(missing_ok=True)


__all__ = ["run_batch", "load_manifest", "job_key"]
