"""Batch execution: routing, idempotent resume, atomic rollback, containment, process isolation."""
from __future__ import annotations

import json
import shutil

import pytest

import generator as G
import ironxl
from conftest import section10_rules
from ironxl.ir.plan_integrity import PlanIntegrityError
from ironxl.runtime.batch import run_batch


@pytest.fixture
def ws(tmp_path):
    ref = G.annual_report(tmp_path / "reference.xlsx")
    ironxl.learn(ref, out=tmp_path / "raw.ixl")
    shutil.copyfile(tmp_path / "raw.ixl", tmp_path / "approved.ixl")
    (tmp_path / "rules.json").write_text(json.dumps(section10_rules(tmp_path / "approved.ixl")))
    ironxl.amend(tmp_path / "approved.ixl", tmp_path / "rules.json")
    G.write_csv(tmp_path / "tb.csv", *G.tb_2026_rows(include_insurance=True))
    G.write_csv(tmp_path / "m.csv", *G.monthly_2026_rows())
    return tmp_path


def _manifest(ws, jobs, **kw):
    m = {"out": "out", "concurrency": 2, "jobs": jobs, **kw}
    (ws / "batch.json").write_text(json.dumps(m))
    return ws / "batch.json"


JOBS = [
    {"id": "ready", "blueprint": "approved.ixl", "data": ["tb.csv", "m.csv"], "period": "2026"},
    {"id": "draft", "blueprint": "raw.ixl", "data": ["tb.csv", "m.csv"], "period": "2026", "allow_partial": True},
    {"id": "needs-review", "blueprint": "raw.ixl", "data": ["tb.csv", "m.csv"], "period": "2026"},
]


def test_routing_and_idempotent_resume(ws):
    s = run_batch(_manifest(ws, JOBS), executor="thread")
    assert s["counts"] == {"verified": 1, "review": 1, "rejected": 1, "skipped": 0}
    assert (ws / "out/verified/ready.xlsx").exists() and (ws / "out/verified/ready.report.json").exists()
    assert (ws / "out/review/draft.xlsx").exists()
    assert not (ws / "out/verified/draft.xlsx").exists()
    assert "review" in (ws / "out/rejected/needs-review/reason.txt").read_text()
    # resume: unchanged jobs with intact outputs are not run again
    s2 = run_batch(_manifest(ws, JOBS), executor="thread")
    assert s2["counts"]["skipped"] == 2 and s2["counts"]["rejected"] == 1
    # changing an input reruns exactly the affected jobs
    G.write_csv(ws / "m.csv", *G.monthly_2026_rows())
    with open(ws / "m.csv", "a") as f:
        f.write("\n")
    s3 = run_batch(_manifest(ws, JOBS), executor="thread")
    assert s3["counts"]["skipped"] == 0
    # a tampered routed output is not trusted as a checkpoint
    (ws / "out/verified/ready.xlsx").write_bytes(b"tampered")
    s4 = run_batch(_manifest(ws, JOBS[:1]), executor="thread")
    assert s4["counts"] == {"verified": 1, "review": 0, "rejected": 0, "skipped": 0}


def test_atomic_batch_rolls_back_unless_all_verified(ws):
    s = run_batch(_manifest(ws, JOBS[:2], atomic=True), executor="thread")
    assert s["published"] is False
    assert not (ws / "out/verified/ready.xlsx").exists() and not (ws / "out/review/draft.xlsx").exists()
    assert (ws / "out/.ironxl-batch/rolled-back" / s["run_id"] / "ready").exists()
    s = run_batch(_manifest(ws, JOBS[:1], atomic=True), executor="thread")
    assert s["published"] is True and (ws / "out/verified/ready.xlsx").exists()


def test_paths_confined_to_workspace(ws):
    with pytest.raises(PlanIntegrityError):
        run_batch(_manifest(ws, [{"id": "x", "blueprint": "../evil.ixl", "data": ["tb.csv"]}]))


def test_worker_processes(ws):
    s = run_batch(_manifest(ws, JOBS[:1] + [dict(JOBS[0], id="ready2")]), executor="process")
    assert s["counts"]["verified"] == 2


LOST = {"id": "lost", "blueprint": "approved.ixl", "data": ["missing.csv"], "period": "2026"}


def test_an_unreadable_input_rejects_only_its_job(ws):
    s = run_batch(_manifest(ws, [JOBS[0], LOST]), executor="thread")
    assert s["counts"] == {"verified": 1, "review": 0, "rejected": 1, "skipped": 0}
    assert "missing.csv" in (ws / "out/rejected/lost/reason.txt").read_text()


def test_batch_exit_code_is_4_for_a_failure_else_2_for_review(ws, capsys):
    from ironxl.runtime import cli
    # a job rejected only because it needs review is not a verification failure
    assert cli.main(["batch", str(_manifest(ws, [JOBS[0], JOBS[2]])), "--concurrency", "1"]) == 2
    assert cli.main(["batch", str(_manifest(ws, [JOBS[0], JOBS[2], LOST])), "--concurrency", "1"]) == 4
