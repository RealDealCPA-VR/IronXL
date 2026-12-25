"""P0 regressions: plan integrity, verified-only promotion, structural collisions."""
import json

import generator as G
import openpyxl
import pytest

import ironxl
from ironxl.ir.plan_integrity import PlanIntegrityError, seal
from ironxl.runtime import api


# ---- plan integrity ----------------------------------------------------------------------------------
@pytest.fixture
def plan_file(tmp_path, amended, data2026):
    pf = tmp_path / "plan.json"
    ironxl.plan(amended, [data2026["tb_full"], data2026["monthly"]], period="2026", out=pf)
    return pf


def _edit(pf, fn):
    d = json.loads(pf.read_text())
    fn(d)
    pf.write_text(json.dumps(d))


def test_modified_plan_is_rejected_on_load(tmp_path, plan_file):
    def bump(d):
        op = next(o for o in d["operations"] if o["op"] == "set_value" and o["type"] == "number")
        op["value"] = str(int(float(op["value"])) + 1)
    _edit(plan_file, bump)
    with pytest.raises(PlanIntegrityError, match="seal"):
        ironxl.load_plan(plan_file)
    with pytest.raises(PlanIntegrityError):
        ironxl.recreate(plan_file, tmp_path / "x.xlsx")
    assert not (tmp_path / "x.xlsx").exists()


def test_malformed_plan_is_rejected(tmp_path, plan_file):
    _edit(plan_file, lambda d: d["operations"].append({"op": "run_macro", "name": "Auto_Open"}))
    with pytest.raises(PlanIntegrityError, match="unknown operation"):
        ironxl.load_plan(plan_file)
    _edit(plan_file, lambda d: d.__setitem__("surprise", 1))
    with pytest.raises(PlanIntegrityError):
        ironxl.load_plan(plan_file)


def test_resealed_forgery_is_rejected_by_rederivation(tmp_path, plan_file):
    """A forger who recomputes the seal still cannot execute operations the planner would not produce."""
    p = ironxl.load_plan(plan_file)
    op = next(o for o in p.operations if o["op"] == "set_value" and o["type"] == "number")
    op["value"] = "999999"
    p.status = "ready"
    seal(p)
    plan_file.write_text(json.dumps(ironxl.ir.schema.to_jsonable(p)))
    assert ironxl.load_plan(plan_file).plan_id == p.plan_id          # seal is internally consistent ...
    with pytest.raises(PlanIntegrityError, match="does not match what the planner derives"):
        ironxl.recreate(plan_file, tmp_path / "forged.xlsx")         # ... but it is not what the planner derives
    assert not (tmp_path / "forged.xlsx").exists()


def test_paths_embedded_in_plan_are_confined_to_workspace(tmp_path, plan_file):
    ws = tmp_path / "ws"
    ws.mkdir()
    (ws / "plan.json").write_text(plan_file.read_text())   # its blueprint/input paths point outside ws
    with pytest.raises(PlanIntegrityError, match="outside the workspace"):
        api.recreate(ws / "plan.json", ws / "out.xlsx", workspace=ws)


def test_unverified_output_is_never_published(tmp_path, plan_file, monkeypatch):
    from ironxl.ir.schema import Check, Report

    def failing(path, plan, bundle, **kw):
        return Report(status="failed", checks=[Check("x", "forced", "fail")])
    monkeypatch.setattr(api, "_verify", failing)
    out = tmp_path / "final.xlsx"
    with pytest.raises(ironxl.errors.VerificationError):
        ironxl.recreate(plan_file, out)
    assert not out.exists()
    q = list((tmp_path / ".ironxl-quarantine").glob("final.*.xlsx"))
    assert len(q) == 1
    assert not list(tmp_path.glob(".final.xlsx.*staging*"))


def test_verified_output_is_promoted_with_report(tmp_path, plan_file):
    out = tmp_path / "final.xlsx"
    res = ironxl.recreate(plan_file, out)
    assert out.exists() and res.report.status == "verified"
    assert json.loads((tmp_path / "final.xlsx.report.json").read_text())["status"] == "verified"


# ---- 2-D occupancy / structural collisions ----------------------------------------------------------
def _sbs_plan(tmp_path, *, below: bool, accounts, rates=True):
    ref = G.side_by_side(tmp_path / "sbs.xlsx", side_below=below)
    bp = tmp_path / "sbs.ixl"
    b = ironxl.learn(ref, out=bp)
    acc = next(r.id for r in b.blueprint.regions if r.col_lo == 1)
    ironxl.amend(bp, {"region_policies": {acc: {"expansion": "authorized", "absence": "remove"}}})
    data = [G.write_csv(tmp_path / "accounts.csv", ["Account", "Amount"], accounts)]
    if rates:
        data.append(G.write_csv(tmp_path / "rates.csv", ["Code", "Rate"],
                                [[f"R{j + 1:02d}", round(0.01 * (j + 1), 2)] for j in range(9)]))
    return ironxl.plan(bp, data)


BASE = [["Cash", 1100], ["Receivables", 2600], ["Inventory", 4300], ["Prepaids", 310], ["Equipment", 9100],
        ["Deposits", 160]]


def test_delete_rows_shared_with_side_table_is_blocked(tmp_path):
    p = _sbs_plan(tmp_path, below=False, accounts=[r for r in BASE if r[0] != "Inventory"])
    assert p.status == "blocked"
    col = [e for e in p.exceptions if e.kind == "structural_collision"]
    assert col and any("Data!E4" in r for r in col[0].refs), col


def test_insert_splitting_side_table_is_blocked(tmp_path):
    p = _sbs_plan(tmp_path, below=False, accounts=BASE + [["Software", 700]])
    assert p.status == "blocked"
    assert any(e.kind == "structural_collision" for e in p.exceptions)


def test_same_edits_allowed_when_tables_do_not_share_rows(tmp_path):
    accounts = [r for r in BASE if r[0] != "Inventory"] + [["Software", 700]]
    p = _sbs_plan(tmp_path, below=True, accounts=accounts)
    assert not any(e.kind == "structural_collision" for e in p.exceptions)
    assert p.status == "ready", [e.message for e in p.exceptions]
    dele = next(o for o in p.operations if o["op"] == "delete_rows")
    assert [c["cell"] for c in dele["authorized_cells"]] == ["Data!A4", "Data!B4"]
    res = ironxl.recreate(p, tmp_path / "out.xlsx")
    assert res.report.status == "verified", res.report.human()
    ws = openpyxl.load_workbook(res.output_path)["Data"]
    rates = [(ws.cell(r, 5).value, ws.cell(r, 6).value) for r in range(12, 22)]
    assert rates[0] == ("Code", "Rate") and rates[1] == ("R01", 0.01) and rates[-1] == ("R09", 0.09)
