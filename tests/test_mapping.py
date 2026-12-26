"""Missing/new data gate: explicit zero, explicit null, missing, extra, duplicate, rename."""
import generator as G

import ironxl


def _plan(amended, tmp_path, rows, header=("amount", "account_name", "category"), period="2026"):
    tb = G.write_csv(tmp_path / "tb.csv", list(header), rows)
    mon = G.write_csv(tmp_path / "mon.csv", *G.monthly_2026_rows(9))
    return ironxl.plan(amended, [tb, mon], period=period)


BASE = [[1, "Sales Revenue", "Revenue"], [2, "Service Revenue", "Revenue"], [3, "Cost of Goods Sold", "COGS"],
        [4, "Rent", "Expense"], [5, "Salaries", "Expense"], [6, "Insurance", "Expense"], [7, "Utilities", "Expense"],
        [8, "Marketing", "Expense"]]


def _ops(plan, sheet="TB"):
    return {o["cell"]: o for o in plan.operations if o["op"] == "set_value" and o["sheet"] == sheet}


def test_complete_data_is_ready(amended, tmp_path):
    p = _plan(amended, tmp_path, BASE)
    assert p.status == "ready", [e.message for e in p.exceptions]
    assert _ops(p)["C7"]["value"] == "4"


def test_explicit_zero_is_a_fact(amended, tmp_path):
    rows = [r[:] for r in BASE]
    rows[6][0] = 0
    p = _plan(amended, tmp_path, rows)
    assert _ops(p)["C10"]["value"] == "0" and p.status == "ready"


def test_explicit_null_is_flagged_not_zeroed(amended, tmp_path):
    rows = [r[:] for r in BASE]
    rows[6][0] = ""
    p = _plan(amended, tmp_path, rows)
    assert _ops(p)["C10"]["type"] == "blank"
    assert any(e.kind == "missing_input" and "explicit null" in e.message for e in p.exceptions)
    assert p.status == "review"


def test_missing_record_never_copies_old_value(amended, tmp_path):
    rows = [r for r in BASE if r[1] != "Insurance"]
    p = _plan(amended, tmp_path, rows)
    assert _ops(p)["C9"]["type"] == "blank"
    assert "TB!C9" in p.expected["missing_cells"]
    assert any("Income Statement!B18" == c for c in p.incomplete)


def test_extra_unknown_category_is_quarantined(amended, tmp_path):
    rows = BASE + [[9, "Goodwill", "Intangibles"]]
    p = _plan(amended, tmp_path, rows)
    led = {e.key: e for e in p.ledger}
    assert led["Goodwill"].status == "quarantined" and p.status == "review"
    assert len(p.ledger) == len(rows) + 9          # every record accounted for (tb + monthly)


def test_duplicate_keys_conflict_and_block_the_cell(amended, tmp_path):
    rows = BASE + [[99, "Rent", "Expense"]]
    p = _plan(amended, tmp_path, rows)
    assert _ops(p)["C7"]["type"] == "blank"
    assert any(e.kind == "conflict" for e in p.exceptions)


def test_rename_without_alias_is_a_proposal_not_a_guess(bundle_path, tmp_path):
    rows = [r[:] for r in BASE]
    rows[3][1] = "Office Rent"
    p = _plan(bundle_path, tmp_path, rows)
    ex = next(e for e in p.exceptions if e.kind == "ambiguous")
    assert ex.proposal["alias"] == {"Office Rent": "Rent"}
    assert _ops(p)["C7"]["type"] == "blank"


def test_reordered_and_renamed_columns_bind_by_evidence(amended, tmp_path):
    rows = [[r[2], r[0], r[1]] for r in BASE]
    p = _plan(amended, tmp_path, rows, header=("Class", "Balance", "Line Item"))
    b = next(b for b in p.bindings if b.table == "tb")
    assert b.key_column == "Line Item" and b.group_column == "Class" and list(b.field_map.values()) == ["Balance"]


def test_json_and_records_sources(amended, tmp_path):
    recs = [{"account": r[1], "type": r[2], "balance": r[0]} for r in BASE]
    mon = [{"month": f"2026-{i:02d}", "revenue": 1, "expenses": 1} for i in range(1, 13)]
    p = ironxl.plan(amended, [{"name": "tb", "records": recs}, {"name": "mon", "records": mon}], period="2026")
    assert p.status == "ready", [e.message for e in p.exceptions if e.severity != "info"]
    assert sum(1 for e in p.ledger if e.status == "mapped") == 20
