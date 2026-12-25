"""P0 mapping safety: no evidence-free bindings, semantic compatibility, ambiguity, composite identity."""
import itertools

import generator as G
import pytest
from hypothesis import given, settings, strategies as st
from openpyxl import Workbook

import ironxl
from ironxl.mapping.matcher import assign


def _tb_rows(**kw):
    return G.tb_2026_rows(include_insurance=True, **kw)


def _plan(amended, tmp_path, header, rows, extra=None, period="2026"):
    tb = G.write_csv(tmp_path / "tb.csv", header, rows)
    mon = G.write_csv(tmp_path / "monthly.csv", *G.monthly_2026_rows())
    return ironxl.plan(amended, [tb, mon] + (extra or []), period=period)


def _tb_binding(p):
    return next((b for b in p.bindings if b.region_id.startswith("tb-")), None)


def test_only_remaining_numeric_column_is_not_bound_without_evidence(tmp_path, amended):
    hdr, rows = _tb_rows()
    p = _plan(amended, tmp_path, ["q7", "account_name", "category"], rows)
    b = _tb_binding(p)
    assert b is not None and "balance" not in b.field_map
    ex = [e for e in p.exceptions if e.kind == "missing_field" and "balance" in e.id]
    assert ex and ex[0].proposal["candidates"] == ["q7"]
    assert p.status != "ready"


def test_equally_plausible_columns_are_ambiguous(tmp_path, amended):
    hdr, rows = _tb_rows()
    p = _plan(amended, tmp_path, ["amount", "account_name", "category", "amt"],
              [r + [r[0]] for r in rows])
    assert any(e.kind == "ambiguous_binding" and "balance" in e.id for e in p.exceptions)
    assert "balance" not in _tb_binding(p).field_map


@pytest.mark.parametrize("col,why", [("amount EUR", "currency"), ("amount (000s)", "scale"),
                                     ("amount 2025", "target period")])
def test_semantically_incompatible_columns_are_rejected(tmp_path, amended, col, why):
    hdr, rows = _tb_rows()
    p = _plan(amended, tmp_path, [col, "account_name", "category"], rows)
    assert "balance" not in _tb_binding(p).field_map
    ex = next(e for e in p.exceptions if e.kind == "missing_field" and "balance" in e.id)
    assert why in ex.proposal["rejected"][col]


def test_approved_binding_overrides_evidence(tmp_path, amended):
    b = ironxl.runtime.api._bundle(amended)[0]
    tb = next(r.id for r in b.blueprint.regions if r.sheet == "TB")
    ironxl.amend(amended, {"field_bindings": {tb: {"balance": "q7"}}})
    hdr, rows = _tb_rows()
    p = _plan(amended, tmp_path, ["q7", "account_name", "category"], rows)
    assert _tb_binding(p).field_map["balance"] == "q7"


def test_two_tables_matching_one_region_equally_are_not_bound(tmp_path, amended):
    hdr, rows = _tb_rows()
    other = G.write_csv(tmp_path / "tb_copy.csv", hdr, rows)
    p = _plan(amended, tmp_path, hdr, rows, extra=[other])
    assert _tb_binding(p) is None
    assert any(e.kind == "ambiguous_binding" and e.id.startswith("ambiguous-table-tb") for e in p.exceptions)


def _dup_workbook(path, with_group=True):
    wb = Workbook()
    ws = wb.active
    ws.title = "TB"
    ws.append(["Account", "Type", "Balance"] if with_group else ["Account", "Balance"])
    rows = [("Sales", "Revenue", 100), ("Other", "Revenue", 10), ("Rent", "Expense", 50), ("Other", "Expense", 5)]
    for a, t, v in rows:
        ws.append([a, t, v] if with_group else [a, v])
    col = "C" if with_group else "B"
    ws.append(["Total", None, f"=SUM({col}2:{col}5)"] if with_group else ["Total", f"=SUM({col}2:{col}5)"])
    wb.save(path)
    return path


def test_duplicate_keys_use_composite_identity(tmp_path):
    ref = _dup_workbook(tmp_path / "dup.xlsx")
    b = ironxl.learn(ref, out=tmp_path / "dup.ixl")
    reg = b.blueprint.regions[0]
    data = G.write_csv(tmp_path / "d.csv", ["Account", "Type", "Balance"],
                       [["Sales", "Revenue", 120], ["Other", "Expense", 7], ["Other", "Revenue", 11],
                        ["Rent", "Expense", 55]])
    p = ironxl.plan(tmp_path / "dup.ixl", [data])
    assert p.bindings[0].identity == [reg.group_field, "key"]
    written = {o["cell"]: o["value"] for o in p.operations if o["op"] == "set_value" and o["col"] == 3}
    assert written == {"C2": "120", "C3": "11", "C4": "55", "C5": "7"}
    assert p.status == "ready", [e.message for e in p.exceptions]


def test_duplicate_keys_without_distinguishing_field_are_never_filled(tmp_path):
    ref = _dup_workbook(tmp_path / "dup2.xlsx", with_group=False)
    ironxl.learn(ref, out=tmp_path / "dup2.ixl")
    data = G.write_csv(tmp_path / "d.csv", ["Account", "Balance"],
                       [["Sales", 120], ["Other", 7], ["Rent", 55]])
    p = ironxl.plan(tmp_path / "dup2.ixl", [data])
    assert any(e.kind == "ambiguous_target" for e in p.exceptions)
    vals = {o["cell"]: (o["type"], o["value"]) for o in p.operations if o["op"] == "set_value" and o["col"] == 2}
    assert vals["B3"] == ("blank", None) and vals["B5"] == ("blank", None)   # both 'Other' rows left unknown
    assert vals["B2"] == ("number", "120")
    assert p.status != "ready"


def test_composite_identity_rule_with_extra_field(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Ledger"
    ws.append(["Account", "Entity", "Amount"])
    for a, e, v in [("Cash", "US", 10), ("Cash", "UK", 20), ("Rent", "US", 5), ("Rent", "UK", 6)]:
        ws.append([a, e, v])
    ws.append(["Total", None, "=SUM(C2:C5)"])
    wb.save(tmp_path / "l.xlsx")
    b = ironxl.learn(tmp_path / "l.xlsx", out=tmp_path / "l.ixl")
    reg = b.blueprint.regions[0]
    ent = next(f.id for f in reg.fields if f.col == 2)
    ironxl.amend(tmp_path / "l.ixl", {"key_fields": {reg.id: [ent, "key"]},
                                      "field_bindings": {reg.id: {ent: "entity"}}})
    data = G.write_csv(tmp_path / "d.csv", ["account", "entity", "amount"],
                       [["Rent", "UK", 66], ["Cash", "US", 11], ["Cash", "UK", 22], ["Rent", "US", 55]])
    p = ironxl.plan(tmp_path / "l.ixl", [data])
    written = {o["cell"]: o["value"] for o in p.operations if o["op"] == "set_value" and o["col"] == 3}
    assert written == {"C2": "11", "C3": "22", "C4": "55", "C5": "66"}, [e.message for e in p.exceptions]


@settings(max_examples=60, deadline=None)
@given(st.integers(1, 4), st.integers(1, 5), st.data())
def test_assignment_is_optimal(n, m, data):
    scores = [[data.draw(st.one_of(st.just(float("-inf")), st.floats(0, 1))) for _ in range(m)] for _ in range(n)]
    got = assign(scores)
    used = [j for j in got if j is not None]
    assert len(used) == len(set(used))
    assert all(j is None or scores[i][j] != float("-inf") for i, j in enumerate(got))
    total = sum(scores[i][j] for i, j in enumerate(got) if j is not None)
    best = 0.0
    for perm in itertools.permutations(list(range(m)) + [None] * n, n):
        js = [j for j in perm if j is not None]
        if len(js) != len(set(js)) or any(j is not None and scores[i][j] == float("-inf") for i, j in enumerate(perm)):
            continue
        best = max(best, sum(scores[i][j] for i, j in enumerate(perm) if j is not None))
    assert total == pytest.approx(best)


@pytest.mark.parametrize("auto_accept", [0.8, 0.9, 0.99])
def test_exact_header_with_a_competing_synonym_is_ambiguous_at_any_threshold(tmp_path, amended, monkeypatch,
                                                                              auto_accept):
    """Regression: rivals were drawn from threshold-filtered scores, so raising auto_accept hid them."""
    from ironxl.mapping import matcher
    monkeypatch.setattr(matcher, "calibration", lambda: {"auto_accept": auto_accept, "margin": 0.2,
                                                         "table_margin": 0.15})
    hdr, rows = _tb_rows()
    p = _plan(amended, tmp_path, ["balance", "account_name", "category", "amount"], [r + [r[0]] for r in rows])
    assert "balance" not in _tb_binding(p).field_map
    assert any(e.kind == "ambiguous_binding" and "balance" in e.id for e in p.exceptions)


def test_shipped_calibration_is_measured_and_safe():
    import json
    from pathlib import Path
    from ironxl.mapping import matcher
    cal = json.loads(Path(matcher.__file__).with_name("calibration.json").read_text())
    assert cal["source"].startswith("benchmarks/calibrate.py")
    assert cal["calibration_split"]["wrong"] == 0 and cal["held_out"]["wrong"] == 0
    assert cal["held_out"]["cases"] >= 200
    assert matcher.calibration()["auto_accept"] == cal["auto_accept"]
