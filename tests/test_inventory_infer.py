import hashlib

import generator as G

import ironxl
from ironxl.adapters.package import SafePackage
from ironxl.inventory.package import inventory_package


def test_inventory_counts_features_and_hidden_sheets(reference):
    inv = inventory_package(SafePackage.open(reference))
    f = inv.features
    assert f["worksheets"] == 4 and f["hidden_sheets"] == 1
    assert f["charts"] == 1 and f["defined_names"] == 3
    assert f["data_validations"] == 1 and f["conditional_formats"] == 1 and f["comments"] == 1
    assert not inv.broken_relationships and not inv.unknown_parts


def test_learn_never_mutates_reference(reference):
    before = hashlib.sha256(reference.read_bytes()).hexdigest()
    b = ironxl.learn(reference)
    assert hashlib.sha256(reference.read_bytes()).hexdigest() == before == b.blueprint.source.sha256


def test_regions_match_ground_truth(reference):
    bp = ironxl.learn(reference).blueprint
    got = {(r.sheet, r.kind, r.title if r.sheet == "Income Statement" else None): r for r in bp.regions}
    for key, exp in G.GROUND_TRUTH["regions"].items():
        k = (key[0], key[1], key[2] if len(key) > 2 else None)
        assert k in got, f"missing region {key}"
        r = got[k]
        assert (r.first_row, r.last_row) == (exp["first_row"], exp["last_row"])
        if exp.get("group"):
            assert r.group_field == exp["group"]
    opex = got[("Income Statement", "mirror", "Operating Expenses")]
    tb = got[("TB", "records", None)]
    assert opex.source_region == tb.id and opex.filter_values == ["Expense"]
    assert [s.formula for s in opex.summaries] == ["SUM(B16:B20)", "SUM(C16:C20)"]


def test_roles_match_ground_truth(reference):
    bp = ironxl.learn(reference).blueprint
    roles = {f"{c.sheet}!{c.ref}": c for c in bp.cells}
    for ref, role in G.GROUND_TRUTH["roles"].items():
        assert roles[ref].role == role, (ref, roles[ref].role, roles[ref].reason)
        assert roles[ref].reason and 0 < roles[ref].confidence <= 1


def test_period_and_invariants_inferred(reference):
    bp = ironxl.learn(reference).blueprint
    assert bp.period.reference == "2025" and bp.period.prior == "2024"
    assert {i.cells[0] for i in bp.invariants} == {"Controls!B3", "Controls!B4"}


def test_blueprint_is_deterministic(reference, tmp_path):
    a = ironxl.learn(reference).blueprint
    b = ironxl.learn(reference).blueprint
    assert a.semantic_hash == b.semantic_hash and a.blueprint_id == b.blueprint_id


def test_examples_distinguish_inputs_from_constants(tmp_path):
    from openpyxl import Workbook
    def book(path, v):
        wb = Workbook()
        ws = wb.active
        ws.title = "Calc"
        ws["A1"], ws["B1"] = "Tax rate", 0.21
        ws["A3"], ws["B3"] = "Units", v
        ws["A5"], ws["B5"] = "Result", "=B1*B3"
        wb.save(path)
        return path
    a, b = book(tmp_path / "a.xlsx", 100), book(tmp_path / "b.xlsx", 140)
    bp = ironxl.learn(a, examples=[str(b)]).blueprint
    roles = {c.ref: c.role for c in bp.cells if c.sheet == "Calc"}
    assert roles["B1"] == "constant" and roles["B3"] == "input"


def test_capability_matrix_lists_features(reference):
    caps = {c.feature: c.status for c in ironxl.learn(reference).blueprint.capabilities}
    assert caps["charts"] == "editable" and caps["hidden_sheets"] == "preserve-only"
