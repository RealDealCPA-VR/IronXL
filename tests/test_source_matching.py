"""Source matching: long-format sources, one column per field, invoice-level keys, table evidence, messy sources."""
from decimal import Decimal

from openpyxl import Workbook

import ironxl
from ironxl.adapters.data import load_tables
from ironxl.ir.bundle import load_bundle
from ironxl.mapping.matcher import bind
from ironxl.mapping.normalize import column_rules, parse_number

MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
ACC = ["Sales", "Wages", "Rent"]


def _learn(tmp_path, sheets: dict, name="w"):
    wb = Workbook()
    wb.remove(wb.active)
    for title, rows in sheets.items():
        ws = wb.create_sheet(title)
        for r in rows:
            ws.append(r)
    wb.save(tmp_path / f"{name}.xlsx")
    ironxl.learn(tmp_path / f"{name}.xlsx", out=tmp_path / f"{name}.ixl")
    return tmp_path / f"{name}.ixl"


def _csv(path, text):
    path.write_text(text, encoding="utf-8")
    return path


def _rid(ixl, sheet):
    return next(r["id"] for r in ironxl.inspect(ixl)["regions"] if r["sheet"] == sheet and r["kind"] == "records")


def _fid(ixl, sheet, header):
    reg = next(r for r in ironxl.inspect(ixl)["regions"] if r["sheet"] == sheet and r["kind"] == "records")
    return next(f["id"] for f in reg["fields"] if f["header"] == header)


def _values(p, sheet):
    return {o["cell"]: o.get("value") for o in p.operations if o["op"] == "set_value" and o["sheet"] == sheet}


def _monthly(tmp_path, months=MON):
    rows = [["Monthly P&L FY2025"], [], ["Account"] + months + ["Total"]]
    last = chr(ord("A") + len(months))
    rows += [[a] + [100 * (i + 1) + j for j in range(len(months))] + [f"=SUM(B{i + 4}:{last}{i + 4})"]
             for i, a in enumerate(ACC)]
    return _learn(tmp_path, {"PL": rows})


# --- 1. long format, one column per field -----------------------------------------------------------------------
def test_a_long_format_source_is_never_summed_into_period_columns(tmp_path):
    ixl = _monthly(tmp_path)
    src = _csv(tmp_path / "pl.csv", "Account,Month,Amount\n" + "".join(
        f"{a},{m},{10 * i + j}\n" for i, a in enumerate(ACC) for j, m in enumerate(MON)))
    p = ironxl.plan(ixl, [src], period="2026")
    assert p.status != "ready" and not p.bindings
    assert any(e.id.startswith("long-format-") and "'Month'" in e.message for e in p.exceptions)
    props = [e.proposal for e in p.exceptions if e.proposal]
    assert not any(pr.get("duplicates") == "sum" or "Amount" in (pr.get("candidates") or []) for pr in props), props
    # an approved table binding does not make it bindable either
    ironxl.amend(ixl, {"table_bindings": {_rid(ixl, "PL"): "pl"}})
    p = ironxl.plan(ixl, [src], period="2026")
    assert p.status != "ready" and not p.bindings


def test_duplicates_told_apart_by_dates_are_not_proposed_for_summing(tmp_path):
    ixl = _learn(tmp_path, {"TB": [["Trial balance FY2025"], [], ["Account", "Balance"], ["Cash", 5], ["Rent", 7],
                                   ["Wages", 9], ["Total", "=SUM(B4:B6)"]]})
    src = _csv(tmp_path / "tb.csv", "Account,Posted,Balance\nCash,2026-01-31,5\nRent,2026-01-31,3\n"
                                    "Rent,2026-02-28,4\nWages,2026-01-31,9\n")
    e = next(e for e in ironxl.plan(ixl, [src], period="2026").exceptions if e.kind == "conflict")
    assert e.proposal is None and "'Posted'" in e.message and "long-format" in e.message
    src = _csv(tmp_path / "tb.csv", "Account,Balance\nCash,5\nRent,3\nRent,4\nWages,9\n")       # nothing tells them apart
    e = next(e for e in ironxl.plan(ixl, [src], period="2026").exceptions if e.kind == "conflict")
    assert e.proposal == {"rule": "region_policies.duplicates", "region": _rid(ixl, "TB"), "duplicates": "sum"}


def test_ytd_data_proposes_no_other_month_and_a_month_never_feeds_another(tmp_path):
    ixl = _monthly(tmp_path)
    src = _csv(tmp_path / "pl.csv", "Account,Jan,Feb,Mar\n" + "".join(f"{a},1,2,3\n" for a in ACC))
    p = ironxl.plan(ixl, [src], period="2026")
    assert set(p.bindings[0].field_map.values()) == {"Jan", "Feb", "Mar"}
    props = {e.proposal["field"]: e.proposal["candidates"] for e in p.exceptions if e.kind == "missing_field"}
    assert len(props) == 9 and all(c == [] for c in props.values()), props
    rid = _rid(ixl, "PL")
    ironxl.amend(ixl, {"field_bindings": {rid: {_fid(ixl, "PL", "Apr"): "Jan"}}})
    p = ironxl.plan(ixl, [src], period="2026")
    assert "Jan" not in [c for f, c in p.bindings[0].field_map.items() if f == _fid(ixl, "PL", "Apr")]
    assert any(e.kind == "incompatible_binding" and "column is Jan" in e.message for e in p.exceptions)


def test_one_lone_column_is_proposed_for_no_field_when_several_lack_one(tmp_path):
    ixl = _learn(tmp_path, {"BvA": [["Budget vs actual FY2025"], [], ["Dept", "Actual", "Budget"], ["HR", 1, 2],
                                    ["IT", 3, 4], ["Total", "=SUM(B4:B5)", "=SUM(C4:C5)"]]})
    p = ironxl.plan(ixl, [_csv(tmp_path / "s.csv", "Dept,Value\nHR,5\nIT,6\n")], period="2026")
    props = [e.proposal for e in p.exceptions if e.kind == "missing_field"]
    assert len(props) == 2 and all(pr["candidates"] == [] for pr in props), props
    p = ironxl.plan(ixl, [_csv(tmp_path / "s.csv", "Dept,Actual\nHR,5\nIT,6\n")], period="2026")
    assert p.bindings[0].field_map == {"actual": "Actual"}                       # a bound column is no candidate
    assert [e.proposal["candidates"] for e in p.exceptions if e.kind == "missing_field"] == [[]]


def test_an_approved_column_bound_to_two_fields_is_a_conflict(tmp_path):
    ixl = _monthly(tmp_path)
    src = _csv(tmp_path / "pl.csv", "Account,Amount\n" + "".join(f"{a},1\n" for a in ACC))
    bp = load_bundle(ixl).blueprint            # amend refuses this; a blueprint carrying it must still not bind it
    jan, feb = _fid(ixl, "PL", "Jan"), _fid(ixl, "PL", "Feb")
    bp.rules.field_bindings[_rid(ixl, "PL")] = {jan: "Amount", feb: "Amount"}
    bindings, excs = bind(bp, load_tables([src]), "2026")
    assert bindings and not {jan, feb} & set(bindings[0].field_map)
    assert sum(e.kind == "conflict" and e.severity == "review" for e in excs) == 2


def test_an_approved_binding_for_a_comparative_is_refused_not_ignored(tmp_path):
    ixl = _learn(tmp_path, {"BS": [["Balance sheet"], [], ["Account", "FY2025", "FY2024"], ["Cash", 5, 4],
                                   ["Debtors", 7, 6], ["Total", "=SUM(B4:B5)", "=SUM(C4:C5)"]]})
    rid = _rid(ixl, "BS")
    ironxl.amend(ixl, {"field_bindings": {rid: {_fid(ixl, "BS", "FY2024"): "FY2025"}}})
    p = ironxl.plan(ixl, [_csv(tmp_path / "bs.csv", "Account,FY2026,FY2025\nCash,8,5\nDebtors,9,6\n")], period="2026")
    assert any(e.kind == "incompatible_binding" and "comparative" in e.message for e in p.exceptions)
    assert p.status != "ready"


# --- 2/3. invoice-level keys, new categories ----------------------------------------------------------------------
def _ar(tmp_path, extra_sheet=None):
    sheets = {"AR": [["Receivables FY2025"], [], ["Customer", "Invoice", "Amount"], ["Acme", "INV-1", 100],
                     ["Acme", "INV-2", 200], ["Birch", "INV-3", 300], ["Total", None, "=SUM(C4:C6)"]]}
    sheets.update(extra_sheet or {})
    return _learn(tmp_path, sheets)


def test_invoice_keys_are_proposed_and_a_new_invoice_is_not_a_rename(tmp_path):
    ixl = _ar(tmp_path)
    rid = _rid(ixl, "AR")
    src = _csv(tmp_path / "ar.csv", "Customer,Invoice,Amount\nAcme,INV-1,110\nAcme,INV-9,50\nBirch,INV-3,300\n")
    p = ironxl.plan(ixl, [src], period="2026")
    prop = next(e.proposal for e in p.exceptions if e.kind == "ambiguous_target")
    assert prop == {"rule": "key_fields", "region": rid, "key_fields": ["key", "invoice"]}
    ironxl.amend(ixl, {"key_fields": {rid: prop["key_fields"]}})
    p = ironxl.plan(ixl, [src], period="2026")
    assert not any(e.kind in ("missing_field", "malformed_record", "ambiguous") for e in p.exceptions), \
        [e.message for e in p.exceptions]
    assert [e.proposal for e in p.exceptions if e.kind == "new_unmapped"] == [
        {"rule": "region_policies.expansion", "region": rid, "expansion": "authorized"}]
    ironxl.amend(ixl, {"region_policies": {rid: {"expansion": "authorized", "absence": "zero"}}})
    p = ironxl.plan(ixl, [src], period="2026")
    assert p.status == "ready", [e.message for e in p.exceptions]
    rep = ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx"))
    assert rep.status == "verified", rep.human()


def test_renames_under_a_composite_key_compare_whole_identities(tmp_path):
    ixl = _ar(tmp_path)
    rid = _rid(ixl, "AR")
    ironxl.amend(ixl, {"key_fields": {rid: ["key", "invoice"]}})
    src = _csv(tmp_path / "ar.csv", "Customer,Invoice,Amount\nAcme,INV-1,110\nAcme Ltd,INV-2,200\nBirch,INV-3,300\n")
    assert [e.proposal for e in ironxl.plan(ixl, [src], period="2026").exceptions if e.kind == "ambiguous"] == [
        {"rule": "aliases", "scope": rid, "alias": {"Acme Ltd": "Acme"}}]
    src = _csv(tmp_path / "ar.csv", "Customer,Invoice,Amount\nAcme,INV-1,110\nAcme,INV-2B,200\nBirch,INV-3,300\n")
    kinds = [e.kind for e in ironxl.plan(ixl, [src], period="2026").exceptions]
    assert "ambiguous" not in kinds and "new_unmapped" in kinds          # never an alias 'Acme' -> 'Acme'


def test_a_missing_identity_column_is_reported_once_with_its_candidates(tmp_path):
    ixl = _ar(tmp_path)
    rid = _rid(ixl, "AR")
    ironxl.amend(ixl, {"key_fields": {rid: ["key", "invoice"]}})
    src = _csv(tmp_path / "ar.csv", "Customer,Ref,Amount\nAcme,INV-1,110\nBirch,INV-3,300\n")
    p = ironxl.plan(ixl, [src], period="2026")
    assert not any(e.kind == "malformed_record" for e in p.exceptions)
    assert [e.proposal for e in p.exceptions if e.id.startswith("identity-")] == [
        {"rule": "field_bindings", "region": rid, "field": "invoice", "candidates": ["Ref"]}]


def test_a_new_category_is_appended_once_approved_unless_read_by_name(tmp_path):
    rows = [["Receivables FY2025"], [], ["Invoice", "Customer", "Amount"], ["INV-1", "Acme", 100],
            ["INV-2", "Birch", 200], ["INV-3", "Acme", 300], ["INV-4", "Birch", 50], ["Total", None, "=SUM(C4:C7)"]]
    src = "Invoice,Customer,Amount\nINV-1,Acme,110\nINV-2,Birch,200\nINV-3,Acme,300\nINV-4,Birch,50\nINV-5,Dune,70\n"
    ixl = _learn(tmp_path, {"AR": rows})
    rid = _rid(ixl, "AR")
    e = next(e for e in ironxl.plan(ixl, [_csv(tmp_path / "a.csv", src)], period="2026").exceptions
             if e.kind == "new_unmapped")
    assert e.proposal == {"rule": "region_policies.expansion", "region": rid, "expansion": "authorized"}
    ironxl.amend(ixl, {"region_policies": {rid: {"expansion": "authorized"}}})
    p = ironxl.plan(ixl, [tmp_path / "a.csv"], period="2026")
    assert p.status == "ready" and "70" in _values(p, "AR").values(), [e.message for e in p.exceptions]
    assert [o["op"] for o in p.operations if o["op"] == "insert_rows"] == ["insert_rows"]
    ixl = _learn(tmp_path, {"AR": rows, "ByCustomer": [["Customer", "Balance"], ["Acme", "=SUMIFS(AR!C4:C7,AR!B4:B7,A2)"],
                                                       ["Birch", "=SUMIFS(AR!C4:C7,AR!B4:B7,A3)"]]}, name="w2")
    ironxl.amend(ixl, {"region_policies": {rid: {"expansion": "authorized"}}})
    e = next(e for e in ironxl.plan(ixl, [tmp_path / "a.csv"], period="2026").exceptions if e.kind == "new_unmapped")
    assert e.proposal is None and "ByCustomer!A2:B3 lists every category of AR by name" in e.message


# --- 4/7. table evidence ------------------------------------------------------------------------------------------
def _entities(tmp_path):
    sheets = {}
    for nm in ("North Ltd", "South Ltd"):
        sheets[nm] = [[f"{nm} trial balance FY2025"], [], ["Account", "Balance"], ["Revenue", 5], ["Costs", -3],
                      ["Total", "=SUM(B4:B5)"]]
    return _learn(tmp_path, sheets)


def test_files_named_after_their_sheets_settle_a_tie(tmp_path):
    ixl = _entities(tmp_path)
    north = _csv(tmp_path / "north_ltd.csv", "Account,Balance\nRevenue,8\nCosts,-4\n")
    south = _csv(tmp_path / "south_ltd.csv", "Account,Balance\nRevenue,6\nCosts,-2\n")
    p = ironxl.plan(ixl, [south, north], period="2026")
    assert {b.region_id: b.table for b in p.bindings} == {_rid(ixl, "North Ltd"): "north_ltd",
                                                          _rid(ixl, "South Ltd"): "south_ltd"}
    assert p.status == "ready", [e.message for e in p.exceptions]


def test_approved_table_names_carry_to_the_next_period_and_candidates_are_tables(tmp_path):
    ixl = _entities(tmp_path)
    nl, sl = _rid(ixl, "North Ltd"), _rid(ixl, "South Ltd")
    a = _csv(tmp_path / "NL01_tb_2026.csv", "Account,Balance\nRevenue,8\nCosts,-4\n")
    b = _csv(tmp_path / "SL02_tb_2026.csv", "Account,Balance\nRevenue,6\nCosts,-2\n")
    p = ironxl.plan(ixl, [a, b], period="2026")
    cands = [e.proposal["candidates"] for e in p.exceptions if e.kind == "ambiguous_binding"]
    assert sorted(map(sorted, cands)) == [["NL01_tb_2026", "SL02_tb_2026"]] * 2
    ironxl.amend(ixl, {"table_bindings": {nl: "NL01_tb_2026", sl: "SL02_tb_2026"}})
    a = _csv(tmp_path / "NL01_tb_2027.csv", "Account,Balance\nRevenue,9\nCosts,-5\n")
    b = _csv(tmp_path / "SL02_tb_2027.csv", "Account,Balance\nRevenue,7\nCosts,-1\n")
    p = ironxl.plan(ixl, [b, a], period="2027")
    assert {x.region_id: x.table for x in p.bindings} == {nl: "NL01_tb_2027", sl: "SL02_tb_2027"}


def test_side_by_side_blocks_bind_the_tables_headed_like_them(tmp_path):
    rows = [["FY2025 actual vs budget"], [], ["Account", "Actual", None, "Account", "Budget"],
            ["Sales", 9, None, "Sales", 10], ["Rent", -2, None, "Rent", -3],
            ["Total", "=SUM(B4:B5)", None, "Total", "=SUM(E4:E5)"]]
    ixl = _learn(tmp_path, {"Data": rows})
    act = _csv(tmp_path / "actual.csv", "Account,Actual\nSales,11\nRent,-4\n")
    bud = _csv(tmp_path / "budget.csv", "Account,Budget\nSales,12\nRent,-5\n")
    p = ironxl.plan(ixl, [bud, act], period="2026")
    assert p.status == "ready", [e.message for e in p.exceptions]
    assert {b.table: list(b.field_map.values()) for b in p.bindings} == {"actual": ["Actual"], "budget": ["Budget"]}


def test_a_table_headed_like_an_unbound_region_is_proposed_for_it(tmp_path):
    ixl = _learn(tmp_path, {"AR": [["Receivables FY2025"], [], ["Invoice", "Amount"], ["INV-1", 100], ["INV-2", 200],
                                   ["INV-3", 300], ["INV-4", 400], ["Total", "=SUM(B4:B7)"]]})
    src = _csv(tmp_path / "ar.csv", "Invoice,Amount\nINV-4,10\nINV-8,20\nINV-9,30\nINV-10,40\nINV-11,50\n")
    p = ironxl.plan(ixl, [src], period="2026")
    assert not p.bindings
    assert [e.proposal for e in p.exceptions if e.kind == "unbound_region"] == [
        {"rule": "table_bindings", "region": _rid(ixl, "AR"), "table": "ar"}]


# --- 5. messy sources ---------------------------------------------------------------------------------------------
def _tb(tmp_path, name="w"):
    return _learn(tmp_path, {"TB": [["Trial balance FY2025"], [], ["Account", "Balance"], ["Sales", 500],
                                    ["Rent", -36], ["Wages", -120], ["Total", "=SUM(B4:B6)"]]}, name)


def test_total_lines_carry_an_ignore_proposal_that_settles_them(tmp_path):
    ixl = _tb(tmp_path)
    for text, keys in [("Account,Balance\nSales,545\nRent,-36\nWages,-125\n,384\n", [""]),
                       ("Account,Balance\nSales,545\nRent,-36\nWages,-125\nTotal,384\n", ["Total"])]:
        src = _csv(tmp_path / "tb.csv", text)
        props = [e.proposal for e in ironxl.plan(ixl, [src], period="2026").exceptions if e.severity == "review"]
        assert props == [{"rule": "ignore_keys", "ignore_keys": keys}], props
        ironxl.amend(ixl, {"ignore_keys": keys})
        p = ironxl.plan(ixl, [src], period="2026")
        assert p.status == "ready" and [e.status for e in p.ledger].count("ignored") == 1
        rep = ironxl.verify(ironxl.recreate(p, tmp_path / f"o{len(keys[0])}.xlsx"))
        assert rep.status == "verified", rep.human()
    src = _csv(tmp_path / "tb.csv", "Account,Balance\nSales,545\nRent,-36\nWages,-125\n,7\n")       # not a total
    e = next(e for e in ironxl.plan(_tb(tmp_path, "fresh"), [src], period="2026").exceptions
             if e.kind == "malformed_record")
    assert e.proposal is None


def test_a_decimal_comma_column_reads_only_when_its_values_settle_it():
    from ironxl.mapping.normalize import eu_column
    col = ["545.210,75", "-230.400,50", "-125.000", "-36.000", "0", "-712,25"]
    assert eu_column(col) and column_rules(None, col, True)[1] == "eu"
    assert [parse_number(v, "eu")[0] for v in col] == [Decimal("545210.75"), Decimal("-230400.50"),
                                                        Decimal("-125000"), Decimal("-36000"), 0, Decimal("-712.25")]
    for undecided in (["1.100", "2.200", "330"], ["1,5", "2,25"], ["1010000,00", "0,00"], ["1.100", "2.35"],
                      ["545.210,75", "950.5"], ["545.210,75", "1,234.50"]):
        assert not eu_column(undecided) and column_rules(None, undecided, True)[1] != "eu"
    assert parse_number("1234.5", "eu")[1] == parse_number("1,234.50", "eu")[1] == "invalid"


def test_semicolon_source_with_decimal_commas_is_planned_exactly(tmp_path):
    ixl = _tb(tmp_path)
    p = ironxl.plan(ixl, [_csv(tmp_path / "tb.csv", "Account;Balance\nSales;545.210,75\nRent;-36.000\n"
                                                     "Wages;-712,25\n")], period="2026")
    assert p.status == "ready", [e.message for e in p.exceptions]
    assert [_values(p, "TB")[c] for c in ("B4", "B5", "B6")] == ["545210.75", "-36000", "-712.25"]


def test_title_lines_above_a_csv_header_are_skipped(tmp_path):
    src = _csv(tmp_path / "tb.csv", "ACME LTD\nTrial balance as at 31/12/2026\n\nAccount,Balance\nSales,5\nRent,-3\n")
    t = load_tables([src])[0]
    assert t.columns == ["Account", "Balance"] and t.lines == [5, 6] and not t.malformed
    for text in ("Account\nSales\nRent\n", "Account\nSales,100\n", "Account,Balance\nSales,5\n"):
        assert load_tables([_csv(tmp_path / "x.csv", text)])[0].columns[0] == "Account"


def test_an_approved_null_policy_covers_a_field_the_data_does_not_report(tmp_path):
    ixl = _monthly(tmp_path)
    rid, later = _rid(ixl, "PL"), [_fid(ixl, "PL", m) for m in MON[3:]]
    src = _csv(tmp_path / "pl.csv", "Account,Jan,Feb,Mar\n" + "".join(f"{a},1,2,3\n" for a in ACC))
    props = [e.proposal for e in ironxl.plan(ixl, [src], period="2026").exceptions if e.kind == "missing_field"]
    assert [(p["rule"], p["region"], p["fields"], p["candidates"]) for p in props] == [
        ("region_policies.fields", rid, {f: {"null_policy": "zero"}}, []) for f in sorted(later)], props
    ironxl.amend(ixl, {"region_policies": {rid: {"fields": {f: {"null_policy": "zero"} for f in later}}}})
    p = ironxl.plan(ixl, [src], period="2026")
    assert p.status == "ready", [e.message for e in p.exceptions]
    assert {f: c for f, c in p.bindings[0].field_map.items() if c is None} == {f: None for f in later}
    assert [_values(p, "PL")[c] for c in ("B4", "D4", "E4", "M4")] == ["1", "3", "0", "0"]
    # never for a column the data has (another scale), nor for a source that reports no field (a wrong file)
    for text in ("Account,Jan,Feb,Mar,Apr (000s)\n" + "".join(f"{a},1,2,3,4\n" for a in ACC),
                 "Account,Notes\n" + "".join(f"{a},x\n" for a in ACC)):
        p = ironxl.plan(ixl, [_csv(tmp_path / "pl.csv", text)], period="2026")
        assert p.status != "ready" and None not in p.bindings[0].field_map.values()
        assert not any(e.proposal and e.proposal.get("rule") == "region_policies.fields" for e in p.exceptions
                       if e.kind == "missing_field")


def test_units_and_currency_stated_outside_the_columns_are_the_columns_own(tmp_path):
    ixl = _learn(tmp_path, {"TB": [["Trial balance FY2025"], ["Amounts in USD"], ["Account", "Balance"],
                                   ["Sales", 900000], ["Rent", -36000], ["Wages", -120000], ["Total", "=SUM(B4:B6)"]]})
    body = "Account,Balance\nSales,905\nRent,-36\nWages,-125\n"
    wb = Workbook()
    for r in (["Trial balance 2026 - USD thousands"], [], ["Account", "Balance"], ["Sales", 905], ["Rent", -36],
              ["Wages", -125]):
        wb.active.append(r)
    wb.save(tmp_path / "tb_x.xlsx")
    units = "Account,Balance\nSales,905000\nRent,-36000\nWages,-125000\n"
    for src in (_csv(tmp_path / "tb_k.csv", "Trial balance 2026 (USD thousands)\n" + body),
                _csv(tmp_path / "tb_t.csv", "Amounts in $000s\n" + body),
                _csv(tmp_path / "tb_2026_in_thousands.csv", body), tmp_path / "tb_x.xlsx",
                _csv(tmp_path / "tb_e.csv", "Trial balance 2026 - all amounts in EUR\n" + units),
                _csv(tmp_path / "m.json", '{"units": "thousands", "tables": {"tb": [{"Account": "Sales", '
                                          '"Balance": 905}, {"Account": "Rent", "Balance": -36}]}}'),
                _csv(tmp_path / "e.json", '{"currency": "EUR", "tables": {"tb": [{"Account": "Sales", '
                                          '"Balance": 905000}, {"Account": "Rent", "Balance": -36000}]}}')):
        p = ironxl.plan(ixl, [src], period="2026")
        assert p.status != "ready" and not any(p.bindings[0].field_map.values()), src.name
        e = next(e for e in p.exceptions if e.kind == "missing_field")
        assert "the source says" in e.proposal["rejected"]["Balance"], (src.name, e.proposal)
    # the honest source, in the units and currency it states, is ready and verified
    p = ironxl.plan(ixl, [_csv(tmp_path / "tb_ok.csv", "Trial balance 2026 (amounts in USD)\n" + units)], period="2026")
    assert p.status == "ready", [e.message for e in p.exceptions]
    assert [_values(p, "TB")[c] for c in ("B4", "B5", "B6")] == ["905000", "-36000", "-125000"]
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "ok.xlsx")).status == "verified"


def test_a_percent_headed_column_into_a_percent_field_holds_points_only_above_one(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "KPI"
    for r in (["Segment margins FY2025"], [], ["Segment", "Margin"], ["Retail", 0.125], ["Online", 0.214],
              ["Services", 0.305]):
        ws.append(r)
    for row in (4, 5, 6):
        ws.cell(row, 2).number_format = "0.0%"
    wb.save(tmp_path / "k.xlsx")
    ixl = ironxl.learn(tmp_path / "k.xlsx", out=tmp_path / "k.ixl") and tmp_path / "k.ixl"
    segs = ["Retail", "Online", "Services"]
    for head, vals, want in (("Margin (%)", ["13.1", "22", "31"], ["0.131", "0.22", "0.31"]),
                             ("Margin %", ["13.1%", "22%", "31%"], ["0.131", "0.22", "0.31"]),
                             ("Margin", ["0.131", "0.22", "0.31"], ["0.131", "0.22", "0.31"]),
                             ("Margin (%)", ["0.8", "0.5", "0.95"], None), ("Margin %", ["13.1", "0.5", "31"], None)):
        src = _csv(tmp_path / "m.csv", f"Segment,{head}\n" + "".join(f"{s},{v}\n" for s, v in zip(segs, vals)))
        p = ironxl.plan(ixl, [src], period="2026")
        if want is None:
            assert p.status != "ready" and not any(_values(p, "KPI").get(c) for c in ("B4", "B5", "B6")), (head, vals)
            continue
        assert p.status == "ready", (head, vals, [e.message for e in p.exceptions])
        got = _values(p, "KPI")
        assert [str(Decimal(got[c]).normalize()) for c in ("B4", "B5", "B6")] == want, (head, vals, got)
        assert ironxl.verify(ironxl.recreate(p, tmp_path / f"o{len(head)}{vals[0]}.xlsx")).status == "verified"


def test_codes_differing_in_a_digit_are_new_records_and_one_key_is_renamed_once(tmp_path):
    ixl = _learn(tmp_path, {"Sales": [["Sales day book Q4 2025"], [], ["Invoice", "Amount"], ["INV25-0001", 100],
                                      ["INV25-0002", 200], ["INV25-0003", 300], ["Total", "=SUM(B4:B6)"]]})
    rid = _rid(ixl, "Sales")
    ironxl.amend(ixl, {"table_bindings": {rid: "s"},
                       "region_policies": {rid: {"absence": "remove", "expansion": "authorized"}}})
    src = _csv(tmp_path / "s.csv", "Invoice,Amount\n" + "".join(f"INV26-000{i},{i}0\n" for i in range(1, 6)))
    p = ironxl.plan(ixl, [src], period="2026")
    assert not [e.message for e in p.exceptions if e.kind == "ambiguous"]
    assert {e.status for e in p.ledger} == {"new"}
    ixl = _learn(tmp_path, {"AR": [["Debtors FY2025"], [], ["Customer", "Balance"], ["Acme Corp", 100], ["Beta", 200],
                                   ["Gamma", 300], ["Total", "=SUM(B4:B6)"]]}, "ar")
    src = _csv(tmp_path / "ar.csv", "Customer,Balance\nAcme Corp East,60\nAcme Corp West,50\nBeta,210\nGamma,290\n")
    es = [e for e in ironxl.plan(ixl, [src], period="2026").exceptions if e.kind == "ambiguous"]
    assert len(es) == 2 and all(e.proposal is None and "none is proposed" in e.message for e in es), es


def test_last_periods_data_is_suspected_when_values_are_unchanged_and_tell_records_apart(tmp_path):
    ixl = _learn(tmp_path, {"Staff": [["Staff FY2025"], [], ["ID", "FTE"], ["E1", 1], ["E2", 1], ["E3", 1],
                                      ["E4", 0.5], ["E5", 1], ["E6", 1], ["Total", "=SUM(B4:B9)"]]})
    rid = _rid(ixl, "Staff")
    ironxl.amend(ixl, {"region_policies": {rid: {"absence": "remove", "expansion": "authorized"}}})
    same = "ID,FTE\nE1,1\nE2,1\nE3,1\nE4,0.5\nE5,1\n"          # few distinct values: FTEs rarely change
    for text, suspected in ((same + "E6,1\n", True), (same + "E7,1\n", False), (same, False)):
        p = ironxl.plan(ixl, [_csv(tmp_path / "s.csv", text)], period="2026")
        assert any(e.kind == "unchanged" for e in p.exceptions) == suspected, text
    ixl = _learn(tmp_path, {"TB": [["Trial balance FY2025"], [], ["Account", "Balance"], ["Sales", 500], ["Rent", -36],
                                   ["Wages", -120], ["Fees", -14], ["Total", "=SUM(B4:B7)"]]}, "tb")
    rid = _rid(ixl, "TB")                                           # distinctive values: suspected even so
    ironxl.amend(ixl, {"region_policies": {rid: {"absence": "zero", "expansion": "authorized"}}})
    same = "Account,Balance\nSales,500\nRent,-36\nWages,-120\n"
    for text in (same, same + "Fees,-14\nTax,9\n"):
        p = ironxl.plan(ixl, [_csv(tmp_path / "tb.csv", text)], period="2026")
        assert any(e.kind == "unchanged" for e in p.exceptions), text


def test_a_parameter_value_column_is_read_row_by_row(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Inputs"
    for r in (["Loan inputs FY2025"], [], ["Parameter", "Value"], ["Principal", 100000], ["Annual rate", 0.06],
              ["Term months", 12]):
        ws.append(r)
    ws["B5"].number_format = "0.00%"
    wb.create_sheet("Calc")["A1"] = "=Inputs!B4*Inputs!B5*Inputs!B6/12"
    wb.save(tmp_path / "l.xlsx")
    ixl = ironxl.learn(tmp_path / "l.xlsx", out=tmp_path / "l.ixl") and tmp_path / "l.ixl"
    for rate, want in (("7.25%", "0.0725"), ("0.0725", "0.0725"), ("7.25", None)):
        src = _csv(tmp_path / "in.csv", f"Parameter,Value\nPrincipal,250000\nAnnual rate,{rate}\nTerm months,12\n")
        p = ironxl.plan(ixl, [src], period="2026")
        got = _values(p, "Inputs")
        assert [got.get("B4"), got.get("B5"), got.get("B6")] == ["250000", want, "12"], (rate, got)
        assert (p.status == "ready") == (want is not None)
    # a date among the values holds only its own record
    src = _csv(tmp_path / "in.csv", "Parameter,Value\nPrincipal,250000\nAnnual rate,0.0725\nTerm months,12\n"
                                    "Start date,2026-01-01\n")
    p = ironxl.plan(ixl, [src], period="2026")
    got = _values(p, "Inputs")
    assert [got.get("B4"), got.get("B5"), got.get("B6")] == ["250000", "0.0725", "12"], got
    assert [e.status for e in p.ledger] == ["mapped"] * 3 + ["quarantined"]


def test_a_composite_identity_that_still_repeats_is_proposed_a_further_field(tmp_path):
    ixl = _learn(tmp_path, {"AR": [["Receivables FY2025"], [], ["Customer", "Segment", "Invoice", "Item", "Amount"],
                                   ["Acme", "Retail", "INV-1", "Widgets", 100], ["Acme", "Retail", "INV-1", "Freight", 20],
                                   ["Birch", "Trade", "INV-3", "Widgets", 300], ["Total", None, None, None, "=SUM(E4:E6)"]]})
    rid = _rid(ixl, "AR")
    ironxl.amend(ixl, {"key_fields": {rid: ["key", "invoice"]}})        # 'invoice': neither the key nor the category
    src = _csv(tmp_path / "ar.csv", "Customer,Segment,Invoice,Item,Amount\nAcme,Retail,INV-1,Widgets,110\n"
                                    "Acme,Retail,INV-1,Freight,25\nBirch,Trade,INV-3,Widgets,300\n")
    props = [e.proposal for e in ironxl.plan(ixl, [src], period="2026").exceptions if e.kind == "ambiguous_target"]
    assert props == [{"rule": "key_fields", "region": rid, "key_fields": ["key", "invoice", "item"]}], props


def test_a_changed_label_of_a_record_is_its_new_value_not_a_rename(tmp_path):
    ixl = _learn(tmp_path, {"Staff": [["Staff FY2025"], [], ["ID", "Name", "Dept", "Grade", "FTE"],
                                      ["E1", "Ann", "Finance", "G1", 1], ["E2", "Bob", "Finance", "G2", 0.5],
                                      ["E3", "Cid", "Sales", "G1", 1], ["E4", "Dee", "Sales", "G3", 0.8],
                                      ["Total", None, None, None, "=SUM(E4:E7)"]]})
    src = _csv(tmp_path / "s.csv", "ID,Name,Dept,Grade,FTE\nE1,Ann,Finance,G2,1\nE2,Bob,Finance,G2,0.5\n"
                                   "E3,Cid,Sales,G1,1\nE4,Dee,Sales,G3,0.8\n")
    p = ironxl.plan(ixl, [src], period="2026")
    assert not [e.message for e in p.exceptions if e.severity == "review" and "G2" in e.message]
    assert [e.kind for e in p.exceptions if "'G2'" in e.message] == ["relabelled"]
    m = next(e for e in p.ledger if e.key == "E1")
    assert m.status == "mapped"
    # the category still needs its reclassification approved
    src = _csv(tmp_path / "s.csv", "ID,Name,Dept,Grade,FTE\nE1,Ann,Sales,G1,1\nE2,Bob,Finance,G2,0.5\n"
                                   "E3,Cid,Sales,G1,1\nE4,Dee,Sales,G3,0.8\n")
    assert [e.kind for e in ironxl.plan(ixl, [src], period="2026").exceptions if e.severity == "review"
            and "E1" in e.message] == ["reclassified"]


def test_a_table_with_headers_and_no_records_is_a_source_of_zero_records(tmp_path):
    ixl = _learn(tmp_path, {"Deposits": [["Deposits in transit December 2025"], [], ["Deposit ref", "Description", "Amount"],
                                         ["DEP-1230", "Cash", 120.5], ["DEP-1231", "Card", 80],
                                         ["Total", None, "=SUM(C4:C5)"]]})
    rid = _rid(ixl, "Deposits")
    src = _csv(tmp_path / "deposits.csv", "Deposit ref,Description,Amount\n")
    for absence in ("remove", "zero"):
        ironxl.amend(ixl, {"region_policies": {rid: {"absence": absence, "empty": "allowed"}}})
        p = ironxl.plan(ixl, [src], period="Dec 2026")
        assert [(b.table, b.field_map) for b in p.bindings] == [("deposits", {"amount": "Amount"})], p.bindings
        assert not any(e.kind in ("missing_field", "unbound_region", "unbound_table", "empty_source")
                       for e in p.exceptions), [e.message for e in p.exceptions]
        if absence == "zero":
            assert p.status == "ready" and [_values(p, "Deposits")[c] for c in ("C4", "C5")] == ["0", "0"]
        else:
            assert p.status != "ready"
    # one empty column among filled ones is still no evidence for a field
    src = _csv(tmp_path / "deposits.csv", "Deposit ref,Description,Amount\nDEP-1230,Cash,\nDEP-1231,Card,\n")
    e = next(e for e in ironxl.plan(ixl, [src], period="Dec 2026").exceptions if e.kind == "missing_field")
    assert e.proposal["rejected"]["Amount"] == "column is empty"


def test_a_label_formulas_look_up_by_name_is_renamed_only_while_another_row_keeps_it(tmp_path):
    ixl = _learn(tmp_path, {"TB": [["Trial balance FY2025"], [], ["Code", "Account", "Balance"], ["4000", "Sales", 900],
                                   ["4100", "Services", 210], ["6000", "Salaries", 150], ["6100", "Rent", 40],
                                   ["Total", None, "=SUM(C4:C7)"]],
                            "Summary": [["Summary FY2025"], [], ["Sales", '=SUMIF(TB!$B$4:$B$7,"Sales",TB!$C$4:$C$7)'],
                                        ["Rent", "=SUMIF(TB!$B$4:$B$7,A4,TB!$C$4:$C$7)"]]})
    body = "Code,Account,Balance\n4000,{},905\n4100,Services,230\n6000,Salaries,160\n6100,Rent,41\n"
    p = ironxl.plan(ixl, [_csv(tmp_path / "tb.csv", body.format("Product sales"))], period="2026")
    e = next(e for e in p.exceptions if e.kind == "renamed")
    assert e.id.startswith("renamed-") and e.severity == "review" and e.proposal is None
    assert "look 'Sales' up by name" in e.message and p.status != "ready"
    p = ironxl.plan(ixl, [_csv(tmp_path / "tb.csv", body.format("Sales"))], period="2026")
    assert p.status == "ready" and not any(e.kind in ("renamed", "relabelled") for e in p.exceptions)
    # a grade counted by name changes while another record keeps the old one: data
    ixl = _learn(tmp_path, {"Staff": [["Staff FY2025"], [], ["ID", "Name", "Dept", "Grade", "FTE"],
                                      ["E1", "Ann", "Finance", "G1", 1], ["E2", "Bob", "Finance", "G2", 0.5],
                                      ["E3", "Cid", "Sales", "G1", 1], ["E4", "Dee", "Sales", "G3", 0.8],
                                      ["Total", None, None, None, "=SUM(E4:E7)"]],
                            "Count": [["Headcount FY2025"], [], ["G1", '=COUNTIF(Staff!$D$4:$D$7,"G1")'],
                                      ["G2", '=COUNTIF(Staff!$D$4:$D$7,"G2")']]}, "staff")
    for grades, kinds in (("G2 G2 G1 G3", ["relabelled"]), ("G2 G2 G3 G3", ["renamed", "renamed"])):
        g = grades.split()
        src = _csv(tmp_path / "s.csv", "ID,Name,Dept,Grade,FTE\n" + f"E1,Ann,Finance,{g[0]},1\nE2,Bob,Finance,{g[1]},0.5\n"
                                       f"E3,Cid,Sales,{g[2]},1\nE4,Dee,Sales,{g[3]},0.8\n")
        got = [e.kind for e in ironxl.plan(ixl, [src], period="2026").exceptions if "Grade is" in e.message]
        assert got == kinds, (grades, got)


def _eur_tb(tmp_path, name="eur"):
    return _learn(tmp_path, {"TB": [["Trial balance FY2025"], ["Amounts in EUR"], ["Account", "Balance"],
                                    ["Sales", 900000], ["Rent", -36000], ["Wages", -120000], ["Total", "=SUM(B4:B6)"]]}, name)


def test_scale_words_of_other_languages_and_prefixed_codes_state_a_scale(tmp_path):
    ixl = _eur_tb(tmp_path)
    body = "Account,Balance\nSales,905\nRent,-36\nWages,-125\n"
    for title in ("Amounts in kEUR", "Betraege in TEUR", "in Tsd. EUR", "EUR Tausend"):
        p = ironxl.plan(ixl, [_csv(tmp_path / "tb.csv", f"Trial balance 2026\n{title}\n" + body)], period="2026")
        e = next(e for e in p.exceptions if e.kind == "missing_field")
        assert e.proposal["rejected"]["Balance"].startswith("scale x1000 != x1"), (title, e.proposal)
    for title in ("Amounts in Mio. EUR", "MEUR", "EUR Millionen", "Mrd. EUR"):
        p = ironxl.plan(ixl, [_csv(tmp_path / "tb.csv", f"Trial balance 2026\n{title}\n" + body)], period="2026")
        assert p.status != "ready" and "scale x" in next(e for e in p.exceptions if e.kind == "missing_field"
                                                          ).proposal["rejected"]["Balance"], title
    for title in ("Premio EUR", "Amounts in EUR"):          # 'mio' inside a word is no scale
        units = "Account,Balance\nSales,905000\nRent,-36000\nWages,-125000\n"
        p = ironxl.plan(ixl, [_csv(tmp_path / "tb.csv", f"Trial balance 2026\n{title}\n" + units)], period="2026")
        assert p.status == "ready", (title, [e.message for e in p.exceptions])


def test_currencies_named_by_any_iso_code_or_a_name_not_known_are_not_the_regions(tmp_path):
    ixl = _eur_tb(tmp_path)
    units = "Account,Balance\nSales,905000\nRent,-36000\nWages,-125000\n"
    for src in (_csv(tmp_path / "a.csv", "Trial balance 2026 - amounts in SEK\n" + units),
                _csv(tmp_path / "b.csv", "Trial balance 2026 - amounts in Canadian dollars\n" + units),
                _csv(tmp_path / "c.csv", "Saldon 2026 i kronor\n" + units),
                _csv(tmp_path / "d.csv", "Trial balance 2026 - amounts in francs\n" + units),
                _csv(tmp_path / "e.json", '{"currency": "SEK", "tables": {"tb": [{"Account": "Sales", "Balance": 905000}, '
                                          '{"Account": "Rent", "Balance": -36000}]}}')):
        p = ironxl.plan(ixl, [src], period="2026")
        e = next(e for e in p.exceptions if e.kind == "missing_field")
        assert e.proposal["rejected"]["Balance"].startswith("currency "), (src.name, e.proposal)


def test_a_source_with_no_records_is_review_until_an_empty_table_is_allowed(tmp_path):
    ixl = _tb(tmp_path)
    rid = _rid(ixl, "TB")
    ironxl.amend(ixl, {"region_policies": {rid: {"absence": "zero"}}})
    src = _csv(tmp_path / "tb.csv", "Account,Balance\n")
    e = next(e for e in ironxl.plan(ixl, [src], period="2026").exceptions if e.id == f"empty-{rid}")
    assert e.severity == "review" and "has no records" in e.message
    assert e.proposal == {"rule": "region_policies.empty", "region": rid, "empty": "allowed"}
    ironxl.amend(ixl, {"region_policies": {rid: {"absence": "zero", "empty": "allowed"}}})
    p = ironxl.plan(ixl, [src], period="2026")
    assert p.status == "ready" and not any(e.id.startswith("empty-") for e in p.exceptions)


def test_a_percent_headed_value_column_reads_points_in_its_percent_rows(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Inputs"
    for r in (["Loan inputs FY2025"], [], ["Parameter", "Value"], ["Principal", 100000], ["Annual rate", 0.06],
              ["Term months", 12]):
        ws.append(r)
    ws["B5"].number_format = "0.00%"
    wb.create_sheet("Calc")["A1"] = "=Inputs!B4*Inputs!B5*Inputs!B6/12"
    wb.save(tmp_path / "l.xlsx")
    ixl = ironxl.learn(tmp_path / "l.xlsx", out=tmp_path / "l.ixl") and tmp_path / "l.ixl"
    for rate, want in (("7.25", "0.0725"), ("0.0725", None), ("7.25%", "0.0725")):
        src = _csv(tmp_path / "in.csv", f"Parameter,Value (%)\nPrincipal,250000\nAnnual rate,{rate}\nTerm months,12\n")
        got = _values(ironxl.plan(ixl, [src], period="2026"), "Inputs")
        assert [got.get("B4"), got.get("B5"), got.get("B6")] == ["250000", want, "12"], (rate, got)


def test_codes_that_are_english_words_name_no_currency_and_plain_dollars_are_the_dollar_sign(tmp_path):
    ixl = _eur_tb(tmp_path)
    units = "Account,Balance\nSales,905000\nRent,-36000\nWages,-125000\n"
    for title in ("TRIAL BALANCE - ALL ENTITIES", "TOP SHEET - TRY AGAIN"):
        p = ironxl.plan(ixl, [_csv(tmp_path / "tb.csv", f"{title}\n" + units)], period="2026")
        assert p.status == "ready", (title, [e.message for e in p.exceptions])
    ixl = _learn(tmp_path, {"TB": [["Trial balance FY2025"], ["Amounts in USD"], ["Account", "Balance"],
                                   ["Sales", 900000], ["Rent", -36000], ["Wages", -120000], ["Total", "=SUM(B4:B6)"]]}, "usd")
    for title, ready in (("Amounts in dollars", True), ("Dollars", True), ("Amounts in Canadian dollars", False)):
        p = ironxl.plan(ixl, [_csv(tmp_path / "tb.csv", f"Trial balance 2026\n{title}\n" + units)], period="2026")
        assert (p.status == "ready") == ready, (title, [e.message for e in p.exceptions])


def test_a_field_showing_a_literal_percent_sign_holds_percentage_points(tmp_path):
    for fmt, want in (('0.00"%"', "7.75"), ("0.00\\%", "7.75"), ("0.00%", "0.0775")):
        wb = Workbook()
        ws = wb.active
        ws.title = "Loans"
        for r in (["Loan book FY2025"], [], ["Loan", "Principal", "Rate"], ["L-001", 100000, 7.25], ["L-002", 250000, 6.5],
                  ["L-003", 80000, 8.0], ["Total", "=SUM(B4:B6)", None]):
            ws.append(r)
        for row in (4, 5, 6):
            ws.cell(row, 3).value = ws.cell(row, 3).value / (100 if fmt == "0.00%" else 1)     # a real percent
            ws.cell(row, 3).number_format = fmt
        wb.save(tmp_path / "l.xlsx")
        ixl = ironxl.learn(tmp_path / "l.xlsx", out=tmp_path / f"l{len(fmt)}.ixl") and tmp_path / f"l{len(fmt)}.ixl"
        src = _csv(tmp_path / "l.csv", "Loan,Principal,Rate\nL-001,95000,7.75%\nL-002,240000,6.5%\nL-003,76000,8.25%\n")
        p = ironxl.plan(ixl, [src], period="2026")
        assert p.status == "ready" and _values(p, "Loans")["C4"] == want, (fmt, _values(p, "Loans"))
        assert ironxl.verify(ironxl.recreate(p, tmp_path / f"o{len(fmt)}.xlsx")).status == "verified", fmt


def _pack(tmp_path, sheets, title):
    accts = ["Revenue", "Salaries", "Rent"]
    return _learn(tmp_path, {s: [[title.format(s)], ["Account", "Amount"]] + [[a, 100 * (i + 1)] for i, a in
                                                                              enumerate(accts)]
                             + [["Net", "=SUM(B3:B5)"]] for s in sheets})


def test_tokens_of_file_names_pin_tied_tables_and_reviews_rank_candidates_by_them(tmp_path):
    body = "Account,Amount\nRevenue,7\nSalaries,8\nRent,9\n"
    ixl = _pack(tmp_path, ["Jan", "Feb", "Mar"], "Management accounts {} 2025")
    files = [_csv(tmp_path / f"tb_{m}2026.csv", body) for m in ("mar", "jan", "feb")]     # fused years, out of order
    p = ironxl.plan(ixl, files, period="2026")
    assert {b.region_id: b.table for b in p.bindings} == {_rid(ixl, m): f"tb_{m.lower()}2026" for m in
                                                          ("Jan", "Feb", "Mar")}
    assert not any(e.kind == "ambiguous_binding" for e in p.exceptions), [e.message for e in p.exceptions]
    ixl = _pack(tmp_path, ["UK Ltd", "US Inc"], "{} intercompany balances Dec 2025")    # 'uk' counts as it matches
    files = [_csv(tmp_path / f"ic_{e}_dec2026.csv", body) for e in ("us_inc", "uk_ltd")]
    p = ironxl.plan(ixl, files, period="2026")
    assert {b.region_id: b.table for b in p.bindings} == {_rid(ixl, "UK Ltd"): "ic_uk_ltd_dec2026",
                                                          _rid(ixl, "US Inc"): "ic_us_inc_dec2026"}
    # names that pin one region only: the rest is review, candidates by evidence, then name, never by position
    ixl = _pack(tmp_path, ["Jan", "Feb", "Mar"], "Management accounts {} 2025")
    files = [_csv(tmp_path / f"{n}.csv", body) for n in ("zz_2026", "tb_jan_2026", "aa_2026")]
    p = ironxl.plan(ixl, files, period="2026")
    assert {b.region_id: b.table for b in p.bindings} == {_rid(ixl, "Jan"): "tb_jan_2026"}
    amb = [e for e in p.exceptions if e.kind == "ambiguous_binding"]
    assert sorted(e.region_id for e in amb) == sorted([_rid(ixl, "Feb"), _rid(ixl, "Mar")])
    assert all(e.proposal["candidates"] == ["aa_2026", "zz_2026"] and "nothing in the names tells them apart"
               in e.message for e in amb), [(e.proposal, e.message) for e in amb]


def test_a_quarter_or_month_period_compares_table_names_at_its_own_grain(tmp_path):
    from ironxl.infer.periods import parse_period
    for text, want in (("2026", (2026, "Y", None)), ("FY2026", (2026, "Y", None)),
                       ("Q1 2026", (2026, "Q", 1)), ("2026-Q1", (2026, "Q", 1)),
                       ("2026Q1", (2026, "Q", 1)), ("Q1-26", (2026, "Q", 1)),
                       ("Dec 2026", (2026, "M", 12)), ("December 2026", (2026, "M", 12)),
                       ("Dec2026", (2026, "M", 12)), ("Dec-26", (2026, "M", 12)),
                       ("2026-12", (2026, "M", 12)), ("12/2026", (2026, "M", 12)), ("Rent", None)):
        assert parse_period(text) == want, text
    ixl = _entities(tmp_path)
    tables = load_tables([_csv(tmp_path / f"{n}.csv", "Account,Balance\nRevenue,8\nCosts,-4\n")
                          for n in ("sales_q1_2026", "sales_q2_2026", "tb_jan_2026", "tb_apr_2026", "tb_2025")])
    _b, excs = bind(load_bundle(ixl).blueprint, tables, "Q1 2026")
    stale = {e.refs[0]: e.message for e in excs if e.id.startswith("period-table-")}
    assert sorted(stale) == ["sales_q2_2026", "tb_2025", "tb_apr_2026"], stale
    assert "named for Q2 2026, not the target period Q1 2026" in stale["sales_q2_2026"]
    _b, excs = bind(load_bundle(ixl).blueprint, tables, "Dec 2026")
    assert sorted(e.refs[0] for e in excs if e.id.startswith("period-table-")) == [
        "sales_q1_2026", "sales_q2_2026", "tb_2025", "tb_apr_2026", "tb_jan_2026"]


def test_a_field_headed_by_a_date_is_never_proposed_another_dates_column(tmp_path):
    import datetime as dt
    wb = Workbook()
    ws = wb.active
    ws.title = "CF"
    ws["A1"] = "Cash flow forecast Q1 2026"
    ws.cell(3, 1, "Week commencing")
    for k in range(3):
        ws.cell(3, 2 + k, dt.date(2026, 1, 5) + dt.timedelta(weeks=k)).number_format = "dd-mmm"
    for i, (line, v) in enumerate((("Receipts", 4000), ("Payroll", -1800), ("Rent", -750))):
        ws.append([line, v, v + 10, v + 20])
    ws.append(["Net", "=SUM(B4:B6)", "=SUM(C4:C6)", "=SUM(D4:D6)"])
    wb.save(tmp_path / "cf.xlsx")
    ixl = ironxl.learn(tmp_path / "cf.xlsx", out=tmp_path / "cf.ixl") and tmp_path / "cf.ixl"
    src = _csv(tmp_path / "cf_q2.csv", "Line,2026-04-06,2026-04-13,2026-04-20\nReceipts,1,2,3\nPayroll,4,5,6\n"
                                       "Rent,7,8,9\n")
    p = ironxl.plan(ixl, [src], period="2026")
    props = [e.proposal for e in p.exceptions if e.proposal and e.proposal.get("rule") == "field_bindings"]
    assert props and not any(pr.get("candidates") for pr in props), props


def test_a_rate_column_mixing_percent_signs_and_bare_numbers_is_read_value_by_value(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Rates"
    for r in (["Income tax bands 2025"], ["Band", "Threshold", "Rate", "Code"], ["Nil", 0, 0.0, "N"],
              ["Basic", 12570, 0.2, "B"], ["Higher", 50270, 0.4, "H"], ["Additional", 125140, 0.45, "A"]):
        ws.append(r)
    for row in range(3, 7):
        ws.cell(row, 3).number_format = "0%"
    ws["F2"], ws["F3"] = "Top", "=MAX(C3:C6)"
    wb.save(tmp_path / "r.xlsx")
    ixl = ironxl.learn(tmp_path / "r.xlsx", out=tmp_path / "r.ixl") and tmp_path / "r.ixl"
    src = _csv(tmp_path / "rates.csv", "Band,Threshold,Rate,Code\nNil,0,0,N\nBasic,13000,20%,B\nHigher,50270,0.4,H\n"
                                        "Additional,125140,45%,A\n")
    p = ironxl.plan(ixl, [src], period="2026")
    got = _values(p, "Rates")
    assert [Decimal(got[c]) for c in ("C3", "C4", "C6")] == [0, Decimal("0.2"), Decimal("0.45")], got
    assert got.get("C5") is None
    assert [e.refs for e in p.exceptions if e.kind == "invalid_value"] == [["Rates!C5"]], \
        [e.message for e in p.exceptions]
    # bare numbers both sides of 1 in a percent column: one review says why the whole column cannot be read
    src = _csv(tmp_path / "rates.csv", "Band,Threshold,Rate,Code\nNil,0,0,N\nBasic,13000,20,B\nHigher,50270,0.4,H\n"
                                        "Additional,125140,45,A\n")
    p = ironxl.plan(ixl, [src], period="2026")
    col = [e for e in p.exceptions if e.id.startswith("unclear-")]
    assert len(col) == 1 and "'Rate'" in col[0].message and "1200%" in col[0].message, [e.message for e in col]


def test_an_abbreviated_key_is_proposed_as_an_alias_of_the_absent_key_it_abbreviates(tmp_path):
    ixl = _learn(tmp_path, {"IC": [["Intercompany balances Dec 2025"], [], ["Account", "Balance"],
                                   ["Loan", 5000], ["Mgmt Fee", 300], ["Interest", 40], ["Total", "=SUM(B4:B6)"]]})
    src = _csv(tmp_path / "ic.csv", "Account,Balance\nLoan,5100\nManagement Fee,310\nInterest,45\n")
    p = ironxl.plan(ixl, [src], period="2026")
    e = next(e for e in p.exceptions if e.kind == "ambiguous")
    assert e.proposal == {"rule": "aliases", "scope": _rid(ixl, "IC"), "alias": {"Management Fee": "Mgmt Fee"}}
    assert not any(e.kind == "missing_input" for e in p.exceptions), [e.message for e in p.exceptions]


def test_a_csv_that_is_not_utf8_is_read_as_windows_1252_and_said_so(tmp_path):
    ixl = _entities(tmp_path)
    (tmp_path / "north_ltd.csv").write_bytes("Account,Balance\nRevenue,8\nCosts,-4\nCafé,0\n".encode("cp1252"))
    t = load_tables([tmp_path / "north_ltd.csv"])[0]
    assert t.encoding == "cp1252" and t.rows[-1]["Account"] == "Café"
    p = ironxl.plan(ixl, [tmp_path / "north_ltd.csv"], period="2026")
    assert any(e.severity == "info" and "read as Windows-1252" in e.message for e in p.exceptions)


def test_a_region_no_data_table_could_feed_is_proposed_no_source_and_a_spare_table_is_not(tmp_path):
    ixl = _learn(tmp_path, {"Assumptions": [["Assumptions"], ["Corporation tax rate", 0.25], ["FX GBP/USD", 1.27]],
                            "Data": [["Branch results 2025"], ["Branch", "Revenue"], ["Boston", 820], ["Austin", 290]],
                            "Report": [["Summary 2025"], ["Revenue", "=SUM(Data!B3:B4)/Assumptions!B3"],
                                       ["Tax", "=B2*Assumptions!B2"]]})
    rid = _rid(ixl, "Assumptions")
    src = _csv(tmp_path / "branches_2026.csv", "Branch,Revenue\nBoston,905\nAustin,330\n")
    e = next(e for e in ironxl.plan(ixl, [src], period="2026").exceptions if e.kind == "unbound_region")
    assert e.region_id == rid and e.proposal == {"rule": "region_policies.source", "region": rid, "source": "none"}
    other = _csv(tmp_path / "rates.csv", "Name,Rate\nVAT,0.2\n")             # a table left over may be its source
    e = next(e for e in ironxl.plan(ixl, [src, other], period="2026").exceptions if e.kind == "unbound_region")
    assert e.proposal is None
    ironxl.amend(ixl, {"region_policies": {rid: {"source": "none"}}})
    p = ironxl.plan(ixl, [src], period="2026")
    assert p.status == "ready", [e.message for e in p.exceptions]


def _orders(tmp_path, by_name: bool):
    from openpyxl.worksheet.table import Table as XLTable
    wb = Workbook()
    ws = wb.active
    ws.title = "Orders"
    ws.append(["Open orders December 2025"])
    ws.append(["Order", "Customer", "Qty", "Unit Price", "Line Total"])
    for o in (("SO-1001", "Harbor Co", 10, 25.0), ("SO-1002", "Pine & Co", 4, 120.0), ("SO-1003", "Quill Ltd", 25, 8.5),
              ("SO-1004", "Harbor Co", 2, 499.0)):
        ws.append(list(o) + ["=Orders[[#This Row],[Qty]]*Orders[[#This Row],[Unit Price]]"])
    ws.add_table(XLTable(displayName="Orders", ref="A2:E6"))
    s = wb.create_sheet("Summary")
    s["A1"], s["A3"], s["B3"] = "Order book summary", "Total", "=SUM(Orders[Line Total])"
    s["A4"], s["B4"] = "Harbor Co value", ('=SUMIFS(Orders[Line Total],Orders[Customer],"Harbor Co")' if by_name else
                                          "=B3/2")
    wb.save(tmp_path / f"o{by_name}.xlsx")
    ixl = tmp_path / f"o{by_name}.ixl"
    ironxl.learn(tmp_path / f"o{by_name}.xlsx", out=ixl)
    rid = _rid(ixl, "Orders")
    ironxl.amend(ixl, {"region_policies": {rid: {"absence": "remove", "expansion": "authorized"}},
                       "table_bindings": {rid: "orders"}})
    src = _csv(tmp_path / "orders.csv", "Order,Customer,Qty,Unit Price\nSO-1003,Quill Ltd,25,8.50\n"
                                        "SO-1101,Harbor Co,12,26.00\nSO-1103,Harbor Co.,3,499\nSO-1104,Pine & Co,6,118\n")
    return ixl, rid, src


def test_a_category_written_in_the_workbooks_spelling_is_said_and_reviewed_where_read_by_name(tmp_path):
    ixl, rid, src = _orders(tmp_path, by_name=True)
    p = ironxl.plan(ixl, [src], period="Dec 2026")
    e = next(e for e in p.exceptions if e.id.startswith("respelt-"))
    assert p.status != "ready" and e.severity == "review", [x.message for x in p.exceptions]
    assert "'Harbor Co.' (SO-1103) is written as 'Harbor Co', which Summary!B4 looks up by name" in e.message
    assert e.proposal == {"rule": "region_policies.reclassify", "region": rid, "reclassify": {"SO-1103": "Harbor Co"}}
    ironxl.amend(ixl, {"region_policies": {rid: {"reclassify": e.proposal["reclassify"]}}})
    p = ironxl.plan(ixl, [src], period="Dec 2026")
    assert p.status == "ready" and any(x.severity == "info" and x.id.startswith("respelt-") for x in p.exceptions)
    # the same respelling with nothing reading the column by name: said, and still ready
    ixl, rid, src = _orders(tmp_path, by_name=False)
    p = ironxl.plan(ixl, [src], period="Dec 2026")
    e = next(e for e in p.exceptions if e.id.startswith("respelt-"))
    assert p.status == "ready" and e.severity == "info", [x.message for x in p.exceptions]
    assert e.message == "'Harbor Co.' written as 'Harbor Co', the workbook's spelling"


def test_a_matched_key_respelt_is_flagged_only_where_read_by_name_and_settled_by_an_alias(tmp_path):
    for by_name in (True, False):
        ixl = _learn(tmp_path, {"TB": [["Trial balance FY2025"], [], ["Account", "Balance"], ["Cash", 5], ["Rent", 7],
                                       ["Wages", 9], ["Total", "=SUM(B4:B6)"]],
                                "Summary": [["Summary FY2025"], ["Rent", '=SUMIFS(TB!B4:B6,TB!A4:A6,"Rent")'
                                                                 if by_name else "=TB!B5*2"]]}, name=f"k{by_name}")
        rid = _rid(ixl, "TB")
        src = _csv(tmp_path / "tb.csv", "Account,Balance\nCash,6\nRENT,8\nWages,10\n")
        p = ironxl.plan(ixl, [src], period="2026")
        es = [e for e in p.exceptions if e.id.startswith("respelt-")]
        if not by_name:             # the workbook's spelling stays, as ever, and nothing reads it by name
            assert not es and p.status == "ready", [e.message for e in p.exceptions]
            continue
        assert [e.severity for e in es] == ["review"] and p.status != "ready", [e.message for e in p.exceptions]
        assert "'RENT' is written as 'Rent', which Summary!B2 looks up by name" in es[0].message
        assert es[0].proposal == {"rule": "aliases", "scope": rid, "alias": {"RENT": "Rent"}}
        ironxl.amend(ixl, {"aliases": {rid: es[0].proposal["alias"]}})
        p = ironxl.plan(ixl, [src], period="2026")
        assert p.status == "ready" and [e.severity for e in p.exceptions if e.id.startswith("respelt-")] == ["info"]


def test_formulas_reading_a_label_through_an_excel_table_reference_read_it_by_name(tmp_path):
    from openpyxl.worksheet.table import Table as XLTable
    for structured in (True, False):
        wb = Workbook()
        ws = wb.active
        ws.title = "TB"
        for r in (["Trial balance FY2025"], ["Code", "Account", "Balance"], ["4000", "Sales", 900],
                  ["4100", "Services", 210], ["6000", "Salaries", 150], ["6100", "Rent", 40]):
            ws.append(r)
        ws.add_table(XLTable(displayName="Accounts", ref="A2:C6"))
        s = wb.create_sheet("Summary")
        s["A1"], s["A3"] = "Summary FY2025", "Sales"
        s["B3"] = ('=SUMIFS(Accounts[Balance],Accounts[Account],"Sales")' if structured else
                   '=SUMIFS(TB!$C$3:$C$6,TB!$B$3:$B$6,"Sales")')
        s["A4"], s["B4"] = "Total", "=SUM(TB!C3:C6)"
        wb.save(tmp_path / f"t{structured}.xlsx")
        ixl = tmp_path / f"t{structured}.ixl"
        ironxl.learn(tmp_path / f"t{structured}.xlsx", out=ixl)
        src = _csv(tmp_path / "tb.csv", "Code,Account,Balance\n4000,Product sales,905\n4100,Services,230\n"
                                        "6000,Salaries,160\n6100,Rent,41\n")
        p = ironxl.plan(ixl, [src], period="2026")
        assert [e.kind for e in p.exceptions if "Account is" in e.message] == ["renamed"], (
            structured, [e.message for e in p.exceptions])


def test_a_new_category_needs_a_line_only_where_readers_list_every_category_by_name(tmp_path):
    for listing in (False, True):
        wb = Workbook()
        ws = wb.active
        ws.title = "Orders"
        ws.append(["Open orders December 2025"])
        ws.append(["Order", "Customer", "Qty", "Unit Price", "Line Total"])
        for i, o in enumerate((("SO-1001", "Harbor Co", 10, 25.0), ("SO-1002", "Pine & Co", 4, 120.0),
                               ("SO-1003", "Quill Ltd", 25, 8.5), ("SO-1004", "Harbor Co", 2, 499.0))):
            ws.append(list(o) + [f"=C{3 + i}*D{3 + i}"])
        s = wb.create_sheet("Summary")
        s["A1"], s["A3"], s["B3"] = "Order book summary", "Total", "=SUM(Orders!E3:E6)"
        if listing:         # a complete breakdown: every customer has a line
            for r, c in enumerate(("Harbor Co", "Pine & Co", "Quill Ltd"), 5):
                s.cell(r, 1, c)
                s.cell(r, 2, f"=SUMIFS(Orders!$E$3:$E$6,Orders!$B$3:$B$6,A{r})")
        else:               # one customer read by name; the others have no line
            s["A5"], s["B5"] = "Harbor Co value", '=SUMIFS(Orders!$E$3:$E$6,Orders!$B$3:$B$6,"Harbor Co")'
        wb.save(tmp_path / f"c{listing}.xlsx")
        ixl = tmp_path / f"c{listing}.ixl"
        ironxl.learn(tmp_path / f"c{listing}.xlsx", out=ixl)
        rid = _rid(ixl, "Orders")
        ironxl.amend(ixl, {"region_policies": {rid: {"absence": "remove", "expansion": "authorized"}},
                           "table_bindings": {rid: "o"}})
        src = _csv(tmp_path / "o.csv", "Order,Customer,Qty,Unit Price\nSO-1003,Quill Ltd,25,8.50\n"
                                       "SO-1101,Harbor Co,12,26.00\nSO-1102,Northwind,1,1250\n")
        p = ironxl.plan(ixl, [src], period="Dec 2026")
        es = [e for e in p.exceptions if "Northwind" in e.message]
        if listing:
            assert p.status != "ready" and [e.proposal for e in es] == [None], [e.message for e in p.exceptions]
            assert es[0].message.endswith("Summary!A5:B7 lists every category of Orders by name; add a line for "
                                          "'Northwind' in the workbook, or reclassify the record"), es[0].message
        else:
            assert p.status == "ready", [e.message for e in p.exceptions]
            assert ironxl.verify(ironxl.recreate(p, tmp_path / "c.xlsx")).status == "verified"


def _prepay(tmp_path, name="pp"):
    import datetime as dt
    wb = Workbook()
    ws = wb.active
    ws.title = "Prepayments"
    ws.append(["Prepayments schedule FY2025"])
    ws.append([])
    ws.append(["Supplier", "Description", "Invoice Amount", "Start Date", "End Date", "Days"])
    for i, (sup, d, a, s, e) in enumerate((("Aviva", "Insurance", 12000, dt.date(2025, 7, 1), dt.date(2026, 6, 30)),
                                           ("Microsoft", "Licences", 6000, dt.date(2025, 10, 1), dt.date(2026, 9, 30)),
                                           ("Landlord", "Rent", 15000, dt.date(2025, 12, 1), dt.date(2026, 2, 28)))):
        r = 4 + i
        ws.append([sup, d, a, s, e, f"=E{r}-D{r}"])
        ws[f"D{r}"].number_format = ws[f"E{r}"].number_format = "dd/mm/yyyy"
    ws.append(["Total", None, "=SUM(C4:C6)", None, None, "=SUM(F4:F6)"])
    wb.save(tmp_path / f"{name}.xlsx")
    ixl = tmp_path / f"{name}.ixl"
    ironxl.learn(tmp_path / f"{name}.xlsx", out=ixl)
    return ixl, _rid(ixl, "Prepayments")


def _serials(p, cells):
    import datetime as dt
    got = _values(p, "Prepayments")           # a date op's ISO date, as its 1900-system serial
    return [None if got.get(c) is None else (dt.date.fromisoformat(got[c]) - dt.date(1899, 12, 30)).days
            for c in cells]


def _day(y, m, d):
    import datetime as dt
    return (dt.date(y, m, d) - dt.date(1899, 12, 30)).days


def test_numeric_dates_are_read_day_first_when_a_day_above_twelve_says_so(tmp_path):
    ixl, rid = _prepay(tmp_path)
    src = _csv(tmp_path / "pp.csv", "Supplier,Description,Invoice Amount,Start Date,End Date\n"
                                    "Aviva,Insurance,13200,01/07/2026,30/06/2027\n"
                                    "Microsoft,Licences,6600,2026-10-01,2027-09-30\n"
                                    "Landlord,Rent,15000,1 Dec 2026,28/02/2027\n")
    p = ironxl.plan(ixl, [src], period="2026")
    fm = {f: c for b in p.bindings for f, c in b.field_map.items()}
    assert fm.get(_fid(ixl, "Prepayments", "Start Date")) == "Start Date", p.bindings
    assert _serials(p, ["D4", "E4", "D5", "E5", "D6", "E6"]) == [
        _day(2026, 7, 1), _day(2027, 6, 30), _day(2026, 10, 1), _day(2027, 9, 30), _day(2026, 12, 1), _day(2027, 2, 28)]
    assert not any(e.id.startswith(("date-", "unsupported-field-")) or e.kind == "invalid_value" for e in p.exceptions), \
        [e.message for e in p.exceptions]


def test_numeric_dates_nothing_orders_are_unread_until_an_order_is_approved(tmp_path):
    ixl, rid = _prepay(tmp_path)
    src = _csv(tmp_path / "pp.csv", "Supplier,Description,Invoice Amount,Start Date,End Date\n"
                                    "Aviva,Insurance,13200,01/07/2026,2027-06-30\n"
                                    "Microsoft,Licences,6600,01/10/2026,2027-09-30\n"
                                    "Landlord,Rent,15000,1 Dec 2026,02/03/2027\n")
    p = ironxl.plan(ixl, [src], period="2026")
    es = [e for e in p.exceptions if e.id.startswith("date-")]
    assert [(e.id, e.kind, e.proposal) for e in es] == [(f"date-order-{rid}", "invalid_value", {
        "rule": "region_policies.date_order", "region": rid, "options": ["dmy", "mdy"]})], [e.message for e in es]
    assert p.status != "ready" and _serials(p, ["D4", "E4", "D6", "E6"]) == [None, _day(2027, 6, 30), _day(2026, 12, 1),
                                                                             None]
    ironxl.amend(ixl, {"region_policies": {rid: {"date_order": "mdy"}}})
    p = ironxl.plan(ixl, [src], period="2026")
    assert not any(e.id.startswith("date-") or e.kind == "invalid_value" for e in p.exceptions)
    assert _serials(p, ["D4", "D5", "E6"]) == [_day(2026, 1, 7), _day(2026, 1, 10), _day(2027, 2, 3)]


def test_a_table_writing_dates_both_day_first_and_month_first_reads_none_of_its_numeric_dates(tmp_path):
    ixl, rid = _prepay(tmp_path)
    ironxl.amend(ixl, {"region_policies": {rid: {"date_order": "dmy"}}})         # no approval overrides the data
    src = _csv(tmp_path / "pp.csv", "Supplier,Description,Invoice Amount,Start Date,End Date\n"
                                    "Aviva,Insurance,13200,13/07/2026,2027-06-30\n"
                                    "Microsoft,Licences,6600,10/13/2026,2027-09-30\n"
                                    "Landlord,Rent,15000,1 Dec 2026,02/03/2027\n")
    p = ironxl.plan(ixl, [src], period="2026")
    es = [e for e in p.exceptions if e.id.startswith("date-")]
    assert [e.id for e in es] == ["date-conflict-pp"] and "'13/07/2026'" in es[0].message and \
        "'10/13/2026'" in es[0].message and es[0].proposal is None, [e.message for e in es]
    assert _serials(p, ["D4", "D5", "E6", "E4", "D6"]) == [None, None, None, _day(2027, 6, 30), _day(2026, 12, 1)]


def test_a_two_digit_year_and_a_day_the_calendar_lacks_are_no_dates(tmp_path):
    ixl, rid = _prepay(tmp_path)
    src = _csv(tmp_path / "pp.csv", "Supplier,Description,Invoice Amount,Start Date,End Date\n"
                                    "Aviva,Insurance,13200,01/07/26,30/06/2027\n"
                                    "Microsoft,Licences,6600,31/02/2026,2027-09-30\n"
                                    "Landlord,Rent,15000,01/12/2026,28/02/2027\n")
    p = ironxl.plan(ixl, [src], period="2026")
    assert _serials(p, ["D4", "D5", "D6", "E4"]) == [None, None, _day(2026, 12, 1), _day(2027, 6, 30)]
    bad = sorted(c for e in p.exceptions if e.kind == "invalid_value" for c in e.refs)
    assert bad == ["Prepayments!D4", "Prepayments!D5"], [e.message for e in p.exceptions]


def test_any_formula_comparing_a_column_with_a_name_reads_it_by_name(tmp_path):
    from ironxl.mapping.readers import name_readers
    cells = {("S", 5, 1): "Harbor Co"}.get
    got = {f: list(name_readers(f, "S", 5, 2, {}, lambda s, r, c: cells((s, r, c)))) for f in (
        '=SUMPRODUCT((T!$B$3:$B$8="Retail")*T!$C$3:$C$8)', "=SUM(IF(T!B:B<>A5,1))", '=SUMIF(T!B:B,"Harb*",T!C:C)',
        '=DSUM(T!A1:B9,"Rev",E1:E2)', '=VLOOKUP("x",T!A4:C9,2,0)', "=IF(A5=B1,1,0)")}
    assert list(got.values()) == [
        [(("T", 3, 2, 8, 2), {"Retail"})], [(("T", 1, 2, 1048576, 2), {"Harbor Co"})], [(("T", 1, 2, 1048576, 2), None)],
        [(("T", 1, 1, 9, 1), None), (("T", 1, 2, 9, 2), None)], [(("T", 4, 1, 9, 1), {"x"})],
        [(("S", 5, 1, 5, 1), None), (("S", 1, 2, 1, 2), {"Harbor Co"})]], got
    # a SUMPRODUCT picking 'Sales' out by name: renaming it in the data is review, not a silent zero
    ixl = _learn(tmp_path, {"TB": [["Trial balance FY2025"], [], ["Code", "Account", "Balance"], ["4000", "Sales", 900],
                                   ["6000", "Salaries", 150], ["6100", "Rent", 40], ["Total", None, "=SUM(C4:C6)"]],
                            "PL": [["P&L FY2025"], [], ["Sales", '=SUMPRODUCT((TB!$B$4:$B$6="Sales")*TB!$C$4:$C$6)']]})
    src = _csv(tmp_path / "tb.csv", "Code,Account,Balance\n4000,Revenue,905\n6000,Salaries,160\n6100,Rent,41\n")
    p = ironxl.plan(ixl, [src], period="2026")
    assert [e.kind for e in p.exceptions if "'Sales'" in e.message] == ["renamed"] and p.status != "ready"
    # a breakdown listing every category through SUMPRODUCT: a new category has no line (rule C)
    rows = [["Sales FY2025"], ["Customer", "Channel", "Revenue"], ["Acme", "Retail", 1000], ["Bolt", "Online", 700],
            ["Crane", "Retail", 300], ["Total", None, "=SUM(C3:C5)"]]
    ixl = _learn(tmp_path, {"Sales": rows, "Summary": [["By channel FY2025"]] + [
        [ch, f'=SUMPRODUCT((Sales!$B$3:$B$5="{ch}")*Sales!$C$3:$C$5)'] for ch in ("Retail", "Online")]}, "ch")
    rid = _rid(ixl, "Sales")
    ironxl.amend(ixl, {"region_policies": {rid: {"expansion": "authorized"}}})
    src = _csv(tmp_path / "s.csv", "Customer,Channel,Revenue\nAcme,Retail,1100\nBolt,Online,800\nCrane,Retail,350\n"
                                   "Gamma,Export,5000\n")
    p = ironxl.plan(ixl, [src], period="2026")
    assert any("lists every category of Sales by name" in e.message for e in p.exceptions if "Gamma" in e.message), \
        [e.message for e in p.exceptions]


def test_account_codes_with_decimals_are_codes_not_months(tmp_path):
    from ironxl.mapping.normalize import month_token, norm_key
    assert month_token("6000.1") is None and norm_key("6000.1") != norm_key("6000.01")
    assert month_token("2026.1") is None and norm_key("2026.1") != norm_key("2026.01")       # Excel's 2026.10
    assert [month_token(k) for k in ("2025.01", "2025-01", "01/2025", "1/2025", "2025_01", "2025/01/15")] \
        == ["month:2025-01"] * 6
    assert [month_token(k) for k in ("1-2025", "15/01/2025", "2025-1-15", "2025-01/15", "202501", 202501, "2011-12",
                                     "2025-26", "2000-01")] == [None] * 9
    ixl = _learn(tmp_path, {"TB": [["Overheads FY2025"], [], ["Account", "Description", "Amount"],
                                   ["6000.01", "Rent", 12000], ["6000.10", "Insurance", 1500],
                                   ["6000.11", "Cleaning", 2200], ["Total", None, "=SUM(C4:C6)"]]})
    src = _csv(tmp_path / "o.csv", "Account,Description,Amount\n6000.01,Rent,12500\n6000.1,Insurance,1600\n"
                                   "6000.11,Cleaning,2300\n")
    p = ironxl.plan(ixl, [src], period="2026")
    assert _values(p, "TB").get("C4") in (None, "12500"), _values(p, "TB")       # never Insurance's 1600


def test_points_against_fractions_by_the_reference_values_is_review(tmp_path):
    for i, (fmt, ref, vals, shown) in enumerate((
            ("General", (35.2, 28.1, 41), ("36.0%", "27.5%", "40.0%"), "whole numbers (35.2, 28.1)"),
            ("General", (35.2, 28.1, 41), ("0.36", "0.275", "0.4"), "only fractions"),        # (points: rule P)
            ("0.000", (0.352, 0.281, 0.41), ("36", "27.5", "40"), "fractions (0.352, 0.281)"))):
        wb = Workbook()
        ws = wb.active
        ws.title = "M"
        for r in (["Product margins FY2025"], [], ["Product", "Revenue", "Margin pct"]):
            ws.append(r)
        for j, (prod, m) in enumerate(zip(("Widgets", "Gadgets", "Gizmos"), ref)):
            ws.append([prod, 1000 * (j + 1), m])
            ws.cell(4 + j, 3).number_format = fmt
        wb.save(tmp_path / f"m{i}.xlsx")
        ixl = ironxl.learn(tmp_path / f"m{i}.xlsx", out=tmp_path / f"m{i}.ixl") and tmp_path / f"m{i}.ixl"
        fid = _fid(ixl, "M", "Margin pct")
        ironxl.amend(ixl, {"field_bindings": {_rid(ixl, "M"): {fid: "Margin"}}})
        src = _csv(tmp_path / "m.csv", "Product,Revenue,Margin\n" + "".join(
            f"{p},{900 * (j + 1)},{v}\n" for j, (p, v) in enumerate(zip(("Widgets", "Gadgets", "Gizmos"), vals))))
        p = ironxl.plan(ixl, [src], period="2026")
        es = [e for e in p.exceptions if e.kind == "invalid_value"]
        assert len(es) == 1 and shown in es[0].message and p.status != "ready", [e.message for e in p.exceptions]
        assert not any(c.startswith("C") and v is not None for c, v in _values(p, "M").items()), _values(p, "M")


def test_numeric_months_in_file_names_name_their_month(tmp_path):
    ixl = _entities(tmp_path)
    names = ("tb_202603", "tb_03_2026", "TB 2026.03", "tb_202601", "tb_20260331")
    tables = load_tables([_csv(tmp_path / f"{n}.csv", "Account,Balance\nRevenue,8\nCosts,-4\n") for n in names])
    _b, excs = bind(load_bundle(ixl).blueprint, tables, "Jan 2026")
    stale = {e.refs[0]: e.message for e in excs if e.id.startswith("period-table-")}
    assert sorted(stale) == ["TB 2026.03", "tb_03_2026", "tb_202603"], stale
    assert "named for Mar 2026, not the target period Jan 2026" in stale["tb_202603"]


def test_under_a_roll_fields_and_regions_bind_by_their_rolled_period_labels(tmp_path):
    rows = [["Sales by region Q1 2026"], ["Region", "Jan-26", "Feb-26", "Mar-26", "Quarter"]] + [
        [r, 100 + i, 110 + i, 120 + i, f"=SUM(B{3 + i}:D{3 + i})"] for i, r in enumerate(("North", "South"))]
    ixl = _learn(tmp_path, {"Sales": rows + [["Total", "=SUM(B3:B4)", "=SUM(C3:C4)", "=SUM(D3:D4)", "=SUM(E3:E4)"]]})
    for months, ready in ((("Apr", "May", "Jun"), True), (("Jan", "Feb", "Mar"), False)):
        src = _csv(tmp_path / "s.csv", "Region," + ",".join(f"{m}-26" for m in months) + "\nNorth,1,2,3\nSouth,4,5,6\n")
        p = ironxl.plan(ixl, [src], period="Q2 2026")
        assert (p.status == "ready") == ready and (_values(p, "Sales").get("B3") == "1") == ready, \
            (months, p.status, _values(p, "Sales"))
    # a month-on-month sheet: the prior month's column is the one headed for it after the roll
    ixl = _learn(tmp_path, {"BS": [["Balance sheet"], ["Account", "Dec 2025", "Nov 2025", "Movement"],
                                   ["Cash", 1200, 1100, "=B3-C3"], ["Equity", -2100, -1800, "=B4-C4"],
                                   ["Total", "=SUM(B3:B4)", "=SUM(C3:C4)", "=SUM(D3:D4)"]]}, "bs")
    src = _csv(tmp_path / "bs.csv", "Account,Jan 2026,Dec 2025\nCash,1500,1200\nEquity,-2400,-2100\n")
    fm = ironxl.plan(ixl, [src], period="Jan 2026").bindings[0].field_map
    assert sorted(fm.values()) == ["Dec 2025", "Jan 2026"] and fm[_fid(ixl, "BS", "Nov 2025")] == "Dec 2025", fm
    # a sheet per month: regions are named by their rolled titles
    ixl = _learn(tmp_path, {s: [[f"TB {s} 2026"], ["Account", "Balance"], ["Cash", 1 + k], ["Costs", 2 + k],
                                ["Total", "=SUM(B3:B4)"]] for k, s in enumerate(("Jan", "Feb", "Mar"))}, "tb")
    tables = [_csv(tmp_path / f"tb_{m}_2026.csv", f"Account,Balance\nCash,{k}\nCosts,{k}\n")
              for k, m in enumerate(("apr", "may", "jun"))]
    p = ironxl.plan(ixl, tables, period="Q2 2026")
    assert {b.region_id.split("-")[0]: b.table for b in p.bindings} == {
        "jan": "tb_apr_2026", "feb": "tb_may_2026", "mar": "tb_jun_2026"}, [e.message for e in p.exceptions]


def test_compact_year_month_codes_are_accounts_not_months_folded_across_years(tmp_path):
    ixl = _learn(tmp_path, {"TB": [["Trial balance FY2025"], [], ["Account", "Balance"], ["202503", 100],
                                   ["202504", 200], ["Total", "=SUM(B4:B5)"]]})
    rid = _rid(ixl, "TB")
    ironxl.amend(ixl, {"table_bindings": {rid: "tb"}})
    p = ironxl.plan(ixl, [_csv(tmp_path / "tb.csv", "Account,Balance\n202603,300\n202604,400\n")], period="2026")
    assert {e.status for e in p.ledger} <= {"new", "quarantined"} and len(p.ledger) == 2, p.ledger      # not mapped
    assert not any(v in ("300", "400") for c, v in _values(p, "TB").items() if c in ("B4", "B5")), _values(p, "TB")
    assert sorted(e.id.rsplit("-", 1)[1] for e in p.exceptions if e.kind == "missing_input") == ["4", "5"]
