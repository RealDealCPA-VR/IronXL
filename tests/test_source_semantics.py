"""Source values and labels are read unambiguously or not at all: number formats, currencies, scales, years,
source-file encodings and headers. Nothing ambiguous is written as if it were certain."""
import copy
import datetime as dt
import json
import re
import zipfile
from collections import Counter
from decimal import Decimal
from pathlib import Path

import generator as G
import openpyxl
import pytest
from conftest import section10_rules
from openpyxl import Workbook

import ironxl
from ironxl.adapters.data import load_tables
from ironxl.errors import InvalidInputError
from ironxl.infer.regions import years_in
from ironxl.infer.roles import unit_from_format
from ironxl.mapping.matcher import _scale, calibration
from ironxl.mapping.normalize import column_rules as norm_rules
from ironxl.mapping.normalize import (currencies, decimal_mark, fiscal_start, header_similarity, month_token, norm_key,
                                      parse_number)
from ironxl.verify.sources import column_rules, key_text, read_source, to_decimal


def _plan(bundle, tmp_path, tb_header, tb_rows, monthly=None, period="2026"):
    tb = G.write_csv(tmp_path / "tb.csv", tb_header, tb_rows)
    mon = G.write_csv(tmp_path / "monthly.csv", *(monthly or G.monthly_2026_rows()))
    return ironxl.plan(bundle, [tb, mon], period=period)


def _tb_values(p):
    return [o["value"] for o in p.operations if o.get("sheet") == "TB" and o["op"] == "set_value" and o["col"] == 3]


# --- numbers --------------------------------------------------------------------------------------------------
@pytest.mark.parametrize("raw,want", [("1,234.50", Decimal("1234.50")), ("1,234", Decimal(1234)), ("(1,000)", -1000),
                                      ("12%", Decimal("0.12")), ("1e3", 1000), ("9.99999999999999E+307",
                                                                               Decimal("9.99999999999999E+307"))])
def test_unambiguous_numbers_parse(raw, want):
    assert parse_number(raw)[:2] == (want, "ok")


@pytest.mark.parametrize("raw", ["1,5", "1.234,56", "1 234,56", "1010000,00", "12,34,567", "1,2345",
                                 "1e400", Decimal("1e308"), 10 ** 400, float("inf"), "$1 EUR"])
def test_ambiguous_or_out_of_range_numbers_are_invalid(raw):
    assert parse_number(raw)[1] == "invalid"


def test_decimal_comma_source_is_not_written_off_by_100(tmp_path, amended):
    hdr, rows = G.tb_2026_rows(include_insurance=True)
    lines = [";".join(hdr)] + [";".join([f"{r[0]:.2f}".replace(".", ","), r[1], r[2]]) for r in rows]
    (tmp_path / "tb.csv").write_text("\n".join(lines) + "\n", encoding="utf-8")
    mon = G.write_csv(tmp_path / "monthly.csv", *G.monthly_2026_rows())
    p = ironxl.plan(amended, [tmp_path / "tb.csv", mon], period="2026")
    assert p.status != "ready"
    assert not any(v not in (None, "0") for v in _tb_values(p))


# --- currency and scale ---------------------------------------------------------------------------------------
def test_currency_is_detected():
    assert parse_number("€1,000.00")[::2] == (Decimal("1000.00"), "EUR")
    assert parse_number("100 GBP")[2] == "GBP" and parse_number("100")[2] is None


def test_values_in_another_currency_are_invalid(tmp_path, amended):
    hdr, rows = G.tb_2026_rows(include_insurance=True)
    rows = [[f"€{r[0]:,.2f}" if i % 2 else f"{r[0]:.2f} GBP", r[1], r[2]] for i, r in enumerate(rows)]
    p = _plan(amended, tmp_path, hdr, rows)
    assert p.status != "ready"
    assert all(v is None for v in _tb_values(p))
    ok = _plan(amended, tmp_path, hdr, [[f"${r[0]:,.2f}", r[1], r[2]] for r in G.tb_2026_rows(include_insurance=True)[1]])
    assert "1010000.00" in _tb_values(ok)          # the region's own currency is accepted


@pytest.mark.parametrize("title,scale", [("Amounts in $k", 1000), ("Amounts ($m)", 1_000_000), ("$000", 1000),
                                         ("Amount (000s)", 1000), ("Amounts in USD", 1)])
def test_scale_marked_by_currency_symbol(title, scale):
    assert _scale(title) == scale


# --- years ----------------------------------------------------------------------------------------------------
@pytest.mark.parametrize("raw,tok", [("Jan", "month:01"), ("2023-01", "month:2023-01"), ("Jan 2025", "month:2025-01"),
                                     ("01/2024", "month:2024-01"), (dt.datetime(2024, 1, 1), "month:2024-01"),
                                     ("Marketing", None)])
def test_month_token_keeps_the_year(raw, tok):
    assert month_token(raw) == tok


def test_only_the_target_year_matches_a_yearless_month():
    assert norm_key("2026-03", "2026") == norm_key("Mar") == "month:03"
    assert norm_key("2023-03", "2026") == "month:2023-03"


def test_monthly_data_of_another_year_is_not_placed_under_the_new_period(tmp_path, amended):
    hdr, rows = G.tb_2026_rows(include_insurance=True)
    p = _plan(amended, tmp_path, hdr, rows, (["month", "expenses", "revenue"],
                                             [[f"2023-{i:02d}", 1, 2] for i in range(1, 13)]))
    assert p.status != "ready"
    assert not any(o.get("sheet") == "Monthly" and o["op"] == "set_value" and o.get("value") in ("1", "2")
                   for o in p.operations)
    mh, mrows = G.monthly_2026_rows()
    p = _plan(amended, tmp_path, hdr, rows, (mh, mrows + [["2025-12", 1, 2]]))
    assert any(e.kind == "period" and "2025-12" in e.message for e in p.exceptions)
    assert p.status != "ready"


@pytest.mark.parametrize("note,kept", [("Note: office lease expires in 2030", "2030"),
                                       ("Company founded in 1998", "1998")])
def test_years_in_notes_neither_set_nor_follow_the_period(tmp_path, note, kept):
    ref = G.annual_report(tmp_path / "reference.xlsx")
    wb = openpyxl.load_workbook(ref)
    wb["Income Statement"]["A26"] = note
    wb.save(ref)
    b = ironxl.learn(ref, out=tmp_path / "r.ixl")
    assert b.blueprint.period.reference == "2025"
    assert "Income Statement!A26" not in b.blueprint.period.cells
    (tmp_path / "rules.json").write_text(json.dumps(section10_rules(tmp_path / "r.ixl")))
    ironxl.amend(tmp_path / "r.ixl", tmp_path / "rules.json")
    p = _plan(tmp_path / "r.ixl", tmp_path, *G.tb_2026_rows(include_insurance=True))
    relabels = {o["cell"]: o["value"] for o in p.operations if "period" in str(o.get("reason"))}
    assert relabels["B3"] == "FY2026" and relabels["C3"] == "FY2025"
    assert not any(kept in str(v) or note[:10] in str(v) for v in relabels.values())


# --- field types ----------------------------------------------------------------------------------------------
def test_date_input_fields_take_the_source_dates(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "TB"
    ws.append(["Report 2025"])
    ws.append(["Account", "Date", "Balance"])
    for i, (a, v) in enumerate([("Cash", 1.5), ("Bank", 2.25), ("AR", 3)], start=3):
        ws.append([a, dt.datetime(2025, 1, i), v])
    ws.append(["Total", None, "=SUM(C3:C5)"])
    wb.save(tmp_path / "r.xlsx")
    ironxl.learn(tmp_path / "r.xlsx", out=tmp_path / "r.ixl")
    src = G.write_csv(tmp_path / "d.csv", ["Account", "Date", "Balance"],
                      [["Cash", "2026-01-03", "10"], ["Bank", "2026-01-04", "20"], ["AR", "2026-01-05", "30"]])
    p = ironxl.plan(tmp_path / "r.ixl", [src], period="2026")
    assert p.bindings[0].field_map == {"date": "Date", "balance": "Balance"}
    assert not any(e.kind in ("unsupported", "invalid_value") for e in p.exceptions)
    from ironxl.writer.recreate import execute
    execute(p, p._bundle, tmp_path / "o.xlsx", overwrite=True, allow_partial=True)
    assert [(o["value"], o["type"]) for o in p.operations if o["op"] == "set_value" and o["col"] == 2] == [
        (f"2026-01-0{d}", "date") for d in (3, 4, 5)]
    assert [r[0].value for r in openpyxl.load_workbook(tmp_path / "o.xlsx")["TB"]["B3:B5"]] == [
        dt.datetime(2026, 1, d) for d in (3, 4, 5)]

    def shift(ops, pl):             # a date written a day out: the independent reading says so
        _ready(pl)
        next(o for o in ops if o["op"] == "set_value" and o["cell"] == "B4")["value"] = "2026-01-05"
    rec = _forged(tmp_path, p, shift)
    assert rec.status == "fail" and any("TB!B4" in i and "2026-01-04" in i for i in rec.items), rec.items


# --- source files ---------------------------------------------------------------------------------------------
def test_csv_trailing_empty_columns_are_dropped(tmp_path):
    (tmp_path / "a.csv").write_text("account,amount,,\nRent,100,,\nSalaries,200,,\n", encoding="utf-8")
    t = load_tables([tmp_path / "a.csv"])[0]
    assert t.columns == ["account", "amount"] and not t.malformed


def test_csv_encodings(tmp_path):
    (tmp_path / "u16.csv").write_text("account,amount\nCafé,100\n", encoding="utf-16")
    assert load_tables([tmp_path / "u16.csv"])[0].rows == [{"account": "Café", "amount": "100"}]
    (tmp_path / "cp.csv").write_bytes("account,amount\nCafé,100\n".encode("cp1252"))
    t = load_tables([tmp_path / "cp.csv"])[0]          # not UTF-8: cp1252, said so
    assert t.rows == [{"account": "Café", "amount": "100"}] and t.encoding == "cp1252"


def _xlsx(path, rows, dimension=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "tb"
    for r in rows:
        ws.append(r)
    wb.save(path)
    if dimension:
        with zipfile.ZipFile(path) as z:
            parts = [(i, z.read(i.filename)) for i in z.infolist()]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in parts:
                if info.filename == "xl/worksheets/sheet1.xml":
                    data = re.sub(rb'<dimension ref="[^"]*"', f'<dimension ref="{dimension}"'.encode(), data)
                z.writestr(info, data)
    return path


def test_xlsx_source_reads_every_row_despite_a_stale_dimension(tmp_path):
    p = _xlsx(tmp_path / "a.xlsx", [["account", "amount"], ["Rent", 100], ["Salaries", 200], ["Tax", 5]], "A1:B2")
    t = load_tables([p])[0]
    assert (t.name, t.format, t.columns) == ("a:tb", "xlsx", ["account", "amount"])
    assert [r["account"] for r in t.rows] == ["Rent", "Salaries", "Tax"] and t.lines == [2, 3, 4]


@pytest.mark.parametrize("header", [["amount", "account", "amount"], [None, "col1"]])
def test_xlsx_source_duplicate_headers_are_refused(tmp_path, header):
    p = _xlsx(tmp_path / "a.xlsx", [header, [1, "Rent", 2]])
    with pytest.raises(InvalidInputError, match="duplicate"):
        load_tables([p])


def test_json_sources(tmp_path):
    (tmp_path / "a.json").write_text(json.dumps([{"account": "Rent", "amount": 1}, 5]), encoding="utf-8")
    t = load_tables([tmp_path / "a.json"])[0]
    assert (t.name, t.format, t.columns, t.rows[0]) == ("a", "json", ["account", "amount"],
                                                        {"account": "Rent", "amount": 1})
    assert t.malformed == {2: "record is not an object"}
    (tmp_path / "b.json").write_text(json.dumps({"tables": {"x": [{"k": 1}], "y": [{"k": {"n": 1}}]}}))
    x, y = load_tables([tmp_path / "b.json"])
    assert (x.name, y.name, y.malformed) == ("x", "y", {1: "record holds nested values that cannot be placed in a cell"})
    (tmp_path / "c.json").write_text('{"rows": []}')
    with pytest.raises(InvalidInputError):
        load_tables([tmp_path / "c.json"])


def test_region_currency_is_a_whole_word():
    assert currencies("Caduceus Holdings") == set()          # not CAD
    assert currencies("Amounts in CAD") == {"CAD"}


# --- second review --------------------------------------------------------------------------------------------
_MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def _monthly(tmp_path, title, keys, data, period):
    wb = Workbook()
    ws = wb.active
    ws.title = "Monthly"
    ws["A1"] = title
    ws.append([])
    ws.append(["Month", "Sales"])
    for i, k in enumerate(keys):
        ws.append([k, 50 + i])
    ws.append(["Total", "=SUM(B4:B15)"])
    wb.save(tmp_path / "r.xlsx")
    ironxl.learn(tmp_path / "r.xlsx", out=tmp_path / "r.ixl")
    src = G.write_csv(tmp_path / "d.csv", ["month", "sales"], data)
    p = ironxl.plan(tmp_path / "r.ixl", [src], period=period)
    return p, {o["cell"]: o.get("value") for o in p.operations if o["op"] == "set_value"}


def test_dated_month_labels_follow_the_period(tmp_path):
    p, vals = _monthly(tmp_path, "Monthly Sales 2025", [f"{m} 2025" for m in _MON],
                       [[f"2026-{i + 1:02d}", 100 + i] for i in range(12)], "2026")
    assert p.status == "ready"
    assert [vals[f"A{r}"] for r in range(4, 16)] == [f"{m} 2026" for m in _MON]
    assert [vals[f"B{r}"] for r in range(4, 16)] == [str(100 + i) for i in range(12)]


def test_fiscal_month_axis_named_by_end_year(tmp_path):
    data = [[f"{2024 if i < 6 else 2025}-{(i + 6) % 12 + 1:02d}", 100 + i] for i in range(12)]
    p, vals = _monthly(tmp_path, "Monthly Sales FY2025 (Jul 2024 - Jun 2025)", _MON[6:] + _MON[:6], data, "2025")
    assert p.status == "ready" and [vals[f"B{r}"] for r in range(4, 16)] == [str(100 + i) for i in range(12)]


def test_fiscal_year_named_by_start_year_is_review_not_wrong(tmp_path):
    data = [[f"{2025 if i < 6 else 2026}-{(i + 6) % 12 + 1:02d}", 100 + i] for i in range(12)]
    p, vals = _monthly(tmp_path, "Monthly Sales FY2024", _MON[6:] + _MON[:6], data, "2025")
    assert p.status != "ready"
    assert not any(v and v.isdigit() and int(v) >= 100 for v in vals.values())


def test_reference_is_the_latest_header_year(tmp_path):
    wb = Workbook()
    ws = wb.active
    for r in [["Operating budget"], [], ["Account", "Budget 2025", "Actual 2024", "Change vs 2024"],
              ["Rent", 100, 90, "=B4-C4"], ["Salaries", 200, 180, "=B5-C5"], ["Travel", 30, 25, "=B6-C6"],
              ["Total", "=SUM(B4:B6)", "=SUM(C4:C6)", "=SUM(D4:D6)"]]:
        ws.append(r)
    wb.save(tmp_path / "b.xlsx")
    assert ironxl.learn(tmp_path / "b.xlsx", out=tmp_path / "b.ixl").blueprint.period.reference == "2025"


@pytest.mark.parametrize("raw,want", [("-$1,234", -1234), ("$(1,234)", -1234), ("($1,234)", -1234),
                                      ("1,234.5 %", Decimal("12.345")), ("CAD 1,234", 1234), ("US$1,234", 1234)])
def test_number_formats(raw, want):
    assert parse_number(raw)[:2] == (want, "ok")


def test_dot_groups_are_ambiguous_where_decimals_use_a_comma(tmp_path):
    assert parse_number("1.100")[:2] == (Decimal("1.100"), "ok")
    assert parse_number("1.100", ",")[1] == parse_number("1,100", ",")[1] == "invalid"
    assert decimal_mark(["1.100", "2.200,50"]) == "," and decimal_mark(["1.100", "1,234.50"]) == "."
    _, vals = _tb_source(tmp_path, "account;balance\nRent;1.100\nSalaries;2.200\nTravel;330\n")
    assert vals == [None, None, "330"]
    _, vals = _tb_source(tmp_path, "account,balance\nRent,1.100\nSalaries,2.200\nTravel,330.5\n")
    assert vals == ["1.100", "2.200", "330.5"]


def _tb_source(tmp_path, csv_text):
    if not (tmp_path / "t.ixl").exists():
        wb = Workbook()
        ws = wb.active
        ws.title = "TB"
        for r in [["Trial balance FY2025"], [], ["Account", "Balance"], ["Rent", 100], ["Salaries", 200],
                  ["Travel", 30], ["Total", "=SUM(B4:B6)"]]:
            ws.append(r)
        wb.save(tmp_path / "t.xlsx")
        ironxl.learn(tmp_path / "t.xlsx", out=tmp_path / "t.ixl")
    (tmp_path / "s.csv").write_text(csv_text, encoding="utf-8")
    p = ironxl.plan(tmp_path / "t.ixl", [tmp_path / "s.csv"], period="2026")
    return p, [o.get("value") for o in p.operations if o["op"] == "set_value" and o["cell"][0] == "B"]


def test_marked_values_need_one_currency_when_the_region_names_none(tmp_path):
    p, vals = _tb_source(tmp_path, "account,balance\nRent,\"$1,100\"\nSalaries,-$2\nTravel,$330\n")
    assert p.status == "ready" and vals == ["1100", "-2", "330"]
    p, vals = _tb_source(tmp_path, "account,balance\nRent,$1\nSalaries,€2\nTravel,3\n")
    assert p.status != "ready" and vals == [None, None, None]


def test_underscore_separates_currency_and_scale_marks(tmp_path, amended):
    assert currencies("balance_eur") == {"EUR"} and currencies("AmountUSD") == set() and _scale("amount_000s") == 1000
    hdr, rows = G.tb_2026_rows(include_insurance=True)
    for col, why in [("balance_eur", "currency"), ("balance_000s", "scale")]:
        p = _plan(amended, tmp_path, [col] + hdr[1:], rows)
        e = next(e for e in p.exceptions if e.kind == "missing_field" and "balance" in e.id)
        assert e.proposal["candidates"] == [] and why in e.proposal["rejected"][col]


def test_ignore_rules_compare_months_of_the_target_period(tmp_path, amended):
    ironxl.amend(amended, {"ignore_keys": ["Dec"]})
    hdr, rows = G.tb_2026_rows(include_insurance=True)
    p = _plan(amended, tmp_path, hdr, rows, G.monthly_2026_rows(12))
    assert [e.status for e in p.ledger if e.table == "monthly" and e.key == "2026-12"] == ["ignored"]


def test_independent_reconciliation_reads_sources_the_same_way(tmp_path):
    data = [[f"{2024 if i < 6 else 2025}-{(i + 6) % 12 + 1:02d}", 100 + i] for i in range(12)]
    p, _ = _monthly(tmp_path, "Monthly Sales FY2025 (Jul 2024 - Jun 2025)", _MON[6:] + _MON[:6], data, "2025")
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "fiscal.xlsx")).status == "verified"
    for name, text in [("eu", "account;balance\nRent;1.100\nSalaries;2.200\nTravel;330\n"),
                       ("usd", "account,balance\nRent,\"$1,100\"\nSalaries,-$2\nTravel,$330.5\n")]:
        p, _ = _tb_source(tmp_path, text)
        rep = ironxl.verify(ironxl.recreate(p, tmp_path / f"{name}.xlsx", allow_partial=True))
        assert rep.status == ("verified" if name == "usd" else "review_required"), rep.human()


# --- third review ---------------------------------------------------------------------------------------------
@pytest.mark.parametrize("months,start", [([7, 8, 9, 10, 11, 12, 1, 2, 3, 4, 5, 6], 7), (list(range(4, 13)), 1),
                                          (list(range(12, 0, -1)), 1), ([7, 8, 9], 1)])
def test_only_a_wrapping_ascending_axis_is_fiscal(months, start):
    assert fiscal_start(months) == start


def test_calendar_axis_not_starting_in_january_takes_no_prior_year_data(tmp_path):
    keys = _MON[3:]
    p, vals = _monthly(tmp_path, "Monthly Sales FY2026", keys, [[f"2025-{i:02d}", 100 + i] for i in range(4, 13)],
                       "2026")
    assert p.status != "ready" and not any(v and v.isdigit() and int(v) >= 100 for v in vals.values())


def test_two_digit_years_are_read_and_relabelled(tmp_path):
    assert month_token("Jan-25") == "month:2025-01" and key_text("Jan-25") == "month:2025-01"
    p, vals = _monthly(tmp_path, "Monthly Sales FY25", [f"{m}-25" for m in _MON],
                       [[f"2026-{i + 1:02d}", 100 + i] for i in range(12)], "2026")
    assert p.status == "ready" and vals["A1"] == "Monthly Sales FY26" and vals["A4"] == "Jan-26"
    p, vals = _monthly(tmp_path, "Monthly Sales FY25", [f"{m}-25" for m in _MON],
                       [[f"2025-{i + 1:02d}", 100 + i] for i in range(12)], "2026")
    assert p.status != "ready"


def test_fiscal_keys_with_years_are_all_relabelled(tmp_path):
    keys = [f"{m} 2024" for m in _MON[6:]] + [f"{m} 2025" for m in _MON[:6]]
    data = [[f"{2025 if i < 6 else 2026}-{(i + 6) % 12 + 1:02d}", 100 + i] for i in range(12)]
    p, vals = _monthly(tmp_path, "Monthly Sales FY2025", keys, data, "2026")
    assert p.status == "ready" and vals["A4"] == "Jul 2025" and vals["A15"] == "Jun 2026"


def test_quarter_keys_of_another_year_do_not_match(tmp_path):
    assert norm_key("Q1 2025", "2025") == norm_key("Q1 2026", "2026") != norm_key("Q1 2025", "2026")
    assert key_text("Q1 2025", "2025") == key_text("Q1 2026", "2026") != key_text("Q1 2025", "2026")
    q = [f"Q{i} 2025" for i in range(1, 5)]
    p, vals = _monthly(tmp_path, "Quarterly FY2025", q, [[k, 100] for k in q], "2026")
    assert p.status != "ready" and "100" not in vals.values()


def _pct_plan(tmp_path, margins):
    wb = Workbook()
    ws = wb.active
    for r in [["KPIs FY2025"], [], ["Region", "Revenue", "Margin"]] + \
            [[a, 1000 * i, 0.1 * i] for i, a in enumerate(["North", "South", "East"], 1)]:
        ws.append(r)
    for r in (4, 5, 6):
        ws.cell(r, 3).number_format = "0.0%"
    wb.save(tmp_path / "k.xlsx")
    ironxl.learn(tmp_path / "k.xlsx", out=tmp_path / "k.ixl")
    src = G.write_csv(tmp_path / "k.csv", ["region", "revenue", "margin"],
                      [[a, 1, m] for a, m in zip(["North", "South", "East"], margins)])
    p = ironxl.plan(tmp_path / "k.ixl", [src], period="2026")
    return p, [o.get("value") for o in p.operations if o["op"] == "set_value" and o["cell"][0] == "C"]


@pytest.mark.parametrize("margins,want", [(["12.5", "13", "9"], [None] * 3),
                                          (["12.5%", "13", "9%"], ["0.125", None, "0.09"]),   # each on its own
                                          (["12.5%", "13%", "9%"], ["0.125", "0.13", "0.09"]),
                                          (["0.125", "0.13", "0.09"], ["0.125", "0.13", "0.09"])])
def test_percent_values_are_read_only_when_unambiguous(tmp_path, margins, want):
    p, vals = _pct_plan(tmp_path, margins)
    assert vals == want and (p.status == "ready") == (None not in want)
    assert (column_rules(None, margins, percent=True)[0] is False) == all(w is None for w in want)   # else by value


def test_dot_thousands_need_a_decimal_point_elsewhere_in_the_column(tmp_path):
    for col, want in [(["1.100", "2.300", "950", "12.000"], None), (["1.100", "2.35", "950"], "."),
                      (["1.100", "1,234"], ".")]:
        assert decimal_mark(col) == want and column_rules(None, col)[1] == want
    assert parse_number("1.100", None)[1] == "invalid" and to_decimal("1.100", None, None) == (None, False)
    (tmp_path / "k.tsv").write_text("account\tbalance\nRent\t1.100\nSalaries\t2.300\nTravel\t12.000\n")
    _tb_source(tmp_path, "account,balance\nRent,1\n")
    p = ironxl.plan(tmp_path / "t.ixl", [tmp_path / "k.tsv"], period="2026")
    assert [o.get("value") for o in p.operations if o["op"] == "set_value" and o["cell"][0] == "B"] == [None] * 3


def test_both_readers_agree_on_delimiter_and_blank_headers(tmp_path):
    (tmp_path / "a.csv").write_text('"Account, GL";Amount\nRent;100\n', encoding="utf-8")
    (tmp_path / "c.csv").write_text("account,,amount\nRent,x,1\n", encoding="utf-8")
    _xlsx(tmp_path / "b.xlsx", [["account", None, "amount"], ["Rent", "x", 1]])
    for f in ("a.csv", "c.csv", "b.xlsx"):
        t = load_tables([tmp_path / f])[0]
        assert list(read_source(tmp_path / f)[t.name][0][1]) == t.columns


def test_a_scale_in_the_field_header_is_the_field_scale(tmp_path):
    wb = Workbook()
    ws = wb.active
    for r in [["KPIs FY2025"], [], ["Region", "Revenue ($000)"], ["North", 950], ["South", 1900], ["Total", "=B4+B5"]]:
        ws.append(r)
    wb.save(tmp_path / "s.xlsx")
    ironxl.learn(tmp_path / "s.xlsx", out=tmp_path / "s.ixl")
    src = G.write_csv(tmp_path / "s.csv", ["region", "Revenue ($000)"], [["North", 1000], ["South", 2000]])
    assert ironxl.plan(tmp_path / "s.ixl", [src], period="2026").status == "ready"


def test_unreadable_percent_column_is_review_not_a_reconciliation_failure(tmp_path):
    p, _ = _pct_plan(tmp_path, ["12.5", "13", "9"])
    rep = ironxl.verify(ironxl.recreate(p, tmp_path / "k_out.xlsx", allow_partial=True))
    assert rep.status == "review_required", rep.human()


# --- fourth review --------------------------------------------------------------------------------------------
def _book(tmp_path, rows, data, fmt=None, rules=None, period="2026"):
    """Learn a one-sheet workbook (``rows`` from A1; ``fmt``: number format of column B) and plan the CSV
    ``data`` (header first) for ``period``: (plan, {cell: planned value})."""
    wb = Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    for c in ws["B"]:
        c.number_format = fmt or c.number_format
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl", rules=rules)
    p = ironxl.plan(tmp_path / "w.ixl", [G.write_csv(tmp_path / "w.csv", data[0], data[1:])], period=period)
    return p, {o["cell"]: o.get("value") for o in p.operations if o["op"] == "set_value"}


def _rows(title, header, rows):
    return [[title], [], header] + rows + [["Total", f"=SUM(B4:B{len(rows) + 3})"]]


def test_only_a_month_and_dash_or_apostrophe_make_a_two_digit_year(tmp_path):
    assert years_in("Quarter ended March 31") == years_in("For the year ended December 31") == []
    assert years_in("Jan'25") == years_in("FY25") == ["2025"] and month_token("Jan 25") is None
    p, vals = _book(tmp_path, [["Income statement"], ["For the year ended December 31"], ["Account", "FY2025"],
                               ["Revenue", 500], ["Costs", 300]], [["account", "FY2026"], ["Revenue", 510],
                                                                  ["Costs", 310]])
    assert p.status == "ready" and vals["B3"] == "FY2026" and (vals["B4"], vals["B5"]) == ("510", "310")


def test_labels_naming_other_years_leave_the_period_to_review(tmp_path):
    p, vals = _book(tmp_path, [["Sales report FY2025"], ["Vision 2030 programme"], ["Region", "Sales"],
                               ["North", 500], ["South", 300]], [["region", "sales"], ["North", 1], ["South", 2]])
    assert p.status != "ready" and any(e.id == "period-unclear" for e in p.exceptions)
    assert "A1" not in vals and "A2" not in vals


def test_a_dollar_with_letters_is_its_own_currency(tmp_path):
    assert currencies("A$5") == {"AUD"} and currencies("Z$5") == {"Z$"} and currencies("$5") == {"USD"}
    assert to_decimal("A$5", "USD") == to_decimal("$5", "AUD") == (None, False)
    assert unit_from_format("[$A$-C09]#,##0") == "AUD" and unit_from_format("[$-409]mmmm d, yyyy") == "date"
    rows = _rows("Sales FY2025", ["Region", "Sales"], [["North", 100], ["South", 200]])
    p, vals = _book(tmp_path, rows, [["region", "sales"], ["North", "$510"], ["South", "$310"]], "[$A$-C09]#,##0")
    assert p.status != "ready" and (vals["B4"], vals["B5"]) == (None, None)


def test_years_in_row_keys_are_not_period_labels(tmp_path):
    keys = ["2024 - Accrued payroll", "2025 - Accrued bonus", "Term loan 2024", "1000"]
    p, vals = _book(tmp_path, _rows("Trial balance FY2025", ["Account", "Balance"], [[k, 1] for k in keys]),
                    [["account", "balance"]] + [[k, 10 + i] for i, k in enumerate(keys)])
    assert p.status == "ready" and not any(c[0] == "A" and c != "A1" for c in vals)
    assert [vals[f"B{r}"] for r in range(4, 8)] == ["10", "11", "12", "13"]
    assert norm_key("Term loan 2024", "2025") == key_text("Term loan 2024", "2025") == "term loan 2024"
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"


def test_numeric_codes_are_keys_compared_as_text(tmp_path):
    assert norm_key(123) == key_text(123) == "123" != norm_key("00123")
    codes = ["1000", "1100", "2025", "3000"]
    p, vals = _book(tmp_path, _rows("Trial balance FY2025", ["Account", "Balance"], [[k, 1] for k in codes]),
                    [["account", "balance"]] + [[k, 10 + i] for i, k in enumerate(codes)])
    assert p.status == "ready" and "A6" not in vals and vals["B6"] == "12"


def test_values_beyond_fifteen_significant_digits_are_invalid():
    for raw in ("333.333333333333333333", 12345678901234567, "12,345,678,901,234,567"):
        assert parse_number(raw)[1] == "invalid" and to_decimal(raw) == (None, False), raw
    for raw in ("123456789012345000", "1.10000000000000000", 1 / 3):
        assert parse_number(raw)[1] == "ok" and to_decimal(raw)[1], raw


def test_a_year_column_dates_its_records_even_when_ignored(tmp_path):
    rows = _rows("Monthly sales 2025", ["Month", "Sales"], [[m, 100] for m in _MON[:3]])
    for year, ready in ((2025, False), (2026, True)):
        p, vals = _book(tmp_path, rows, [["year", "month", "sales"]] + [[year, m, 10] for m in _MON[:3]],
                        rules={"ignore_columns": {"*": ["year"]}})
        assert (p.status == "ready") == ready and (vals.get("B4") == "10") == ready
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"


def test_a_field_whose_every_sign_flips_is_review(tmp_path):
    rows = _rows("Liabilities FY2025", ["Account", "Balance"], [["Payables", 500], ["Accrued", 600]])
    p, _ = _book(tmp_path, rows, [["account", "balance"], ["Payables", "(510)"], ["Accrued", "610-"]])
    assert p.status != "ready" and any(e.kind == "sign" for e in p.exceptions)
    p, _ = _book(tmp_path, rows, [["account", "balance"], ["Payables", "(510)"], ["Accrued", "610"]])
    assert p.status == "ready"


def test_a_two_year_axis_takes_both_years_of_the_new_period(tmp_path):
    keys = [f"Q{q} {y}" for y in (2024, 2025) for q in range(1, 5)]
    p, vals = _book(tmp_path, _rows("Sales by quarter FY2025", ["Period", "Sales"], [[k, 1] for k in keys]),
                    [["period", "sales"]] + [[f"Q{q} {y}", y + q] for y in (2025, 2026) for q in range(1, 5)])
    assert p.status == "ready" and [vals[f"A{r}"] for r in (4, 11)] == ["Q1 2025", "Q4 2026"]
    assert [vals[f"B{r}"] for r in (4, 11)] == ["2026", "2030"]
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"


def test_ytd_is_not_an_amount_and_header_years_are_relative(tmp_path):
    assert header_similarity("Amount", "YTD") < calibration()["auto_accept"]
    p, vals = _book(tmp_path, [["Balance sheet"], [], ["Account", "2025"], ["Cash", 5], ["Debt", 6]],
                    [["account", "2026"], ["Cash", 7], ["Debt", 8]])
    assert p.status == "ready" and (vals["B4"], vals["B5"]) == ("7", "8")


def test_blank_in_an_unreadable_column_is_null_on_both_sides(tmp_path):
    rules = column_rules(None, ["12.5%", "", "9"])
    assert rules[:2] == norm_rules(None, ["12.5%", "", "9"])        # both sides read it value by value
    assert to_decimal("", *rules) == (None, True)
    p, _ = _pct_plan(tmp_path, ["12.5%", "", "9"])
    assert {e.kind for e in p.exceptions if "South" in e.message} == {"missing_input"}
    assert key_text("Ｒｅｖｅｎｕｅ") == norm_key("Ｒｅｖｅｎｕｅ")


# --- fifth review ---------------------------------------------------------------------------------------------
def test_two_digit_fiscal_keys_fold_and_relabel(tmp_path):
    assert norm_key("Q1 FY25", "2025") == key_text("Q1 FY25", "2025") == key_text("Q1 FY26", "2026") == "q1 fy@y"
    assert norm_key("Q1 FY25", "2026") == key_text("Q1 FY25", "2026") == "q1 fy@p"
    assert norm_key("\u017feptember 2025") == key_text("\u017feptember 2025") == "month:2025-09"     # long s: casefold
    rows = _rows("Quarterly sales FY25", ["Quarter", "Sales"], [[f"Q{q} FY25", 1] for q in range(1, 5)])
    for year, ready in (("FY25", False), ("FY26", True)):
        p, vals = _book(tmp_path, rows, [["quarter", "sales"]] + [[f"Q{q} {year}", 10 + q] for q in range(1, 5)])
        assert (p.status == "ready") == ready and (vals["B4"] == "11") == ready and vals["A4"] == "Q1 FY26"


def test_a_source_named_for_another_year_is_not_bound(tmp_path):
    rows = _rows("Opex FY2025", ["Account", "Amount"], [["Rent", 1], ["Travel", 2]])
    _book(tmp_path, rows, [["account", "amount"], ["Rent", 5], ["Travel", 6]])
    for sheet, ready in (("FY2025", False), ("FY2026", True)):
        wb = Workbook()
        wb.active.title = sheet
        for r in [["Account", "Amount"], ["Rent", 5], ["Travel", 6]]:
            wb.active.append(r)
        wb.save(tmp_path / "s.xlsx")
        p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "s.xlsx"], period="2026")
        assert (p.status == "ready") == ready and any(e.kind == "period" for e in p.exceptions) != ready


def test_a_split_year_label_shifts_as_one(tmp_path):
    for title, want in (("Opex budget FY2025/26", "Opex budget FY2026/27"), ("Budget 2025 - 2026", "Budget 2026 - 2027"),
                        ("Budget 2025\u201326", "Budget 2026\u201327")):
        _, vals = _book(tmp_path, _rows(title, ["Account", "Budget"], [["Rent", 1]]), [["account", "budget"],
                                                                                      ["Rent", 5]], period="2027")
        assert vals["A1"] == want


def test_a_split_year_is_its_end_year_like_a_fiscal_month_axis(tmp_path):
    assert years_in("FY2025/26") == years_in("2025 \u2014 26") == ["2026"] and years_in("2025-12-31") == ["2025"]
    rows = _rows("Budget FY2025/26", ["Month", "Amount"], [[m, 1] for m in _MON[6:] + _MON[:6]])
    for y0, ready in ((2025, True), (2024, False)):        # Jul 2025 - Jun 2026 is FY2026, the label's year
        data = [[f"{y0 + (i >= 6)}-{(i + 6) % 12 + 1:02d}", 100 + i] for i in range(12)]
        p, vals = _book(tmp_path, rows, [["month", "amount"]] + data, period="2026")
        assert (p.status == "ready") == ready and (vals["B4"] == "100") == ready and "A1" not in vals


@pytest.mark.parametrize("name,ready", [("TB_FY26.csv", False), ("tb_FY2027.csv", True), ("tb_20261231.csv", True),
                                        ("export_2028-01-05.csv", True), ("GL 2026-27.csv", True)])
def test_source_names_are_read_by_one_rule_without_date_stamps(tmp_path, name, ready):
    rows = _rows("Opex FY2025", ["Account", "Amount"], [["Rent", 1], ["Travel", 2]])
    _book(tmp_path, rows, [["account", "amount"], ["Rent", 5], ["Travel", 6]])
    src = G.write_csv(tmp_path / name, ["account", "amount"], [["Rent", 5], ["Travel", 6]])
    p = ironxl.plan(tmp_path / "w.ixl", [src], period="2027")
    assert (p.status == "ready") == ready
    rep = ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx", allow_partial=True))
    assert rep.status == ("verified" if ready else "review_required"), rep.human()


def test_unique_years_under_a_code_header_are_not_a_period_column(tmp_path):
    p, vals = _book(tmp_path, _rows("Liabilities FY2025", ["Account", "Balance"], [["Payables", 1], ["Accrued", 2]]),
                    [["code", "account", "balance"], [2010, "Payables", 5], [2020, "Accrued", 6]],
                    rules={"ignore_columns": {"*": ["code"]}})
    assert p.status == "ready" and (vals["B4"], vals["B5"]) == ("5", "6")


def _three_years(tmp_path, note):
    wb = Workbook()
    ws = wb.active
    for r in [["Statement of operations"], [note], ["Account", "FY2025", "FY2024", "FY2023"], ["Revenue", 12, 10, 9],
              ["Opex", 3, 2, 1]]:
        ws.append(r)
    wb.save(tmp_path / "y.xlsx")
    rid = ironxl.learn(tmp_path / "y.xlsx", out=tmp_path / "y.ixl").blueprint.regions[0].id
    rules = {"historical": {f"{rid}:fy2024": {"policy": "rollforward"}, f"{rid}:fy2023": {"policy": "rollforward"}}}
    ironxl.learn(tmp_path / "y.xlsx", out=tmp_path / "y.ixl", rules=rules)
    src = G.write_csv(tmp_path / "y.csv", ["account", "FY2026"], [["Revenue", 13], ["Opex", 4]])
    p = ironxl.plan(tmp_path / "y.ixl", [src], period="2026")
    return p, {o["cell"]: o.get("value") for o in p.operations if o["op"] == "set_value"}


def test_consecutive_comparatives_all_roll_forward(tmp_path):
    p, vals = _three_years(tmp_path, "")
    assert p.status == "ready" and [vals[c] for c in ("B3", "C3", "D3", "C4", "D4")] == \
        ["FY2026", "FY2025", "FY2024", "12", "10"]
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"


def test_no_roll_forward_when_labels_are_not_relabelled(tmp_path):
    p, vals = _three_years(tmp_path, "Founded 2021")        # not consecutive: FY2024 stays FY2024, with its data
    assert p.status != "ready" and any(e.id == "period-unclear" for e in p.exceptions)
    assert not any(c[0] in "CD" for c in vals)


@pytest.mark.parametrize("raw", ["(-5)", "(+5)", "(5-)", "-(5)"])
def test_a_sign_inside_parentheses_is_invalid(raw):
    assert parse_number(raw)[1] == "invalid" and to_decimal(raw) == (None, False)


def test_a_title_above_an_xlsx_header_is_skipped(tmp_path):
    _xlsx(tmp_path / "t.xlsx", [["Trial balance FY2026"], [], ["Account", "Amount"], ["Rent", 5]])
    t = load_tables([tmp_path / "t.xlsx"])[0]
    assert t.columns == ["Account", "Amount"] and t.rows == [{"Account": "Rent", "Amount": 5}] and t.lines == [4]
    assert read_source(tmp_path / "t.xlsx")[t.name] == [(4, {"Account": "Rent", "Amount": 5})]


# --- end-to-end packs ------------------------------------------------------------------------------------------
def _quiet(monkeypatch, *kinds):
    """The planner's review of ``kinds`` switched off: the independent reconciliation must still refuse."""
    from ironxl.mapping import matcher
    from ironxl.planner import plan as planner
    for mod in (matcher, planner):
        monkeypatch.setattr(mod, "PlanException", lambda i, sev, kind, *a, _pe=mod.PlanException, **k:
                            _pe(i, "info" if kind in kinds else sev, kind, *a, **k))


def _refused(p, tmp_path, what):
    assert p.status == "ready"
    with pytest.raises(ironxl.errors.VerificationError) as e:
        ironxl.recreate(p, tmp_path / "bad.xlsx")
    rec = next(c for c in e.value.details["report"]["checks"] if c["id"] == "source_reconciliation")
    assert rec["status"] == "fail" and any(what in i for i in rec["items"]), rec


_OPEX = [["Expenses FY2025"], [], ["Account", "Type", "Amount"], ["Rent", "Opex", 10], ["Travel", "Opex", 20],
         ["Stock", "COGS", 30], ["Freight", "COGS", 40], ["Total", None, "=SUM(C4:C7)"]]
_DATA = [["account", "type", "amount"], ["Rent", "Opex", 11], ["Travel", "Opex", 21], ["Stock", "COGS", 31],
         ["Freight", "COGS", 41]]


def test_a_reclassified_account_is_review_on_both_sides(tmp_path):
    data = [r if r[0] != "Travel" else ["Travel", "COGS", 21] for r in _DATA]
    p, vals = _book(tmp_path, _OPEX, data)
    assert p.status != "ready" and any(e.kind == "reclassified" for e in p.exceptions) and vals["C5"] is None
    bundle = ironxl.runtime.api._bundle(tmp_path / "w.ixl")[0]
    next(r for r in bundle.blueprint.regions[0].rows if r.key == "Travel").group = "COGS"      # planner misled
    _refused(ironxl.plan(bundle, [tmp_path / "w.csv"], period="2026"), tmp_path, "Type is 'COGS' in the data")


@pytest.mark.parametrize("row", [["Total COGS", "COGS", 72], ["COGS adj", "COGS", 72]])
def test_a_source_subtotal_is_not_inserted_as_an_account(tmp_path, monkeypatch, row):
    _book(tmp_path, _OPEX, _DATA)
    src = G.write_csv(tmp_path / "s.csv", _DATA[0], _DATA[1:] + [row])
    p = ironxl.plan(tmp_path / "w.ixl", [src], period="2026", policy="lenient")
    assert p.status != "ready" and any(e.kind == "subtotal" for e in p.exceptions)
    from ironxl.mapping import matcher
    monkeypatch.setattr(matcher, "_subtotal", lambda *a: False)
    _refused(ironxl.plan(tmp_path / "w.ixl", [src], period="2026", policy="lenient"), tmp_path, "is a subtotal")


def test_last_periods_data_again_is_review_on_both_sides(tmp_path, monkeypatch):
    data = [[r[0], r[1], r[2] - 1] if isinstance(r[2], int) else r for r in _DATA]
    p, _ = _book(tmp_path, _OPEX, data)
    assert p.status != "ready" and any(e.kind == "unchanged" for e in p.exceptions)
    assert _book(tmp_path, _OPEX, data, period="2025")[0].status == "ready"          # the same period: no question
    _quiet(monkeypatch, "unchanged")
    _refused(_book(tmp_path, _OPEX, data)[0], tmp_path, "equals the reference workbook's")


def test_a_record_without_a_key_is_review(tmp_path):
    p, _ = _book(tmp_path, _OPEX, _DATA + [["", "Opex", 5]])
    assert p.status != "ready" and any(e.kind == "malformed_record" for e in p.exceptions)


def test_names_beside_codes_are_filled_and_compared(tmp_path, monkeypatch):
    rows = [["Ledger FY2025"], [], ["Code", "Account", "Amount"], ["4000", "Sales", 10], ["5000", "Rent", 20],
            ["Total", None, "=SUM(C4:C5)"]]
    data = [["code", "account", "amount"], ["4000", "Sales", 11], ["5000", "Rent", 21]]
    p, vals = _book(tmp_path, rows, data + [["6000", "Travel", 5]], rules={"ignore_columns": {}})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="2026", policy="lenient")
    vals = {o["cell"]: o.get("value") for o in p.operations if o["op"] == "set_value"}
    assert p.status == "ready" and "Travel" in vals.values()
    for extra, kind in (([["5000", "Office rent", 21]], "relabelled"), ([["6000", "", 5]], "missing_field")):
        src = G.write_csv(tmp_path / "n.csv", data[0], [r for r in data[1:] if r[0] != extra[0][0]] + extra)
        p = ironxl.plan(tmp_path / "w.ixl", [src], period="2026", policy="lenient")
        assert (p.status == "ready") == (kind == "relabelled") and any(e.kind == kind for e in p.exceptions), kind
        if kind == "relabelled":                    # a bound name is data: the data's name lands
            assert {o["cell"]: o.get("value") for o in p.operations if o["op"] == "set_value"}["B5"] == "Office rent"
            rec = _forged(tmp_path, p, lambda ops, pl: None)
            assert rec.status == "pass", rec.items
    _quiet(monkeypatch, "missing_field")
    _refused(ironxl.plan(tmp_path / "w.ixl", [src.with_name("n.csv")], period="2026", policy="lenient"), tmp_path,
             "has no Account")


def test_a_comparative_label_outside_any_region_keeps_its_data_and_label(tmp_path):
    wb = Workbook()
    m = wb.active
    for r in [["Monthly revenue FY2025"], [], ["Month", "Revenue"]] + [[mo, 1000 + i] for i, mo in enumerate(_MON)]:
        m.append(r)
    m["A16"], m["B16"] = "Total", "=SUM(B4:B15)"
    q = wb.create_sheet("Quarters")
    q["B3"], q["C3"] = "FY2025", "FY2024"
    for i in range(4):          # FY2024 typed in: it is not rolled forward, so its label may not move
        q.cell(4 + i, 1, f"Q{i + 1}"), q.cell(4 + i, 2, f"=SUM(Sheet!B{4 + 3 * i}:B{6 + 3 * i})"), q.cell(4 + i, 3, 900)
    wb.save(tmp_path / "q.xlsx")
    ironxl.learn(tmp_path / "q.xlsx", out=tmp_path / "q.ixl")
    src = G.write_csv(tmp_path / "m.csv", ["month", "revenue"], [[f"2026-{i:02d}", 2000 + i] for i in range(1, 13)])
    p = ironxl.plan(tmp_path / "q.ixl", [src], period="2026")
    vals = {(o["sheet"], o["cell"]): o.get("value") for o in p.operations if o["op"] == "set_value"}
    assert p.status != "ready" and any(e.kind == "historical_period" for e in p.exceptions)
    assert vals["Quarters", "B3"] == "FY2026" and ("Quarters", "C3") not in vals


def test_history_disagreeing_with_the_reference_is_review_on_both_sides(tmp_path, monkeypatch):
    wb = Workbook()
    for r in [["Statement of operations"], [], ["Account", "FY2025", "FY2024"], ["Revenue", 12, 10], ["Opex", 3, 2]]:
        wb.active.append(r)
    wb.save(tmp_path / "y.xlsx")
    rid = ironxl.learn(tmp_path / "y.xlsx", out=tmp_path / "y.ixl").blueprint.regions[0].id
    ironxl.learn(tmp_path / "y.xlsx", out=tmp_path / "y.ixl", rules={"historical": {f"{rid}:fy2024": {
        "policy": "rollforward"}}})
    src = G.write_csv(tmp_path / "y.csv", ["account", "FY2026"], [["Revenue", 13], ["Opex", 4]])
    for opex, ready in ((3, True), (2, False)):        # FY2025 history: the reference's own FY2025, or not
        h = G.write_csv(tmp_path / f"h{opex}.csv", ["account", "FY2025"], [["Revenue", 12], ["Opex", opex]])
        p = ironxl.plan(tmp_path / "y.ixl", [src], period="2026", history={"2025": [h]})
        assert (p.status == "ready") == ready and any(e.kind == "historical_conflict" for e in p.exceptions) != ready
    _quiet(monkeypatch, "historical_conflict")
    _refused(ironxl.plan(tmp_path / "y.ixl", [src], period="2026", history={"2025": [h]}), tmp_path,
             "differ from the reference workbook's FY2025")


def test_removing_a_record_removes_its_statement_line_without_a_block(tmp_path):
    ref = G.annual_report(tmp_path / "ref.xlsx")
    regs = ironxl.learn(ref, out=tmp_path / "r.ixl").blueprint.regions
    tb = next(r.id for r in regs if r.sheet == "TB")
    ironxl.amend(tmp_path / "r.ixl", {"aliases": {tb: {"Office Rent": "Rent"}}, "region_policies": {
        r.id: {"absence": "remove"} for r in regs if r.sheet in ("TB", "Monthly", "Income Statement")}})
    hdr, rows = G.tb_2026_rows(include_insurance=True)
    p = ironxl.plan(tmp_path / "r.ixl", [G.write_csv(tmp_path / "tb.csv", hdr, [r for r in rows if r[1] != "Utilities"]),
                                         G.write_csv(tmp_path / "m.csv", *G.monthly_2026_rows())], period="2026")
    assert not any(e.kind == "unsafe_dependency" for e in p.exceptions), [e.message for e in p.exceptions]
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx", allow_partial=True)).status != "failed"


def test_a_repeated_code_is_named_when_nothing_binds(tmp_path):
    rows = [["Ledger FY2025"], [], ["Code", "Account", "Amount"], ["4000", "Sales", 10], ["5000", "Rent", 20],
            ["Total", None, "=SUM(C4:C5)"]]
    p, _ = _book(tmp_path, rows, [["code", "amount"], [4000, 11], [4000, 21]])
    assert any("repeats code 4000" in e.message for e in p.exceptions), [e.message for e in p.exceptions]


def test_a_new_statement_line_is_not_labelled_by_a_code_among_names(tmp_path):
    wb = Workbook()
    d, s = wb.active, wb.create_sheet("PL")
    d.title = "Data"
    for r in [["Ledger FY2025"], [], ["Code", "Account", "Amount"], ["4000", "Sales", 10], ["5000", "Rent", 20],
              ["6000", "Travel", 30]]:
        d.append(r)
    for r in [["Profit and loss FY2025"], [], ["Line", "Amount"]] + [[n, f"=Data!C{4 + i}"] for i, n in enumerate(
            ["Sales", "Rent", "Travel"])] + [["Total", "=SUM(B4:B6)"]]:
        s.append(r)
    wb.save(tmp_path / "p.xlsx")
    data = next(r.id for r in ironxl.learn(tmp_path / "p.xlsx", out=tmp_path / "p.ixl").blueprint.regions
                if r.sheet == "Data")
    ironxl.amend(tmp_path / "p.ixl", {"region_policies": {data: {"expansion": "authorized"}}})
    src = G.write_csv(tmp_path / "d.csv", ["code", "account", "amount"],
                      [["4000", "Sales", 11], ["5000", "Rent", 21], ["6000", "Travel", 31], ["7000", "Fees", 5]])
    p = ironxl.plan(tmp_path / "p.ixl", [src], period="2026")
    assert p.status != "ready" and any("labelled '7000'" in e.message for e in p.exceptions)


# --- round 8 ---------------------------------------------------------------------------------------------------
@pytest.mark.parametrize("raw", ["1_0_0", "\u0661\u0660\u0660", "\uff11\uff10\uff10"])
def test_only_ascii_digits_are_numbers_on_both_sides(raw):
    assert parse_number(raw)[1] == "invalid" and to_decimal(raw) == (None, False)


def _dept(tmp_path, header, data_header, period, rules=None):
    rows = [["Costs FY2025"], [], ["Dept", *header], ["Sales", 1, 2], ["Ops", 3, 4], ["Total", "=SUM(B4:B5)",
                                                                                      "=SUM(C4:C5)"]]
    return _book(tmp_path, rows, [["dept", *data_header], ["Sales", 5, 6], ["Ops", 7, 8]], rules=rules,
                 period=period)


def test_two_digit_month_years_fold_like_four_digit_ones(tmp_path):
    p, vals = _dept(tmp_path, ["Jan-25", "Feb-25"], ["Jan-26", "Feb-26"], "2026")
    assert p.status == "ready" and (vals["B3"], vals["B4"], vals["C5"]) == ("Jan-26", "5", "8")


def test_an_approved_binding_still_gets_the_period_check(tmp_path, monkeypatch):
    p, _ = _dept(tmp_path, ["Jan-25", "Feb-25"], ["Jan-26", "Feb-26"], "2026")
    fb = {"field_bindings": {p.bindings[0].region_id: dict(zip(p.bindings[0].field_map, ["Jan-26", "Feb-26"]))}}
    p, vals = _dept(tmp_path, ["Jan-25", "Feb-25"], ["Jan-26", "Feb-26"], "2027", rules=fb)
    assert p.status != "ready" and any("approved binding" in e.message for e in p.exceptions) and vals["B4"] is None
    from ironxl.mapping import matcher
    monkeypatch.setattr(matcher, "years_in", lambda text: [])
    _refused(_dept(tmp_path, ["Jan-25", "Feb-25"], ["Jan-26", "Feb-26"], "2027", rules=fb)[0], tmp_path,
             "is for another period than its field's header 'Jan-27'")      # rule B: at the header's grain


def test_date_headers_are_not_rolled_so_a_new_period_is_review(tmp_path, monkeypatch):
    h, new = [dt.datetime(2025, 1, 1), dt.datetime(2025, 2, 1)], ["2026-01-01", "2026-02-01"]
    _dept(tmp_path, h, new, "2026")
    rid = ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["id"]
    old = [d.replace("2026", "2025") for d in new]
    fb25 = {"field_bindings": {rid: {"col_b": old[0], "col_c": old[1]}}}
    assert _dept(tmp_path, h, old, "2025", rules=fb25)[0].status == "ready"        # the dates' own period
    fb = {"field_bindings": {rid: {"col_b": new[0], "col_c": new[1]}}}
    p, vals = _dept(tmp_path, h, new, "2026", rules=fb)
    assert p.status != "ready" and any(e.id == "period-dates" for e in p.exceptions)
    _quiet(monkeypatch, "period")
    _refused(_dept(tmp_path, h, new, "2026", rules=fb)[0], tmp_path, "a date, not rolled")


def test_indirect_or_offset_beside_a_row_insert_is_review(tmp_path):
    rows = [["Costs FY2025"], [], ["Dept", "Amount"], ["Sales", 1], ["Ops", 3], ["Total", "=SUM(B4:B5)"]]
    for formula, ready in (('=INDIRECT("Sheet!B6")', False), ("=OFFSET(Sheet!B4,1,0)", False), ("=Sheet!B6", True)):
        _book(tmp_path, rows + [[], ["Check", formula]], [["dept", "amount"], ["Sales", 5], ["Ops", 7]])
        src = G.write_csv(tmp_path / "x.csv", ["dept", "amount"], [["Sales", 5], ["Ops", 7], ["Legal", 9]])
        p = ironxl.plan(tmp_path / "w.ixl", [src], period="2026", policy="lenient")
        assert any(o["op"] == "insert_rows" for o in p.operations)
        assert any("INDIRECT/OFFSET" in e.message for e in p.exceptions) != ready, formula


def test_a_writer_refusal_blocks_the_plan_before_recreate(tmp_path, monkeypatch):
    wb = Workbook()
    ws = wb.active
    for r in [["Asset listing FY2025"], [], ["Current assets"], ["Account", "Amount"], ["Cash", 100],
              ["Receivables", 200], ["Stock", 300], [], ["Non-current assets"], ["Account", "Amount"], ["Land", 1000],
              ["Buildings", 2000], ["Vehicles", 500], [], ["Total assets", "=SUM(B5:B13)"], [],
              ["Late", "=SUM(B12:B13)"]]:
        ws.append(r)
    wb.save(tmp_path / "a.xlsx")
    regs = ironxl.learn(tmp_path / "a.xlsx", out=tmp_path / "a.ixl").blueprint.regions
    ironxl.amend(tmp_path / "a.ixl", {"region_policies": {r.id: {"expansion": "authorized"} for r in regs
                                                          if r.kind == "records"}})
    cur = G.write_csv(tmp_path / "c.csv", ["Account", "Amount"], [["Cash", 110], ["Receivables", 210], ["Stock", 310]])
    non = G.write_csv(tmp_path / "n.csv", ["Account", "Amount"], [["Land", 1000], ["Buildings", 1900],
                                                                   ["Vehicles", 450], ["Equipment", 250]])
    p = ironxl.plan(tmp_path / "a.ixl", [cur, non], period="2026")
    assert p.status == "blocked" and any(e.kind == "writer_refusal" for e in p.exceptions), \
        [e.message for e in p.exceptions]
    from ironxl.ir.plan_integrity import seal
    forged = copy.deepcopy(p)               # the refusal left out and resealed: re-derivation reuses the plan's own
    forged.exceptions = [e for e in forged.exceptions if e.kind != "writer_refusal"]     # (no second dry run), so
    forged.status = "ready"                 # the writer itself must still refuse, and nothing is written
    seal(forged)
    with pytest.raises(ironxl.errors.UnsupportedOperationError):
        ironxl.recreate(forged, tmp_path / "o.xlsx", allow_partial=True)
    assert not (tmp_path / "o.xlsx").exists()
    from ironxl.writer import recreate
    monkeypatch.setattr(recreate, "apply_operations", lambda *a: pytest.fail("recreate reached"))
    with pytest.raises(ironxl.errors.IronXLError):
        ironxl.recreate(p, tmp_path / "o.xlsx", allow_partial=True)


def test_an_approved_binding_is_checked_against_the_reference_period_when_none_is_given(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Exp"
    for r in [["Expenses FY2025"], [], ["Account", "Amount"], ["Rent", 200], ["Wages", 500], ["Utilities", 60]]:
        ws.append(r)
    wb.save(tmp_path / "e.xlsx")
    b = ironxl.learn(tmp_path / "e.xlsx", out=tmp_path / "e.ixl")
    reg = b.blueprint.regions[0]
    fid = next(f.id for f in reg.fields if f.role == "input")
    (tmp_path / "r.json").write_text(json.dumps({"field_bindings": {reg.id: {fid: "Cost 2024"}}}))
    ironxl.amend(tmp_path / "e.ixl", tmp_path / "r.json")
    src = G.write_csv(tmp_path / "e.csv", ["Account", "Cost 2024"], [["Rent", 210], ["Wages", 520], ["Utilities", 65]])
    p = ironxl.plan(tmp_path / "e.ixl", [src])
    assert p.status != "ready" and any(e.kind == "period" for e in p.exceptions)


def test_key_text_reads_equal_values_of_one_type_alike_whatever_came_first():
    from decimal import Decimal
    assert key_text(Decimal("1.10")) == "1 10" and key_text(Decimal("1.1")) == "1 1"


def test_a_label_over_typed_values_outside_any_mapped_region_stays(tmp_path):
    rows = [["Expenses FY2025"], [], ["Account", "Amount", None, "FY2025"], ["Rent", 200, None, 1000], ["Wages", 500],
            ["Utilities", 60], ["Insurance", 40], ["Total", "=SUM(B4:B7)"]]
    p, vals = _book(tmp_path, rows, [["account", "amount"], ["Rent", 210], ["Wages", 520], ["Utilities", 65],
                                     ["Insurance", 45]])
    assert p.status != "ready" and any(e.id == "relabel-Sheet!D3" for e in p.exceptions) and "D3" not in vals
    p, vals = _book(tmp_path, [["Expenses"], [], ["Account", "FY2025"]] + [r[:2] for r in rows[3:]],
                    [["account", "FY2026"], ["Rent", 210], ["Wages", 520], ["Utilities", 65], ["Insurance", 45]])
    assert p.status == "ready" and vals["B3"] == "FY2026"           # a mapped region's own header moves


def test_indirect_in_a_defined_name_beside_a_row_insert_is_review(tmp_path):
    from openpyxl.workbook.defined_name import DefinedName
    wb = Workbook()
    for r in [["Costs FY2025"], [], ["Dept", "Amount"], ["Sales", 1], ["Ops", 3], ["Total", "=SUM(B4:B5)"], [],
              ["Check", "=SUM(Rng)"]]:
        wb.active.append(r)
    wb.defined_names["Rng"] = DefinedName("Rng", attr_text='INDIRECT("Sheet!B4:B5")')
    wb.save(tmp_path / "n.xlsx")
    ironxl.learn(tmp_path / "n.xlsx", out=tmp_path / "n.ixl")
    src = G.write_csv(tmp_path / "x.csv", ["dept", "amount"], [["Sales", 5], ["Ops", 7], ["Legal", 9]])
    p = ironxl.plan(tmp_path / "n.ixl", [src], period="2026", policy="lenient")
    assert any(e.id == "indirect-name rng" for e in p.exceptions), [e.message for e in p.exceptions]


def test_inserted_rows_are_mapped_once_per_insert(monkeypatch):
    from ironxl.planner.plan import RowMapper, StructOp
    m, calls = RowMapper([StructOp("S", "insert", 5, 50), StructOp("S", "insert", 2, 1)]), []
    real = m.final
    monkeypatch.setattr(m, "final", lambda *a: calls.append(a) or real(*a))
    assert all(m.inserted_rows(0)[i] == 6 + i for i in range(50)) and len(calls) == 50


# --- round 9 ---------------------------------------------------------------------------------------------------
def _amended(tmp_path, rows, data, policy, period="2026"):
    """``_book`` with ``policy`` approved for every records region; (plan, {cell: value})."""
    _book(tmp_path, rows, data)
    ids = [r["id"] for r in ironxl.inspect(tmp_path / "w.ixl")["regions"] if r["kind"] == "records"]
    ironxl.amend(tmp_path / "w.ixl", {"region_policies": {i: dict(policy) for i in ids}})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period=period)
    return p, {o["cell"]: o.get("value") for o in p.operations if o["op"] == "set_value"}


_MOVE = {"expansion": "authorized", "absence": "remove"}


def test_a_joiner_after_a_leaver_copies_formulas_from_a_row_that_stays(tmp_path):
    rows = [["Staff FY2025"], [], ["Name", "Salary", "Benefits"]] + [[n, s, f"=B{r}*0.2"] for r, (n, s) in enumerate(
        [("Alice", 100), ("Bob", 200), ("Carol", 300)], 4)] + [["Total", "=SUM(B4:B6)", "=SUM(C4:C6)"]]
    p, _ = _amended(tmp_path, rows, [["name", "salary"], ["Alice", 110], ["Bob", 210], ["Erin", 400]], _MOVE)
    fills = [o for o in p.operations if o["op"] == "fill_formula"]
    assert p.status == "ready" and len(fills) == 1 and fills[0]["from_row"] == 5, [e.message for e in p.exceptions]
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"


_MIXED = [["Expenses FY2025"], [], ["Account", "Type", "Amount"], ["Rent", "Opex", 10], ["Stock", "COGS", 30],
          ["Travel", "Opex", 20], ["Freight", "COGS", 40], ["Total", None, "=SUM(C4:C7)"]]     # not in group blocks


def test_a_transfer_is_held_not_deleted_and_an_approval_completes_it(tmp_path):
    data = [r if r[0] != "Travel" else ["Travel", "COGS", 21] for r in _DATA]
    for rows, proposed in ((_OPEX, False), (_MIXED, True)):        # group blocks: a transfer moves rows
        p, _ = _amended(tmp_path, rows, data, _MOVE)
        assert (next(e for e in p.exceptions if e.kind == "reclassified").proposal is not None) == proposed
    p, _ = _amended(tmp_path, _MIXED, [r if r[0] != "Travel" else ["Travel", "Admin", 21] for r in _DATA], _MOVE)
    assert next(e for e in p.exceptions if e.kind == "reclassified").proposal is None    # no such category
    p, _ = _amended(tmp_path, _MIXED, data, _MOVE)
    e = next(e for e in p.exceptions if e.kind == "reclassified")
    assert p.status != "ready" and not any(o["op"] == "delete_rows" for o in p.operations)
    rid = e.region_id
    ironxl.amend(tmp_path / "w.ixl", {"region_policies": {rid: {**_MOVE, **{"reclassify": e.proposal["reclassify"]}}}})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="2026")
    vals = {o["cell"]: o.get("value") for o in p.operations if o["op"] == "set_value"}
    assert p.status == "ready" and (vals["B6"], vals["C6"]) == ("COGS", "21"), [e.message for e in p.exceptions]
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"


def test_an_accent_only_rename_is_a_proposed_alias_not_a_new_record(tmp_path):
    rows = _rows("Banks FY2025", ["Bank", "Balance"], [["Societe Generale", 10], ["Barclays", 20], ["HSBC", 30]])
    p, _ = _amended(tmp_path, rows, [["bank", "balance"], ["Société Générale", 11], ["Barclays", 21], ["HSBC", 31]],
                    _MOVE)
    e = next(e for e in p.exceptions if e.kind == "ambiguous")
    assert p.status != "ready" and e.proposal["alias"] == {"Société Générale": "Societe Generale"}
    assert not any(o["op"] in ("delete_rows", "insert_rows") for o in p.operations)


def test_keys_that_normalise_alike_are_told_apart_by_their_text(tmp_path):
    rows = _rows("Ratings FY2025", ["Rating", "Exposure"], [["AA+", 10], ["AA", 20], ["AA-", 30]])
    p, vals = _book(tmp_path, rows, [["rating", "exposure"], ["AA-", 31], ["AA+", 11], ["AA", 21]])
    assert p.status == "ready" and (vals["B4"], vals["B5"], vals["B6"]) == ("11", "21", "31")
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"


def test_an_approved_binding_must_still_be_compatible(tmp_path, monkeypatch):
    rows = _rows("Sales FY2025", ["Region", "Revenue (000s)"], [["North", 10], ["South", 20]])
    data = [["region", "units", "revenue (000s)"], ["North", 11000, 11], ["South", 21000, 21]]
    _book(tmp_path, rows, data)
    rid = ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["id"]
    fid = next(f["id"] for f in ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["fields"] if f["role"] == "input")
    p, _ = _book(tmp_path, rows, [["region", "units in thousands"], ["North", 11], ["South", 21]],
                 rules={"field_bindings": {rid: {fid: "units in thousands"}}})
    assert p.status == "ready"                                      # same scale: the approval holds
    rule = {"field_bindings": {rid: {fid: "units"}}}
    p, _ = _book(tmp_path, rows, [["region", "units"], ["North", 11000], ["South", 21000]], rules=rule)
    assert p.status != "ready" and any(e.kind == "incompatible_binding" for e in p.exceptions)
    from ironxl.mapping import matcher
    monkeypatch.setattr(matcher, "compatible", lambda *a: (True, ""))
    _refused(_book(tmp_path, rows, [["region", "units"], ["North", 11000], ["South", 21000]], rules=rule)[0],
             tmp_path, "in units of 1, the field of 1000")


def test_a_lookup_table_can_be_approved_to_keep_its_values(tmp_path, monkeypatch):
    wb = Workbook()
    for r in _rows("Opex FY2025", ["Account", "Amount"], [["Rent", 1], ["Travel", 2]]):
        wb.active.append(r)
    rates = wb.create_sheet("Rates")
    for r in [["Grade", "Rate"], ["A", 0.1], ["B", 0.2], ["C", 0.3]]:
        rates.append(r)
    wb.save(tmp_path / "w.xlsx")
    regs = ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl").blueprint.regions
    src = G.write_csv(tmp_path / "s.csv", ["account", "amount"], [["Rent", 5], ["Travel", 6]])
    assert any(e.kind == "unbound_region" for e in ironxl.plan(tmp_path / "w.ixl", [src], period="2026").exceptions)
    ironxl.amend(tmp_path / "w.ixl", {"region_policies": {r.id: {"source": "none"} for r in regs if r.sheet == "Rates"}})
    p = ironxl.plan(tmp_path / "w.ixl", [src], period="2026")
    assert p.status == "ready" and not any(o.get("sheet") == "Rates" for o in p.operations)
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"
    from ironxl.mapping import matcher                     # a planner that blanks them: the verifier refuses
    monkeypatch.setattr(matcher, "_bindable_regions", lambda bp: [r for r in bp.regions if r.kind == "records"])
    _quiet(monkeypatch, "unbound_region", "incomplete_output", "missing_input")
    _refused(ironxl.plan(tmp_path / "w.ixl", [src], period="2026"), tmp_path, "the region's values stay")


@pytest.mark.parametrize("group", ["-", None])
def test_a_missing_category_is_not_an_approved_transfer(tmp_path, group):
    data = [r if r[0] != "Travel" else ["Travel", group, 21] for r in _DATA]
    p, vals = _book(tmp_path, _OPEX, data)
    e = next(e for e in p.exceptions if e.kind == "reclassified")
    assert p.status != "ready" and e.proposal is None and not any(c.startswith("B") for c in vals)


def _reconcile(path, p, book, rows, ledger=None) -> list[str]:
    """Problems found by the independent reconciliation of ``book`` with the blueprint saved at ``path``."""
    from ironxl.adapters.package import SafePackage
    from ironxl.inventory.cells import load_model
    from ironxl.verify.reconcile import _reconcile_region
    bp, probs = ironxl.runtime.api._bundle(path)[0].blueprint, []
    _reconcile_region(bp, bp.regions[0], p.bindings[0], read_source(p.inputs[0]["source"])[p.bindings[0].table],
                      ledger or {(e.table, e.line): e for e in p.ledger},
                      load_model(SafePackage(Path(book).read_bytes(), name="o.xlsx")), rows, probs, [], Counter(), set())
    return probs


def test_a_category_changed_without_approval_fails_reconciliation(tmp_path):
    data = [r if r[0] != "Travel" else ["Travel", "COGS", 21] for r in _DATA]
    _book(tmp_path, _MIXED, data)
    bundle = ironxl.runtime.api._bundle(tmp_path / "w.ixl")[0]
    bundle.blueprint.rules.region_policies[bundle.blueprint.regions[0].id] = {"reclassify": {"Travel": "COGS"}}
    p = ironxl.plan(bundle, [tmp_path / "w.csv"], period="2026")       # approved in memory only, not on file
    assert ironxl.recreate(p, tmp_path / "o.xlsx").report.status == "verified"
    assert any("without an approved reclassification" in x for x in _reconcile(tmp_path / "w.ixl", p, tmp_path /
                                                                                 "o.xlsx", [4, 5, 6, 7]))
    wb = openpyxl.load_workbook(tmp_path / "o.xlsx")         # by hand: a category the workbook does not have
    wb.active["B6"] = "Admin"
    wb.save(tmp_path / "admin.xlsx")
    rid = bundle.blueprint.regions[0].id
    p, _ = _book(tmp_path, _MIXED, [r if r[0] != "Travel" else ["Travel", "Admin", 21] for r in _DATA],
                 rules={"region_policies": {rid: {"reclassify": {"Travel": "Admin"}}}})
    ledger = {(e.table, e.line): e for e in p.ledger}
    for e in ledger.values():
        e.status = "mapped"
    assert any("is not one of" in x for x in _reconcile(tmp_path / "w.ixl", p, tmp_path / "admin.xlsx", [4, 5, 6, 7],
                                                        ledger))


def test_an_ignore_rule_covers_only_its_own_key(tmp_path):
    rows = _rows("Ratings FY2025", ["Rating", "Exposure"], [["AA+", 10], ["AA", 20], ["AA-", 30]])
    p, _ = _book(tmp_path, rows, [["rating", "exposure"], ["AA-", 31], ["AA+", 11], ["AA", 21]],
                 rules={"ignore_keys": ["AA+"]})
    ledger = {(e.table, e.line): e for e in p.ledger}
    for e in ledger.values():               # a ledger claiming 'AA' is covered by the rule for 'AA+'
        e.status = "ignored" if e.key in ("AA+", "AA") else e.status
    probs = _reconcile(tmp_path / "w.ixl", p, tmp_path / "w.xlsx", [4, 5, 6], ledger)
    assert [x for x in probs if "ignored without" in x] == ["w:4 ignored without an approved ignore rule"], probs


# --- round 11 --------------------------------------------------------------------------------------------------
def _statement(tmp_path):
    wb = Workbook()
    tb, s = wb.active, wb.create_sheet("IS")
    tb.title = "TB"
    for r in [["Trial balance FY2025"], [], ["Account", "Balance"], ["Sales", -500], ["Services", -120],
              ["Salaries", 150], ["Rent", 40], ["Total", "=SUM(B4:B7)"]]:
        tb.append(r)
    for r in [["Income statement FY2025"], ["Revenue"], ["Sales", "=-TB!B4"], ["Services", "=-TB!B5"],
              ["Total revenue", "=SUM(B3:B4)"], [], ["Expenses"], ["Salaries", "=TB!B6"], ["Rent", "=TB!B7"],
              ["Total expenses", "=SUM(B8:B9)"], [], ["Net profit", "=B5-B10"]]:
        s.append(r)
    wb.save(tmp_path / "s.xlsx")
    regs = ironxl.learn(tmp_path / "s.xlsx", out=tmp_path / "s.ixl").blueprint.regions
    return {r.sheet if r.kind == "records" else r.title: r.id for r in regs}


def test_a_new_account_goes_into_one_section_only_when_told_which(tmp_path):
    ids = _statement(tmp_path)
    ironxl.amend(tmp_path / "s.ixl", {"region_policies": {ids["TB"]: {"expansion": "authorized"}}})
    src = G.write_csv(tmp_path / "tb.csv", ["Account", "Balance"], [["Sales", -550], ["Services", -130],
                                                                  ["Salaries", 160], ["Rent", 42], ["Software", 9]])
    p = ironxl.plan(tmp_path / "s.ixl", [src], period="2026")
    e = next(e for e in p.exceptions if e.id.startswith("section-"))
    assert p.status != "ready" and sorted(e.proposal["sections"]["Software"]) == sorted([ids["Revenue"],
                                                                                         ids["Expenses"]])
    assert not any(o["op"] == "insert_rows" and o["sheet"] == "IS" for o in p.operations)
    ironxl.amend(tmp_path / "s.ixl", {"region_policies": {ids["TB"]: {"sections": {"Software": ids["TB"]}}}})
    p = ironxl.plan(tmp_path / "s.ixl", [src], period="2026")      # a section that cannot take it: review, no insert
    assert p.status != "ready" and not any(o["op"] == "insert_rows" and o["sheet"] == "IS" for o in p.operations)
    ironxl.amend(tmp_path / "s.ixl", {"region_policies": {ids["TB"]: {"sections": {"Software": ids["Expenses"]}}}})
    p = ironxl.plan(tmp_path / "s.ixl", [src], period="2026")
    assert p.status == "ready" and [o["at"] for o in p.operations if o["op"] == "insert_rows" and o["sheet"] == "IS"] \
        == [10]
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"


def _stock(tmp_path, extra=None):
    rows = [["Stock FY2025"], [], ["Item", "Category", "Qty", "Running"]] + [
        [i, c, q, f"=SUM(D{r - 1},C{r})"] for r, (i, c, q) in enumerate(
            [("Hammer", "Tools", 10), ("Saw", "Tools", 4), ("Bolt", "Parts", 100), ("Nut", "Parts", 40)], 4)] + [
        ["Total", None, "=SUM(C4:C7)", "=D7"]] + (extra or [])
    data = [["item", "category", "qty"], ["Hammer", "Tools", 12], ["Saw", "Tools", 3], ["Drill", "Tools", 1],
            ["Bolt", "Parts", 90], ["Nut", "Parts", 45]]
    return _amended(tmp_path, rows, data, {"expansion": "authorized"})


def test_a_mid_region_insert_keeps_running_formulas_and_flags_block_readers(tmp_path):
    p, _ = _stock(tmp_path)
    assert p.status == "ready" and {(o["row"], o["col"]) for o in p.operations if o["op"] == "fill_formula"} >= {
        (6, 4), (7, 4)}, [e.message for e in p.exceptions]
    out = ironxl.recreate(p, tmp_path / "o.xlsx")
    assert ironxl.verify(out).status == "verified"
    assert openpyxl.load_workbook(tmp_path / "o.xlsx").active["D7"].value == "=SUM(D6,C7)"
    p, _ = _stock(tmp_path, [[], ["Tools qty", "=SUM(C4:C5)"]])          # reads the Tools block by position
    assert p.status != "ready" and any(e.id.startswith("block-") for e in p.exceptions)


@pytest.mark.parametrize("field,col", [("Revenue (£m)", "revenue (£k)"), ("Revenue (EURm)", "revenue (USD m)"),
                                       ("Revenue FY2025", "revenue Q4 2025"), ("Sales ($bn)", "sales ($m)")])
def test_scale_currency_and_granularity_are_read_on_both_sides(field, col):
    from types import SimpleNamespace
    from ironxl.mapping.matcher import compatible
    from ironxl.verify.reconcile import _ccy_of, _scale_of
    assert not compatible(SimpleNamespace(header=field, period=None), col, "number", {}, None)[0]
    assert "Q4" in col or (_scale_of(field), _ccy_of(field)) != (_scale_of(col), _ccy_of(col))


def test_codes_differing_only_in_digits_or_a_letter_are_not_renames(tmp_path):
    same = [["Cash", 1], ["Bank", 2], ["Loan", 3], ["Debtors", 4]]
    rows = _rows("Invoices FY2025", ["Invoice", "Amount"], same + [["INV-1001", 10], ["SKU-E", 20], ["Rent", 30]])
    p, _ = _book(tmp_path, rows, [["invoice", "amount"]] + same + [["INV-2001", 11], ["SKU-F", 21],
                                                                   ["Office rent", 31]])
    assert {e.message.split("'")[1] for e in p.exceptions if e.kind == "ambiguous"} == {"Office rent"}


_EMP = [["E001", "Alice", "Finance", 90000], ["E002", "Bob", "Finance", 75000], ["E003", "Carol", "Sales", 80000],
        ["E004", "Dan", "Sales", 65000], ["E005", "Eve", "IT", 95000], ["E006", "Frank", "IT", 70000]]


def _payroll(tmp_path, data, reader=lambda wb, ws: None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Payroll"
    for r in [["Payroll FY2025"], [], ["Employee ID", "Name", "Department", "Salary"]] + _EMP + [
            ["Total", None, None, "=SUM(D4:D9)"]]:
        ws.append(r)
    reader(wb, ws)
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
    ids = [r["id"] for r in ironxl.inspect(tmp_path / "w.ixl")["regions"] if r["kind"] == "records"]
    ironxl.amend(tmp_path / "w.ixl", {"region_policies": {i: dict(_MOVE) for i in ids}})
    return ironxl.plan(tmp_path / "w.ixl", [G.write_csv(tmp_path / "w.csv", data[0], data[1:])], period="2026")


def _chart(wb, ws):
    from openpyxl.chart import BarChart, Reference
    ch = BarChart()
    ch.add_data(Reference(ws, min_col=4, min_row=4, max_row=5))
    ws.add_chart(ch, "G3")


def _validation(wb, ws):
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type="whole", operator="greaterThan", formula1="0")
    ws.add_data_validation(dv)
    dv.add("D4:D5")


@pytest.mark.parametrize("reader", [
    _chart, _validation,
    lambda wb, ws: wb.defined_names.add(__import__("openpyxl").workbook.defined_name.DefinedName(
        "Fin", attr_text="Payroll!$D$4:$D$5")),
    lambda wb, ws: ws.conditional_formatting.add("A1", __import__("openpyxl").formatting.rule.FormulaRule(
        formula=["SUM($D$4:$D$5)>0"]))])
def test_a_block_read_by_a_chart_name_validation_or_format_is_flagged_on_insert(tmp_path, reader):
    data = [_EMP[0][:2] + ["Finance", 1]] + [e[:3] + [e[3] + 1] for e in _EMP[1:]] + [["E010", "Jon", "Finance", 6]]
    p = _payroll(tmp_path, [["employee id", "name", "department", "salary"]] + data, reader)
    assert any(e.kind == "uncovered_insert" and e.id.startswith("block-") for e in p.exceptions), p.exceptions


def test_an_insert_where_a_deleted_run_was_split_lands_in_its_group(tmp_path):
    keep = [e[:3] + [e[3] + 1] for e in (_EMP[0], *_EMP[3:])]      # Bob (last Finance), Carol (first Sales) leave
    p = _payroll(tmp_path, [["employee id", "name", "department", "salary"]] + keep + [["E010", "Jon", "Finance", 6]])
    assert p.status == "ready", [e.message for e in p.exceptions]
    out = ironxl.recreate(p, tmp_path / "o.xlsx")
    assert ironxl.verify(out).status == "verified"
    ws = openpyxl.load_workbook(tmp_path / "o.xlsx").active
    assert [[c.value for c in r] for r in ws["B4:D9"]] == [["Alice", "Finance", 90001], ["Jon", "Finance", 6], [
        "Dan", "Sales", 65001], ["Eve", "IT", 95001], ["Frank", "IT", 70001], [None, None, "=SUM(D4:D8)"]]


def test_an_underscore_split_year_is_its_end_year_on_both_sides(tmp_path):
    from ironxl.verify import reconcile
    from ironxl.verify.sources import years_named
    assert years_in("sales_2025_26") == years_named("sales_2025_26.csv", True) == years_named("FY2025/26") == ["2026"]
    assert years_named("rev_2027-01-05.csv", True) == years_named("sales_25") == [] and years_named("Jan_25") == [
        "2025"]
    assert not re.search(r"from \.\.(infer|mapping)", Path(reconcile.__file__).read_text(encoding="utf-8"))
    rows = [["Sales FY2024"], [], ["Region", "Revenue"], ["North", 10], ["South", 20], ["Total", "=SUM(B4:B5)"]]
    wb = Workbook()
    for r in rows:
        wb.active.append(r)
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
    src = G.write_csv(tmp_path / "sales_2025_26.csv", ["region", "revenue"], [["North", 11], ["South", 21]])
    assert ironxl.plan(tmp_path / "w.ixl", [src], period="2025").status != "ready"


def test_the_row_mapper_shortcut_equals_replaying_every_edit():
    import random
    from ironxl.planner.plan import RowMapper, StructOp
    rnd, fast = random.Random(7), 0
    for _ in range(2000):
        ops, used = [], set()
        for _ in range(rnd.randint(0, 12)):
            sh, at = rnd.choice("AB"), rnd.randint(1, 40)
            if rnd.random() < .5:
                n = rnd.randint(1, 3)
                if not used & {(sh, r) for r in range(at, at + n)}:
                    used |= {(sh, r) for r in range(at, at + n)}
                    ops.append(StructOp(sh, "delete", at, n))
            else:
                ops.append(StructOp(sh, "insert", at, rnd.randint(1, 3)))
        ops.sort(key=lambda o: (o.sheet, -o.at, 0 if o.kind == "delete" else 1))
        if rnd.random() < .2:
            rnd.shuffle(ops)
        m, replay = RowMapper(ops), RowMapper(ops)
        replay._sheets = {}
        fast += len(m._sheets)
        assert all(m.final(sh, r) == replay.final(sh, r) for sh in "AB" for r in range(1, 50))
    assert fast > 1000



def _forged(tmp_path, plan, mutate):
    """What a buggy planner would hand the writer: plan changed by ``mutate(ops, plan)``, resealed, written, verified;
    the source_reconciliation check."""
    import copy
    from ironxl.ir.plan_integrity import seal
    from ironxl.writer.recreate import execute
    p2 = copy.deepcopy(plan)
    for a in ("_bundle", "_tables", "_history"):
        setattr(p2, a, getattr(plan, a))
    mutate(p2.operations, p2)
    seal(p2)
    execute(p2, plan._bundle, tmp_path / "f.xlsx", overwrite=True)
    return next(c for c in ironxl.verify(tmp_path / "f.xlsx", plan=p2, backends=[]).checks
                if c.id == "source_reconciliation")


_STAFF = [["Payroll FY2025"], [], ["Name", "Dept", "Salary"], ["Ann", "Eng", 120], ["Bob", "Eng", 110],
          ["Dee", "Sales", 90], ["Eve", "Sales", 85], ["Fay", "Ops", 70], ["Total", None, "=SUM(C4:C8)"], []]


@pytest.mark.parametrize("reader", ["=SUM(C8:C8)", "=C8"])
def test_a_one_row_group_read_from_outside_is_flagged_when_it_grows(tmp_path, reader):
    data = [["name", "dept", "salary"]] + [[n, d, v + 1] for n, d, v in (r for r in _STAFF[3:8])] + [["Hal", "Ops", 65]]
    p, _ = _amended(tmp_path, _STAFF + [["Ops pay", None, reader]], data, {"expansion": "authorized"})
    assert p.status != "ready" and any(e.kind == "uncovered_insert" for e in p.exceptions), p.exceptions


_BVA = [["Budget vs actual FY2025"], [], ["Line", "Budget", "Actual"], ["Revenue", 1000, 1050], ["Grants", 300, 280],
        ["Staff", 600, 620], ["Total", "=SUM(B4:B6)", "=SUM(C4:C6)"]]
_BVA_DATA = [["Line", "Budget", "Actual"], ["Revenue", 1100, 1180], ["Grants", 320, 300], ["Staff", 650, 640]]


def test_columns_bound_the_wrong_way_round_fail_and_an_approved_swap_is_held(tmp_path):
    p, _ = _book(tmp_path, _BVA, _BVA_DATA)
    assert p.status == "ready"

    def swap(ops, pl):
        pl.bindings[0].field_map = {"budget": "Actual", "actual": "Budget"}
        for r in range(4, 7):
            a, c = (next(o for o in ops if o["op"] == "set_value" and o["cell"] == f"{x}{r}") for x in "BC")
            a["value"], c["value"] = c["value"], a["value"]
    rec = _forged(tmp_path, p, swap)
    assert rec.status == "fail" and any("labelled like 'Budget'" in i for i in rec.items), rec.items
    reg = ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["id"]
    ironxl.amend(tmp_path / "w.ixl", {"field_bindings": {reg: {"budget": "Actual", "actual": "Budget"}}})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="2026")
    assert p.status != "ready" and any("labelled like field" in e.message for e in p.exceptions)


_TB = [["Trial balance FY2025"], [], ["Account", "Type", "Balance"], ["Sales", "Revenue", 900], ["Rent", "Expense", 40],
       ["Utilities", "Expense", 9], ["Marketing", "Expense", 25], ["Total", None, "=SUM(C4:C7)"]]
_TB_DATA = [["account", "type", "balance"], ["Sales", "Revenue", 905], ["Rent", "Expense", 41],
            ["Marketing", "Expense", 26], ["Software", "Expense", 12]]


def _set(sheet, cell, value, kind="number"):
    from ironxl.formulas.references import split_cell
    r, c = split_cell(cell)
    return {"op": "set_value", "sheet": sheet, "row": r, "col": c, "cell": cell, "value": value, "type": kind,
            "reason": "x"}


def test_a_carried_value_and_every_unsourced_row_are_the_references_own(tmp_path):
    p, vals = _amended(tmp_path, _TB, _TB_DATA, {"expansion": "authorized", "absence": "carryforward"})
    assert p.status == "ready" and "C6" not in vals, [e.message for e in p.exceptions]
    out = ironxl.recreate(p, tmp_path / "o.xlsx")
    assert ironxl.verify(out).status == "verified"
    for bad in ("777", "0"):
        rec = _forged(tmp_path, p, lambda ops, pl: ops.append(_set("Sheet", "C6", bad)))
        assert rec.status == "fail" and any("not the reference's 9" in i for i in rec.items), rec.items

    def extra(ops, pl):
        ins = next(o for o in ops if o["op"] == "insert_rows")
        ins["count"] = 2
        ins["extension"] = ins.get("extension") and dict(ins["extension"], count=2)
        ins["extensions"] = [dict(e, count=2) for e in ins.get("extensions", [])]
        ops += [_set("Sheet", "A9", "Consulting", "text"), _set("Sheet", "B9", "Expense", "text"),
                _set("Sheet", "C9", "50")]
    rec = _forged(tmp_path, p, extra)
    assert rec.status == "fail" and any("neither a source record" in i for i in rec.items), rec.items


def test_a_record_of_the_reference_marked_new_still_needs_an_approved_reclassification(tmp_path):
    p, _ = _book(tmp_path, _MIXED, [r if r[0] != "Travel" else ["Travel", "COGS", 21] for r in _DATA])
    assert p.status != "ready" and any(e.kind == "reclassified" for e in p.exceptions)

    def moved(ops, pl):                 # the moved record passed off as a new one
        _ready(pl)
        next(e for e in pl.ledger if str(e.key).casefold() == "travel").status = "new"
        ops += [_set("Sheet", "B6", "COGS", "text"), _set("Sheet", "C6", "21")]
    rec = _forged(tmp_path, p, moved)
    assert rec.status == "fail" and any("without an approved reclassification" in i for i in rec.items), rec.items


def _ready(pl):
    pl.status, pl.exceptions = "ready", [e for e in pl.exceptions if e.severity == "info"]


def test_a_label_column_must_be_a_label_field_and_a_currency_column_is_checked(tmp_path):
    data = [r + ["EUR" if i else "Currency"] for i, r in enumerate(_TB_DATA[:-1])]
    p, _ = _book(tmp_path, [["Trial balance FY2025"], ["Amounts in USD"]] + _TB[2:], data)

    def hide(ops, pl):
        _ready(pl)
        pl.bindings[0].label_columns = dict(pl.bindings[0].label_columns, zz="Currency")
    rec = _forged(tmp_path, p, hide)
    assert rec.status == "fail" and all(any(w in i for i in rec.items) for w in (
        "not a label field", "puts the amounts in ['eur']")), rec.items


def _tb_and_pl(tmp_path, line, data, policy):
    """A TB (records) and a P&L whose lines read it through ``line(row)``; the TB data planned under ``policy``."""
    wb = Workbook()
    tb = wb.active
    tb.title = "TB"
    for r in [["Trial balance FY2025"], [], ["Account", "Type", "Amount"], ["Sales", "Revenue", 500],
              ["Rent", "Expense", 36], ["Travel", "Expense", 12], ["Total", None, "=SUM(C4:C6)"]]:
        tb.append(r)
    pl = wb.create_sheet("PL")
    for r in [["Profit and loss FY2025"], [], ["Line", "FY2025"]] + [[a, line(i)] for i, a in enumerate(
            ["Sales", "Rent", "Travel"], 4)] + [["Net income", "=B4-B5-B6"]]:
        pl.append(r)
    wb.save(tmp_path / "w.xlsx")
    rid = ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl").blueprint.regions[0].id
    ironxl.amend(tmp_path / "w.ixl", {"region_policies": {rid: policy}})
    return ironxl.plan(tmp_path / "w.ixl", [G.write_csv(tmp_path / "w.csv", ["account", "type", "amount"], data)],
                       period="2026")


@pytest.mark.parametrize("line", [lambda i: f"=VLOOKUP(A{i},TB!$A$4:$C$6,3,FALSE)",
                                  lambda i: f"=INDEX(TB!$C$4:$C$6,MATCH(A{i},TB!$A$4:$A$6,0))",
                                  lambda i: f"=SUMIF(TB!$A:$A,A{i},TB!$C:$C)"])
@pytest.mark.parametrize("change", ["new", "gone"])
def test_lines_that_look_records_up_by_key_hold_a_new_or_removed_record(tmp_path, line, change):
    data = [["Sales", "Revenue", 560], ["Rent", "Expense", 38]] + (
        [["Travel", "Expense", 9], ["Software", "Expense", 14]] if change == "new" else [])
    p = _tb_and_pl(tmp_path, line, data, {"expansion": "authorized", "absence": "remove"})
    assert p.status != "ready" and any(e.id.startswith("lookup-") for e in p.exceptions), p.exceptions


def test_one_cell_reading_a_record_as_a_parameter_does_not_hold_a_new_record(tmp_path):
    wb = Workbook()
    tb = wb.active
    tb.title = "TB"
    for r in [["Trial balance FY2025"], [], ["Account", "Type", "Amount"], ["Sales", "Revenue", 500],
              ["Rent", "Expense", 36], ["Travel", "Expense", 12], ["Total", None, "=SUM(C4:C6)"]]:
        tb.append(r)
    wb.create_sheet("Calc")["A1"] = '=VLOOKUP("Sales",TB!$A$4:$C$6,3,FALSE)*2'
    wb.save(tmp_path / "w.xlsx")
    rid = ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl").blueprint.regions[0].id
    ironxl.amend(tmp_path / "w.ixl", {"region_policies": {rid: {"expansion": "authorized"}}})
    p = ironxl.plan(tmp_path / "w.ixl", [G.write_csv(tmp_path / "w.csv", ["account", "type", "amount"], [
        ["Sales", "Revenue", 560], ["Rent", "Expense", 38], ["Travel", "Expense", 9], ["Software", "Expense", 14]])],
        period="2026")
    assert p.status == "ready", [e.message for e in p.exceptions]


def test_a_rate_in_percentage_points_takes_points_and_refuses_bare_fractions(tmp_path):
    def plan(rates):
        wb = Workbook()
        ws = wb.active
        for r in [["Commissions FY2025"], [], ["Rep", "Sales", "Rate (%)", "Commission"]] + [
                [n, s, r, f"=B{i}*C{i}/100"] for i, (n, s, r) in enumerate([("Al", 100, 5), ("Bo", 90, 7.5)], 4)]:
            ws.append(r)
        for c in ws["C"][3:]:
            c.number_format = "0.0"
        wb.save(tmp_path / "w.xlsx")
        ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
        return ironxl.plan(tmp_path / "w.ixl", [G.write_csv(tmp_path / "w.csv", ["rep", "sales", "rate"], [
            ["Al", 110, rates[0]], ["Bo", 95, rates[1]]])], period="2026")
    p = plan(["5%", "7.5%"])
    assert p.status == "ready" and {o["cell"]: o["value"] for o in p.operations if o["op"] == "set_value"}[
        "C5"] == "7.5", [e.message for e in p.exceptions]
    rec = _forged(tmp_path, p, lambda ops, pl: next(o for o in ops if o.get("cell") == "C5").update(value="0.075"))
    assert rec.status == "fail" and any("C5" in i for i in rec.items), rec.items
    assert plan(["0.05", "0.075"]).status != "ready"


def test_headers_that_differ_only_in_their_period_bind_and_a_comparative_rolls_from_its_like(tmp_path):
    from ironxl.planner.plan import _targets
    rows = [["Budget vs actual FY2025"], [], ["Dept", "Budget FY2025", "Actual FY2025", "Actual FY2024"],
            ["HR", 220, 231, 205], ["IT", 615, 640, 590], ["Total", "=SUM(B4:B5)", "=SUM(C4:C5)", "=SUM(D4:D5)"]]
    _book(tmp_path, rows, [["dept", "x"], ["HR", 1], ["IT", 2]])
    reg = ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["id"]
    hist = next(f["id"] for f in ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["fields"] if "2024" in str(
        f["header"]))
    ironxl.amend(tmp_path / "w.ixl", {"historical": {f"{reg}:{hist}": {"policy": "rollforward"}}})
    src = G.write_csv(tmp_path / "s.csv", ["Dept", "Actual 2026", "Budget 2026"], [["HR", 240, 235], ["IT", 660, 650]])
    p = ironxl.plan(tmp_path / "w.ixl", [src], period="2026")
    vals = {o["cell"]: o["value"] for o in p.operations if o["op"] == "set_value"}
    assert p.status == "ready" and (vals["B4"], vals["C4"], vals["D4"], vals["D5"]) == ("235", "240", "231", "640"), \
        [e.message for e in p.exceptions]
    assert _targets(p._bundle.blueprint, p.bindings, "Budget 2027") and not _targets(
        p._bundle.blueprint, p.bindings, "Notes")


def test_a_balanced_total_stays_zero_and_proposals_are_amend_rules(tmp_path):
    rows = [["Trial balance FY2025"], [], ["Account", "Balance"], ["Cash", 50], ["Payables", -20], ["Equity", -30],
            ["Total", "=SUM(B4:B6)"]]
    p, _ = _book(tmp_path, rows, [["account", "balance"], ["Cash", 61], ["Payables", 22], ["Equity", 30],
                                  ["Loans", 5], ["Cash", 1]])
    assert [i["kind"] for i in ironxl.inspect(tmp_path / "w.ixl")["invariants"]] == ["zero"]
    props = {e.kind: e.proposal for e in p.exceptions if e.kind in ("conflict", "new_unmapped")}
    assert props["conflict"]["duplicates"] == "sum" and props["new_unmapped"]["expansion"] == "authorized"
    assert all(pr["region"] == p.bindings[0].region_id for pr in props.values())


@pytest.mark.parametrize("blank", ["N/A", "NULL", "None", "NA", "n/a"])
def test_a_blank_token_reads_as_null_in_any_case_on_both_sides(blank):
    from ironxl.mapping.normalize import parse_number
    assert to_decimal(blank, False) == to_decimal(blank) == (None, True) and parse_number(blank)[1] == "null"


def test_every_section_sharing_a_header_row_is_asked_about_its_comparative_at_once(tmp_path):
    bp = ironxl.learn(G.annual_report(tmp_path / "r.xlsx"), out=tmp_path / "r.ixl").blueprint
    want = {r.id for r in bp.regions for f in r.fields if f.role == "historical"}
    G.write_csv(tmp_path / "tb.csv", *G.tb_2026_rows(include_insurance=True))
    p = ironxl.plan(tmp_path / "r.ixl", [tmp_path / "tb.csv"], period="2026")
    asked = {e.region_id for e in p.exceptions if e.kind == "historical_policy"}
    assert len(want) > 1 and asked == want, (want, asked)


def _tb_plan(tmp_path, data, policy=None, name="tb_2026.csv", fmt=None, period="2026", history=None):
    """``_TB`` learned (``fmt``: number format of its balances), ``policy`` approved, ``data`` planned from ``name``."""
    wb = Workbook()
    for r in _TB:
        wb.active.append(r)
    for c in wb.active["C"][3:7]:
        c.number_format = fmt or c.number_format
    wb.save(tmp_path / "w.xlsx")
    rid = ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl").blueprint.regions[0].id
    if policy:
        ironxl.amend(tmp_path / "w.ixl", {"region_policies": {rid: policy}})
    return ironxl.plan(tmp_path / "w.ixl", [G.write_csv(tmp_path / name, data[0], data[1:])], period=period,
                       history=history)


_TB_FULL = [["account", "type", "balance"], ["Sales", "Revenue", 905], ["Rent", "Expense", 41],
            ["Utilities", "Expense", 10], ["Marketing", "Expense", 26]]


def test_the_period_a_source_names_must_be_the_period_it_is_used_for(tmp_path):
    p = _tb_plan(tmp_path, _TB_FULL)
    assert p.status == "ready"
    rec = _forged(tmp_path, p, lambda ops, pl: setattr(pl, "params", dict(pl.params, period="2027")))
    assert rec.status == "fail" and any("is for FY2026 but is used as FY2027" in i for i in rec.items), rec.items
    p = _tb_plan(tmp_path, _TB_FULL, name="tb.csv", period="2027")            # nothing named: accepted
    out = ironxl.recreate(p, tmp_path / "o.xlsx")
    assert ironxl.verify(out).summary["reconciliation"]["periods"] == {"tb": []}


def test_duplicates_summed_without_an_approved_sum_fail(tmp_path):
    p = _tb_plan(tmp_path, _TB_FULL + [["Rent", "Expense", 3]])
    assert p.status != "ready"

    def summed(ops, pl):
        _ready(pl)
        for e in pl.ledger:
            e.status = "aggregated" if e.key == "Rent" else e.status
        ops.append(_set("Sheet", "C5", "44"))
    rec = _forged(tmp_path, p, summed)
    assert rec.status == "fail" and any("without an approved duplicates: sum" in i for i in rec.items), rec.items


def test_a_currency_column_is_checked_against_the_fields_number_format(tmp_path):
    p = _tb_plan(tmp_path, [["account", "type", "balance EUR"]] + _TB_FULL[1:], fmt='"$"#,##0')

    def eur(ops, pl):
        _ready(pl)
        pl.bindings[0].field_map = {"balance": "balance EUR"}
        ops += [_set("Sheet", f"C{r}", str(v)) for r, (_a, _t, v) in enumerate(_TB_FULL[1:], 4)]
    rec = _forged(tmp_path, p, eur)
    assert rec.status == "fail" and any("in ['eur'], the field in ['usd']" in i for i in rec.items), rec.items


def test_a_column_counts_as_used_only_in_a_role_it_plays_and_a_look_alike_needs_approval(tmp_path):
    p = _tb_plan(tmp_path, [r + ["Net" if i == 0 else r[2] - 1] for i, r in enumerate(_TB_FULL)])

    def net(ops, pl):
        _ready(pl)
        pl.bindings[0].field_map, pl.bindings[0].key_columns = {"balance": "Net"}, {"key": "account", "zz": "balance"}
        ops += [_set("Sheet", f"C{r}", str(v - 1)) for r, (_a, _t, v) in enumerate(_TB_FULL[1:], 4)]
    rec = _forged(tmp_path, p, net)
    assert rec.status == "fail" and all(any(w in i for i in rec.items) for w in (
        "although 'balance' is headed so", "column 'balance' (4 values) was not consumed")), rec.items

    def right_hidden(ops, pl):
        _ready(pl)
        pl.bindings[0].field_map, pl.bindings[0].key_columns = {"balance": "balance"}, {"key": "account", "zz": "Net"}
        ops += [_set("Sheet", f"C{r}", str(v)) for r, (_a, _t, v) in enumerate(_TB_FULL[1:], 4)]
    rec = _forged(tmp_path, p, right_hidden)
    assert rec.status == "fail" and any("column 'Net' (4 values) was not consumed" in i for i in rec.items)


def test_a_history_input_must_be_its_own_period_and_not_the_current_file(tmp_path):
    import copy
    p = _tb_plan(tmp_path, _TB_FULL)

    def redeclared(ops, pl):
        cur = pl.inputs[0]
        pl.inputs.append(dict(cur, name="tb_2026@FY2025", role="history:2025"))
        pl.bindings.append(copy.deepcopy(pl.bindings[0]))
        pl.bindings[-1].table, pl.bindings[-1].period = "tb_2026@FY2025", "2024"
        pl.ledger += [copy.deepcopy(e) for e in pl.ledger]
        for e in pl.ledger[len(pl.ledger) // 2:]:
            e.table = "tb_2026@FY2025"
    rec = _forged(tmp_path, p, redeclared)
    assert rec.status == "fail" and all(any(w in i for i in rec.items) for w in (
        "is for FY2026 but is used as FY2025", "input is the current period's own file",
        "FY2025 values differ from the reference")), rec.items


def test_a_record_left_blank_is_review_and_a_removed_record_kept_fails(tmp_path):
    data = [r for r in _TB_FULL if r[0] != "Rent"]
    p = _tb_plan(tmp_path, data)
    assert p.status != "ready"
    rec = _forged(tmp_path, p, lambda ops, pl: (_ready(pl), setattr(pl, "expected", dict(pl.expected,
                                                                                          missing_cells=[]))))
    assert rec.status == "fail" and any("Sheet!C5: no source value" in i for i in rec.items), rec.items
    p = _tb_plan(tmp_path, data, {"absence": "remove"})
    assert p.status == "ready"

    def kept(ops, pl):
        ops[:] = [o for o in ops if o["op"] != "delete_rows"]
        for o in ops:
            if o["op"] == "set_value" and o["row"] >= 5 and o["col"] == 3:
                o["row"], o["cell"] = o["row"] + 1, f"C{o['row'] + 1}"
        ops.append(_set("Sheet", "C5", None, "blank"))
    rec = _forged(tmp_path, p, kept)
    assert rec.status == "fail" and any("the approved remove policy deletes it" in i for i in rec.items), rec.items


def test_one_column_feeds_one_field_and_records_of_different_months_are_not_summed(tmp_path):
    p, _ = _book(tmp_path, _BVA, _BVA_DATA)

    def twice(ops, pl):
        pl.bindings[0].field_map = {"budget": "Budget", "actual": "Budget"}
        for r in range(4, 7):
            next(o for o in ops if o["op"] == "set_value" and o["cell"] == f"C{r}")["value"] = next(
                o for o in ops if o["op"] == "set_value" and o["cell"] == f"B{r}")["value"]
    rec = _forged(tmp_path, p, twice)
    assert rec.status == "fail" and any("column 'Budget' feeds 2 fields" in i for i in rec.items), rec.items
    p = _tb_plan(tmp_path, [r + (["month"] if i == 0 else ["Jan"]) for i, r in enumerate(_TB_FULL)] + [
        ["Rent", "Expense", 3, "Feb"]], {"duplicates": "sum"}, name="tb_2026.csv")

    def summed(ops, pl):
        _ready(pl)
        for e in pl.ledger:
            e.status = "aggregated" if e.key == "Rent" else e.status
        ops.append(_set("Sheet", "C5", "44"))
    rec = _forged(tmp_path, p, summed)
    assert rec.status == "fail" and any("'month' dates each to its own period" in i for i in rec.items), rec.items


def test_a_decimal_comma_column_and_csv_title_lines_are_re_read_as_written(tmp_path):
    vals = ["545.210,75", "-230.400,50", "(125.000)", "0", "-712,25"]
    rule = column_rules(None, vals, True)
    assert [to_decimal(v, *rule)[0] for v in vals] == [Decimal("545210.75"), Decimal("-230400.50"),
                                                        Decimal("-125000"), 0, Decimal("-712.25")]
    assert not to_decimal("1,234.5", *rule)[1] and column_rules(None, ["1.234", "1,5"], True)[1] == ","
    for i, text in enumerate(["account;balance\nRent;1.100,50\nSalaries;-2.200\nTravel;330,25\n",
                              "ACME LTD\nTrial balance as at 31/12/2026\n\nAccount,Balance\nRent,110\n"
                              "Salaries,220\nTravel,33\n"]):
        p, got = _tb_source(tmp_path, text)
        assert p.status == "ready" and got[0] in ("1100.50", "110"), [e.message for e in p.exceptions]
        assert ironxl.verify(ironxl.recreate(p, tmp_path / f"o{i}.xlsx")).status == "verified"
    assert next(iter(read_source(tmp_path / "s.csv").values()))[0] == (5, {"Account": "Rent", "Balance": "110"})
    (tmp_path / "n.csv").write_text("Note\n100,200\nRent,110\n", encoding="utf-8")       # numbers: not a header
    assert next(iter(read_source(tmp_path / "n.csv").values()))[0][0] == 2


def test_a_new_category_is_accepted_only_where_expansion_is_authorized_and_categories_are_not_blocks(tmp_path):
    p, vals = _amended(tmp_path, _MIXED, _DATA + [["Audit", "Admin", 5]], _MOVE)
    assert p.status == "ready" and "Admin" in vals.values(), [e.message for e in p.exceptions]
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"

    def unapproved(ops, pl):
        pl._bundle.blueprint.rules.region_policies[pl.bindings[0].region_id]["expansion"] = "proposed"
    rec = _forged(tmp_path, p, unapproved)
    assert rec.status == "fail" and any("'Admin' is not one of" in i for i in rec.items), rec.items


def test_months_a_year_to_date_source_does_not_report_follow_the_approved_null_policy(tmp_path):
    ref = [["P&L FY2025"], [], ["Account"] + _MON + ["Total"]] + [
        [a] + [v + i for i in range(12)] + [f"=SUM(B{r}:M{r})"] for r, (a, v) in enumerate(
            [("Sales", 100), ("Costs", 40)], 4)]
    data = [["account", "Jan", "Feb", "Mar"], ["Sales", 110, 111, 112], ["Costs", 41, 42, 43], ["Fees", 5, 6, 7]]
    p, _ = _book(tmp_path, ref, data)
    props = [e.proposal for e in p.exceptions if e.kind == "missing_field"]
    assert len(props) == 9 and all(x["rule"] == "region_policies.fields" for x in props), props
    pol = {props[0]["region"]: {"expansion": "authorized", "fields": {
        k: v for x in props for k, v in x["fields"].items()}}}
    ironxl.amend(tmp_path / "w.ixl", {"region_policies": pol})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="2026")
    vals = {o["cell"]: o.get("value") for o in p.operations if o["op"] == "set_value"}
    assert p.status == "ready" and vals["E6"] == vals["M6"] == "0", [e.message for e in p.exceptions]
    out = ironxl.recreate(p, tmp_path / "o.xlsx")
    assert ironxl.verify(out).status == "verified"
    rec = next(c for c in ironxl.verify(out).checks if c.id == "source_reconciliation")
    assert "27 cells explained by approved policies" in rec.detail, rec.detail

    G.write_csv(tmp_path / "w.csv", data[0] + ["Apr"], [r + [9] for r in data[1:]])
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="2026")
    assert p.bindings[0].field_map["apr"] == "Apr"

    def hidden(ops, pl):                 # a column the data has, passed off as not reported and filled with zeros
        pl.bindings[0].field_map["apr"] = None
        for o in ops:
            if o["op"] == "set_value" and o["cell"][0] == "E":
                o["value"] = "0"
    rec = _forged(tmp_path, p, hidden)
    assert rec.status == "fail" and any("although column 'Apr' is headed like it" in i for i in rec.items), rec.items


def test_proposals_do_not_contradict_each_other(tmp_path):
    def ignored(p):
        return {e.proposal["column"] for e in p.exceptions if e.kind == "unconsumed_column" and e.proposal}
    p, _ = _book(tmp_path, _rows("Balance sheet", ["Account", "FY2025"], [["Cash", 10], ["Stock", 20]]),
                 [["account", "Balance"], ["Cash", 11], ["Stock", 21]])
    named = {c for e in p.exceptions if e.kind == "missing_field" for c in e.proposal.get("candidates", [])}
    assert named == {"Balance"} and not ignored(p), [(e.kind, e.proposal) for e in p.exceptions]
    p, _ = _book(tmp_path, _rows("Costs FY2025", ["Account", "Amount"], [["Rent", 10], ["Travel", 20]]),
                 [["account", "quarter", "amount"], ["Rent", "Q1", 5], ["Rent", "Q2", 6], ["Travel", "Q1", 7],
                  ["Travel", "Q2", 8]])
    assert any("told apart by the periods of column 'quarter'" in e.message for e in p.exceptions)
    assert not ignored(p), [(e.kind, e.proposal) for e in p.exceptions]
    p, _ = _book(tmp_path, _rows("Costs FY2025", ["Account", "Amount"], [["Rent", 10], ["Travel", 20],
                                                                         ["Audit", 30]]),
                 [["account", "amount"], ["Fees", 5], ["Bank", 6], ["Legal", 7]])
    absent = [e.proposal for e in p.exceptions if e.kind == "missing_input" and e.proposal]
    assert any(e.kind == "unbound_region" for e in p.exceptions) and absent and all(
        "or_rule" not in x for x in absent), [(e.kind, e.proposal) for e in p.exceptions]


def test_a_current_input_bound_to_no_region_fails_a_ready_plan(tmp_path):
    _tb_plan(tmp_path, _TB_FULL, policy={"absence": "remove"})
    a = G.write_csv(tmp_path / "tb_a.csv", _TB_FULL[0], [r for r in _TB_FULL[1:] if r[0] != "Utilities"])
    b = G.write_csv(tmp_path / "tb_b.csv", _TB_FULL[0], [r for r in _TB_FULL[1:] if r[0] == "Utilities"])
    p = ironxl.plan(tmp_path / "w.ixl", [a, b], period="2026")
    assert p.status != "ready" and any(e.kind == "unbound_table" for e in p.exceptions)
    rec = _forged(tmp_path, p, lambda ops, pl: _ready(pl))
    assert rec.status == "fail" and any("tb_b: a current input bound to no region" in i for i in rec.items), rec.items


def test_units_and_currency_a_source_states_outside_its_columns_apply_to_its_columns(tmp_path):
    p = _tb_plan(tmp_path, _TB_FULL, fmt='"$"#,##0')
    assert p.status == "ready" and ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"
    body = "\n".join(",".join(map(str, r)) for r in _TB_FULL) + "\n"
    meta = {"units": "thousands", "tables": {"tb_m": [dict(zip(_TB_FULL[0], r)) for r in _TB_FULL[1:]]}}
    for name, text, why in (("tb_t.csv", "Trial balance 2026 (USD thousands)\n" + body, "in units of 1000"),
                            ("tb_2026_in_thousands.csv", body, "in units of 1000"),
                            ("tb_m.json", json.dumps(meta), "in units of 1000"),
                            ("tb_e.csv", "Trial balance 2026 - all amounts in euros\n" + body, "in ['eur']"),
                            ("tb_u.csv", "Amounts in USD\n" + body, None)):
        (tmp_path / name).write_text(text, encoding="utf-8")
        p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / name], period="2026")

        def bound(ops, pl):
            _ready(pl)
            pl.bindings[0].field_map = {"balance": "balance"}
            ops[:] = [o for o in ops if o.get("cell", "")[:1] != "C"] + [
                _set("Sheet", f"C{r}", str(v)) for r, (_a, _t, v) in enumerate(_TB_FULL[1:], 4)]
        rec = _forged(tmp_path, p, bound)
        assert (rec.status == "fail" and any(why in i for i in rec.items)) if why else rec.status == "pass", (
            name, rec.items)


def test_a_percent_headed_column_holds_points_only_when_every_value_is_above_one(tmp_path):
    wb = Workbook()
    for r in [["Segment margins FY2025"], [], ["Segment", "Margin"], ["Retail", 0.125], ["Online", 0.214]]:
        wb.active.append(r)
    for r in (4, 5):
        wb.active.cell(r, 2).number_format = "0.0%"
    wb.save(tmp_path / "m.xlsx")
    ironxl.learn(tmp_path / "m.xlsx", out=tmp_path / "m.ixl")
    for vals, written, ok in ((["13", "22.5"], ["0.13", "0.225"], True), (["13", "22.5"], ["13", "22.5"], False),
                              (["0.8", "0.5"], ["0.8", "0.5"], False), (["13", "0.5"], ["0.13", "0.005"], False)):
        src = G.write_csv(tmp_path / "m.csv", ["Segment", "Margin (%)"], list(zip(["Retail", "Online"], vals)))
        p = ironxl.plan(tmp_path / "m.ixl", [src], period="2026")

        def put(ops, pl, written=written):
            _ready(pl)
            pl.bindings[0].field_map = {"margin": "Margin (%)"}
            ops[:] = [o for o in ops if o.get("cell", "")[:1] != "B"] + [
                _set("Sheet", f"B{r}", v) for r, v in enumerate(written, 4)]
        rec = _forged(tmp_path, p, put)
        assert (rec.status == "pass") == ok, (vals, written, rec.items)
        if vals[0] == "0.8":
            assert any("percentage points or fractions?" in i for i in rec.items), rec.items


def test_a_category_change_needs_an_approved_reclassification_under_a_composite_identity(tmp_path):
    data = [["Employee ID", "Name", "Department", "Salary"]] + [
        r if r[0] != "E003" else ["E003", "Carol", "IT", 80000] for r in _EMP]
    _payroll(tmp_path, data)
    rid = next(r["id"] for r in ironxl.inspect(tmp_path / "w.ixl")["regions"] if r["kind"] == "records")
    name = next(f["id"] for f in ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["fields"] if f["header"] == "Name")
    ironxl.amend(tmp_path / "w.ixl", {"key_fields": {rid: ["key", name]}})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="2026")
    assert p.status != "ready" and p.bindings[0].identity == ["key", name], [e.message for e in p.exceptions]

    def moved(ops, pl):
        _ready(pl)
        for e in pl.ledger:
            e.status = "mapped" if e.status != "ignored" else e.status
        ops += [_set("Payroll", "C6", "IT", "text"), _set("Payroll", "D6", "80000")]
    rec = _forged(tmp_path, p, moved)
    assert rec.status == "fail" and any("without an approved reclassification" in i for i in rec.items), rec.items


def test_an_ignored_column_headed_like_a_field_must_agree_with_the_output(tmp_path):
    head = ["Employee ID", "Name", "Department", "Salary", "Notes"]
    emp = [r[:3] + [r[3] + 1000] for r in _EMP]
    _payroll(tmp_path, [head] + [r + ["x"] for r in emp])
    ironxl.amend(tmp_path / "w.ixl", {"ignore_columns": {"w": ["Notes"]}})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="2026")
    assert p.status == "ready" and ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"
    G.write_csv(tmp_path / "w.csv", head, [r + ["x"] if r[0] != "E003" else ["E003", "Caroline", "Sales", 81000,
                                                                              "x"] for r in emp])
    ironxl.amend(tmp_path / "w.ixl", {"ignore_columns": {"w": ["Name"]}})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="2026")
    rec = _forged(tmp_path, p, lambda ops, pl: _ready(pl))
    assert rec.status == "fail" and any("is 'Caroline' in the ignored column 'Name' but 'Carol'" in i
                                        for i in rec.items), (p.status, rec.items)


def test_a_typed_value_under_a_rolled_period_label_that_nothing_writes_is_review(tmp_path):
    rows = [["Income statement"], [], ["Line", "FY2025"], ["Revenue", 500], ["Cost of sales", -200],
            ["Gross profit", "=B4+B5"], ["Overheads", -150], ["Operating profit", "=B6+B7"], ["Tax", -30],
            ["Net profit", "=B8+B9"]]
    p, vals = _book(tmp_path, rows, [["Line", "FY2026"], ["Revenue", 620], ["Cost of sales", -250]])
    kept = [e for e in p.exceptions if e.kind == "stale_constant"]
    assert p.status != "ready" and vals.get("B3") == "FY2026" and len(kept) == 1, [e.message for e in p.exceptions]
    assert kept[0].proposal == {"rule": "role_overrides", "role_overrides": {"Sheet!B7": "assumption",
                                                                             "Sheet!B9": "assumption"}}
    ironxl.amend(tmp_path / "w.ixl", {"role_overrides": kept[0].proposal["role_overrides"]})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="2026")
    assert p.status == "ready", [e.message for e in p.exceptions]
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"


def test_a_schedules_numbering_under_a_rolled_title_is_not_last_periods_value(tmp_path):
    rows = [["Loan FY2025"], [], ["Parameter", "Value"], ["Principal", 1000], ["Rate", 0.05], [],
            ["Year", "Interest"], [1, "=$B$4*$B$5"], [2, "=$B$4*$B$5"], [3, "=$B$4*$B$5"]]
    p, _ = _book(tmp_path, rows, [["Parameter", "Value"], ["Principal", 2000], ["Rate", 0.06]])
    assert p.status == "ready", [e.message for e in p.exceptions]
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"


def test_a_list_replaced_whole_takes_its_style_from_its_own_rows(tmp_path):
    def replaced(rows):
        _book(tmp_path, rows, [["invoice", "amount"], ["INV-4", 40], ["INV-5", 50]])
        rid = ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["id"]
        ironxl.amend(tmp_path / "w.ixl", {"region_policies": {rid: dict(_MOVE)}, "table_bindings": {rid: "w"}})
        return ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="2026"), rid
    rows = [["Sales day book FY2025"], [], ["Invoice", "Amount"], ["INV-1", 100], ["INV-2", 200], ["INV-3", 300],
            ["Total", "=SUM(B4:B6)"]]
    p, _ = replaced(rows)
    assert p.status == "ready", [e.message for e in p.exceptions]
    from ironxl.writer.recreate import execute
    execute(p, p._bundle, tmp_path / "o.xlsx", overwrite=True)
    rec = next(c for c in ironxl.verify(tmp_path / "o.xlsx", plan=p, backends=[]).checks
               if c.id == "source_reconciliation")
    assert rec.status == "pass", rec.items
    ws = openpyxl.load_workbook(tmp_path / "o.xlsx")["Sheet"]
    assert [[c.value for c in r][:2] for r in ws.iter_rows(min_row=4, max_row=6)] == [
        ["INV-4", 40], ["INV-5", 50], ["Total", "=SUM(B4:B5)"]]
    p, rid = replaced([r + ([f"=B{i}*0.2"] if i > 3 and r[0] != "Total" else []) for i, r in enumerate(rows, 1)])
    assert p.status == "ready", [e.message for e in p.exceptions]
    execute(p, p._bundle, tmp_path / "o.xlsx", overwrite=True)
    ws = openpyxl.load_workbook(tmp_path / "o.xlsx")["Sheet"]
    assert [[c.value for c in r][:3] for r in ws.iter_rows(min_row=4, max_row=6)] == [
        ["INV-4", 40, "=B4*0.2"], ["INV-5", 50, "=B5*0.2"], ["Total", "=SUM(B4:B5)", None]]


def test_a_list_left_with_no_rows_is_review(tmp_path):
    rows = [["Sales day book FY2025"], [], ["Invoice", "Amount"], ["INV-1", 100], ["INV-2", 200],
            ["Total", "=SUM(B4:B5)"]]
    _book(tmp_path, rows, [["invoice", "amount"], ["INV-9", 1]])
    rid = ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["id"]
    ironxl.amend(tmp_path / "w.ixl", {"region_policies": {rid: dict(_MOVE)}, "table_bindings": {rid: "w"},
                                      "ignore_keys": ["INV-9"]})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="2026")
    assert p.status == "review" and [e.id for e in p.exceptions if e.severity != "info"] == [f"emptied-{rid}"]
    assert next(e for e in p.exceptions if e.id == f"emptied-{rid}").proposal["absence"] == "zero"


def test_a_field_formatted_percent_on_some_rows_is_read_row_by_row(tmp_path):
    wb = Workbook()
    for r in [["Loan terms FY2025"], [], ["Parameter", "Value"], ["Rate", 0.065], ["Principal", 250000],
              ["Term", 60]]:
        wb.active.append(r)
    wb.active["B4"].number_format = "0.00%"
    wb.save(tmp_path / "l.xlsx")
    ironxl.learn(tmp_path / "l.xlsx", out=tmp_path / "l.ixl")
    src = G.write_csv(tmp_path / "l.csv", ["Parameter", "Value"], [["Rate", "7.25%"], ["Principal", "260000"],
                                                                   ["Term", "48"]])
    p = ironxl.plan(tmp_path / "l.ixl", [src], period="2026")
    vals = {o["cell"]: o.get("value") for o in p.operations if o["op"] == "set_value"}
    assert p.status == "ready" and (vals["B4"], vals["B5"]) == ("0.0725", "260000"), [e.message for e in p.exceptions]
    assert ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"


def test_a_date_among_numbers_is_that_records_question_and_dates_as_often_as_not_make_no_numbers(tmp_path):
    assert column_rules(None, ["5", "6", "2026-01-31"])[0] is None
    assert column_rules(None, ["5", "31/01/2026"])[0] is False
    p = _tb_plan(tmp_path, [r if r[0] != "Rent" else ["Rent", "Expense", "2026-01-31"] for r in _TB_FULL])
    assert p.status != "ready"
    rec = _forged(tmp_path, p, lambda ops, pl: _ready(pl))
    assert rec.status == "fail" and any("gives a date, '2026-01-31', for a number" in i for i in rec.items), rec.items


def test_a_bound_name_that_changed_lands_like_a_value(tmp_path):
    rows = [["Ledger FY2025"], [], ["Code", "Account", "Amount"], ["4000", "Sales", 10], ["5000", "Rent", 20],
            ["Total", None, "=SUM(C4:C5)"]]
    p, vals = _book(tmp_path, rows, [["code", "account", "amount"], ["4000", "Sales", 11], ["5000", "Office rent", 21]])
    assert p.status == "ready" and vals["B5"] == "Office rent", [e.message for e in p.exceptions]
    rec = _forged(tmp_path, p, lambda ops, pl: ops.remove(next(o for o in ops if o.get("cell") == "B5")))
    assert rec.status == "fail" and any("is 'Office rent' in the data but 'rent' in the output" in i
                                        for i in rec.items), rec.items


def test_expansion_is_not_proposed_where_the_writer_could_not_add_the_row(tmp_path):
    rows = [["Income statement FY2025"], [], ["Line", "Amount"], ["Revenue", 500], ["Cost of sales", -200],
            ["Gross profit", "=B4+B5"]]
    data = [["line", "amount"], ["Revenue", 510], ["Cost of sales", -210], ["Other income", 5]]
    p, _ = _book(tmp_path, rows, data)
    e = next(e for e in p.exceptions if e.kind == "new_unmapped")
    assert e.proposal is None and "a new row could not be written" in e.message, (e.message, e.proposal)
    rows[5] = ["Gross profit", "=SUM(B4:B5)"]
    p, _ = _book(tmp_path, rows, data)
    assert next(e for e in p.exceptions if e.kind == "new_unmapped").proposal["expansion"] == "authorized"


def test_a_header_only_source_is_zero_records_and_absence_zero_verifies(tmp_path):
    rows = [["Deposits in transit December 2025"], [], ["Deposit ref", "Description", "Amount"],
            ["DEP-1230", "Cash", 120.5], ["DEP-1231", "Card", 80], ["Total", None, "=SUM(C4:C5)"]]
    _book(tmp_path, rows, [["Deposit ref", "Description", "Amount"]], period="Dec 2026")
    assert next(iter(read_source(tmp_path / "w.csv").values())) == []
    rid = ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["id"]
    ironxl.amend(tmp_path / "w.ixl", {"region_policies": {rid: {"absence": "zero", "empty": "allowed"}}})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="Dec 2026")
    assert p.status == "ready", [e.message for e in p.exceptions]
    rec = next(c for c in ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).checks
               if c.id == "source_reconciliation")
    assert rec.status == "pass" and "2 cells explained by approved policies" in rec.detail, (rec.detail, rec.items)


def test_a_name_formulas_look_up_is_not_renamed_and_a_ready_plan_that_kept_it_fails(tmp_path):
    from ironxl.writer.recreate import execute
    wb = Workbook()
    ws = wb.active
    ws.title = "TB"
    for r in [["Trial balance FY2025"], [], ["Code", "Account", "Balance"], ["4000", "Sales", 900],
              ["4100", "Services", 210], ["6100", "Rent", 40], ["Total", None, "=SUM(C4:C6)"]]:
        ws.append(r)
    wb.create_sheet("Summary")["B1"] = '=SUMIF(TB!$B$4:$B$6,"Sales",TB!$C$4:$C$6)'
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
    data = [["Code", "Account", "Balance"], ["4000", "Product sales", 905], ["4100", "Services", 230],
            ["6100", "Rent", 41]]
    p = ironxl.plan(tmp_path / "w.ixl", [G.write_csv(tmp_path / "w.csv", data[0], data[1:])], period="2026")
    assert p.status == "review" and not any(o.get("cell") == "TB!B4" for o in p.operations), p.operations
    rec = _forged(tmp_path, p, lambda ops, pl: _ready(pl))
    assert rec.status == "fail" and any("but 'sales' in the output: formulas look" in i for i in rec.items), rec.items
    execute(p, p._bundle, tmp_path / "o.xlsx", overwrite=True, allow_partial=True)
    rec = next(c for c in ironxl.verify(tmp_path / "o.xlsx", plan=p, backends=[]).checks
               if c.id == "source_reconciliation")
    assert rec.status == "warn", rec.items


def test_scales_and_currencies_stated_as_teur_mio_tsd_iso_codes_or_unknown_names_are_read(tmp_path):
    _tb_plan(tmp_path, _TB_FULL, fmt='"$"#,##0')
    body = "\n".join(",".join(map(str, r)) for r in _TB_FULL) + "\n"
    meta = {"currency": "SEK", "tables": {"tb_m": [dict(zip(_TB_FULL[0], r)) for r in _TB_FULL[1:]]}}
    for name, text, why in (("tb_k.csv", "Amounts in kUSD\n" + body, "in units of 1000"),
                            ("tb_t.csv", "Betraege in TUSD\n" + body, "in units of 1000"),
                            ("tb_s.csv", "in Tsd. USD\n" + body, "in units of 1000"),
                            ("tb_o.csv", "Amounts in Mio. USD\n" + body, "in units of 1000000"),
                            ("tb_n.csv", "Amounts in MUSD\n" + body, "in units of 1000000"),
                            ("tb_r.csv", "Amounts in Mrd. USD\n" + body, "in units of 1000000000"),
                            ("tb_m.json", json.dumps(meta), "in ['sek']"),
                            ("tb_c.csv", "Amounts in Canadian dollars\n" + body, "canadian dollars"),
                            ("tb_f.csv", "Amounts in francs\n" + body, "francs"),
                            ("tb_u.csv", "Amounts in U.S. dollars\n" + body, None),
                            ("tb_d.csv", "Amounts in dollars\n" + body, None),
                            ("tb_a.csv", "ALL accounts - TOP 10\n" + body, None)):
        (tmp_path / name).write_text(text, encoding="utf-8")
        p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / name], period="2026")

        def bound(ops, pl):
            _ready(pl)
            pl.bindings[0].field_map = {"balance": "balance"}
            ops[:] = [o for o in ops if o.get("cell", "")[:1] != "C"] + [
                _set("Sheet", f"C{r}", str(v)) for r, (_a, _t, v) in enumerate(_TB_FULL[1:], 4)]
        rec = _forged(tmp_path, p, bound)
        assert (rec.status == "fail" and any(why in i for i in rec.items)) if why else rec.status == "pass", (
            name, rec.items)


@pytest.mark.parametrize("typed", ["=-150", "=12*-12.5", "=(100+50)*-1"])
def test_a_value_typed_as_a_formula_of_numbers_under_a_rolled_label_is_review(tmp_path, typed):
    rows = [["Income statement"], [], ["Line", "FY2025"], ["Revenue", 500], ["Cost of sales", -200],
            ["Gross profit", "=B4+B5"], ["Overheads", typed], ["Operating profit", "=B6+B7"]]
    p, _ = _book(tmp_path, rows, [["Line", "FY2026"], ["Revenue", 620], ["Cost of sales", -250]])
    kept = [e for e in p.exceptions if e.kind == "stale_constant"]
    assert p.status != "ready" and [e.refs for e in kept] == [["Sheet!B7"]], [e.message for e in p.exceptions]


@pytest.mark.parametrize("fmt", ['0.00"%"', "0.00\\%"])
def test_a_quoted_or_escaped_percent_sign_is_text_and_its_field_holds_points(tmp_path, fmt):
    assert unit_from_format(fmt) == "number" and unit_from_format('0%;"-"') == "percent"
    wb = Workbook()
    for r in [["Loan book FY2025"], [], ["Loan", "Principal", "Rate"], ["L-1", 100, 7.25], ["L-2", 250, 6.5]]:
        wb.active.append(r)
    for r in (4, 5):
        wb.active.cell(r, 3).number_format = fmt
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
    src = G.write_csv(tmp_path / "w.csv", ["Loan", "Principal", "Rate"], [["L-1", 95, "7.75%"], ["L-2", 240, "6%"]])
    p = ironxl.plan(tmp_path / "w.ixl", [src], period="2026")
    for written, ok in ((["7.75", "6"], True), (["0.0775", "0.06"], False)):
        def put(ops, pl, written=written):
            _ready(pl)
            ops[:] = [o for o in ops if o.get("cell", "")[:1] != "C"] + [
                _set("Sheet", f"C{r}", v) for r, v in enumerate(written, 4)]
        rec = _forged(tmp_path, p, put)
        assert rec.status == ("pass" if ok else "fail"), (written, rec.items)


@pytest.mark.parametrize("policy", [{"absence": "zero"}, {"absence": "remove"}, {"expansion": "authorized"}])
def test_last_periods_distinctive_values_again_are_questioned_though_a_record_came_or_went(tmp_path, monkeypatch,
                                                                                           policy):
    _quiet(monkeypatch, "unchanged")
    rows = [["Trial balance FY2025"], [], ["Account", "Balance"], ["Sales", 900], ["Services", 210], ["COGS", 400],
            ["Rent", 40], ["Insurance", 5], ["Total", "=SUM(B4:B8)"]]
    data = [["Account", "Balance"]] + [r for r in rows[3:8] if r[0] != "Insurance" or "expansion" in policy] + (
        [["Bank fees", 12]] if "expansion" in policy else [])
    p, _ = _amended(tmp_path, rows, data, policy)
    _refused(p, tmp_path, "equals the reference workbook's")


def test_a_source_of_no_records_needs_its_empty_approved(tmp_path):
    rows = [["Deposits in transit December 2025"], [], ["Deposit ref", "Description", "Amount"],
            ["DEP-1230", "Cash", 120.5], ["DEP-1231", "Card", 80], ["Total", None, "=SUM(C4:C5)"]]
    _book(tmp_path, rows, [["Deposit ref", "Description", "Amount"]], period="Dec 2026")
    rid = ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["id"]
    ironxl.amend(tmp_path / "w.ixl", {"region_policies": {rid: {"absence": "zero"}}})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="Dec 2026")
    e = next(e for e in p.exceptions if e.id == f"empty-{rid}")
    assert p.status == "review" and e.proposal == {"rule": "region_policies.empty", "region": rid, "empty": "allowed"}
    rec = _forged(tmp_path, p, lambda ops, pl: _ready(pl))
    assert rec.status == "fail" and any("no records" in i for i in rec.items), rec.items
    ironxl.amend(tmp_path / "w.ixl", {"region_policies": {rid: {"absence": "zero", "empty": "allowed"}}})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv"], period="Dec 2026")
    assert p.status == "ready" and ironxl.verify(ironxl.recreate(p, tmp_path / "o.xlsx")).status == "verified"


def test_every_input_whatever_its_role_is_bound_and_dated_and_roles_are_current_or_history(tmp_path):
    from ironxl.ir.plan_integrity import validate_plan_dict
    from ironxl.ir.schema import pretty_json
    rows = [["Trial balance FY2025"], [], ["Account", "Balance"], ["Sales", 900], ["Rent", 40], ["Insurance", 5],
            ["Total", "=SUM(B4:B6)"]]
    _amended(tmp_path, rows, [["Account", "Balance"], ["Sales", 905], ["Rent", 41]], {"absence": "remove"})
    late = G.write_csv(tmp_path / "tb_2026_late.csv", ["Account", "Balance"], [["Insurance", 6]])
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "w.csv", late], period="2026")
    for role, why in (("history:2025", "is for FY2026 but is used as FY2025"), ("prior", "prior input bound to")):
        def relabel(ops, pl, role=role):
            _ready(pl)
            next(i for i in pl.inputs if i["name"] == "tb_2026_late")["role"] = role
        rec = _forged(tmp_path, p, relabel)
        assert rec.status == "fail" and any(why in i for i in rec.items), (role, rec.items)
    d = json.loads(pretty_json(p))
    assert not [x for x in validate_plan_dict(d) if "role" in x]
    d["inputs"][1]["role"] = "prior"
    assert any("inputs[1].role" in x for x in validate_plan_dict(d))


def test_a_record_of_no_identity_is_not_read_by_the_format_of_a_reference_row_of_none(tmp_path):
    wb = Workbook()
    for r in [["KPIs FY2025"], [], ["Metric", "Unit", "Value"], ["Margin", "ratio", 0.25], ["Growth", None, 0.1],
              ["Units", "each", 120], ["Staff", "fte", 30]]:
        wb.active.append(r)
    for r in (4, 5):
        wb.active.cell(r, 3).number_format = "0.0%"
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
    rid = ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["id"]
    ironxl.amend(tmp_path / "w.ixl", {"key_fields": {rid: ["key", "unit"]}})       # Growth's identity: unreadable
    src = G.write_csv(tmp_path / "w.csv", ["Metric", "Unit", "Value"], [["Margin", "ratio", "0.3"], ["Growth", "", "45"],
                                                                        ["Units", "each", "130"], ["Staff", "fte", "31"]])
    p = ironxl.plan(tmp_path / "w.ixl", [src], period="2026")
    rec = _forged(tmp_path, p, lambda ops, pl: _ready(pl))
    assert rec.status == "fail" and any("'Growth'" in i for i in rec.items) and not any(
        "C4" in i for i in rec.items), rec.items


def test_a_quarter_or_month_workbook_rolls_to_the_quarter_or_month_given_and_never_only_its_year(tmp_path):
    from ironxl.infer.periods import parse_period
    assert [parse_period(t) for t in ("FY2026", "FY26", "2026Q1", "Q1-26", "December 2026", "Dec-26", "12/2026",
                                      "H1 2026", "31 December 2026")] \
        == [(2026, "Y", None), (2026, "Y", None), (2026, "Q", 1), (2026, "Q", 1), (2026, "M", 12),
            (2026, "M", 12), (2026, "M", 12), None, None]
    data = [["Account", "Amount"], ["Rent", 11], ["Travel", 21]]

    def run(title, period, more=()):
        return _book(tmp_path, [[title], *more, [], ["Account", "Amount"], ["Rent", 10], ["Travel", 20]], data,
                     period=period)
    for title, period, want in (("Sales Q4 2025", "Q1 2026", "Sales Q1 2026"),
                                ("Sales 2026-Q1", "Q2 2026", "Sales 2026-Q2"),
                                ("Sales December 2025", "Jan 2026", "Sales January 2026"),
                                ("Sales DEC-25", "2026-01", "Sales JAN-26"),
                                ("Sales FY2025", "FY2026", "Sales FY2026"),
                                ("Sales FY2025", "Q1 2026", "Sales FY2026"),      # a year label: its year only
                                ("Staff at 31 December 2025", "2026", "Staff at 31 December 2026")):     # a date
        p, vals = run(title, period)
        assert p.status == "ready" and vals["A1"] == want, (title, vals.get("A1"), [e.message for e in p.exceptions])
    for title, period, why in (("Sales Q4 2025", "2026", "give the period as e.g. 'Q1 2026'"),
                               ("Sales December 2025", "Q1 2026", "give the period as e.g. 'Jan 2026'"),
                               ("Sales Q4 2025", "H1 2026", "not a year, quarter or month")):
        p, vals = run(title, period)
        assert "A1" not in vals and any(why in e.message for e in p.exceptions if e.severity == "review"), (
            title, period, [e.message for e in p.exceptions])
    p, vals = run("Sales Q4 2025", "Q1 2026", [["Compared with Q4 2024"]])      # the same quarter a year before
    assert vals["A2"] == "Compared with Q1 2025", [e.message for e in p.exceptions]
    p, vals = run("Sales Q4 2025", "Q1 2026", [["Compared with Q3 2025"]])      # a series: shifted by one quarter
    assert (vals["A1"], vals["A2"]) == ("Sales Q1 2026", "Compared with Q4 2025"), [e.message for e in p.exceptions]


def test_a_current_source_named_for_another_quarter_or_month_is_not_current(tmp_path):
    data = [["Account", "Amount"], ["Rent", 11], ["Travel", 21]]
    for title, fn, given, other in (("Sales Q4 2025", "sales_q1_2026.csv", "Q1 2026", "Q2 2026"),
                                    ("AP December 2025", "ap_dec2026.csv", "Dec 2026", "Nov 2026")):
        _book(tmp_path, [[title], [], ["Account", "Amount"], ["Rent", 10], ["Travel", 20]], data)
        p = ironxl.plan(tmp_path / "w.ixl", [G.write_csv(tmp_path / fn, data[0], data[1:])], period=given)
        assert p.status == "ready", [e.message for e in p.exceptions]
        assert _forged(tmp_path, p, lambda ops, pl: None).status == "pass"

        def moved(ops, pl, other=other):
            pl.params = dict(pl.params, period=other)
        rec = _forged(tmp_path, p, moved)
        assert rec.status == "fail" and any(f"is for {given} but is used as {other}" in i for i in rec.items), rec.items


def test_a_table_named_for_one_sheet_must_not_feed_another(tmp_path):
    wb = Workbook()
    for i, m in enumerate(("Jan", "Feb", "Mar")):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = m
        for r in [[f"Management accounts {m} 2025"], ["Account", "Amount"], ["Revenue", 80 + i], ["Rent", -6 - i],
                  ["Net profit", "=SUM(B3:B4)"]]:
            ws.append(r)
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
    rid = {g["sheet"]: g["id"] for g in ironxl.inspect(tmp_path / "w.ixl")["regions"]}
    srcs = [G.write_csv(tmp_path / f"tb_{m}_2026.csv", ["Account", "Amount"], [["Revenue", 90 + i], ["Rent", -7 - i]])
            for i, m in enumerate(("jan", "feb", "mar"))]
    ironxl.amend(tmp_path / "w.ixl", {"table_bindings": {rid["Jan"]: "tb_jan_2026", rid["Feb"]: "tb_feb_2026",
                                                         rid["Mar"]: "tb_mar_2026"}})
    p = ironxl.plan(tmp_path / "w.ixl", srcs, period="2026")
    assert p.status == "ready" and _forged(tmp_path, p, lambda ops, pl: None).status == "pass"
    ironxl.amend(tmp_path / "w.ixl", {"table_bindings": {rid["Jan"]: "tb_mar_2026", rid["Mar"]: "tb_jan_2026"}})
    p = ironxl.plan(tmp_path / "w.ixl", srcs, period="2026")
    rec = _forged(tmp_path, p, lambda ops, pl: _ready(pl))
    assert rec.status == "fail" and "table 'tb_jan_2026' is named for sheet 'Jan' but feeds 'Mar'" in rec.items, \
        rec.items


def test_a_field_headed_by_a_date_takes_no_column_of_another_date(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.append(["Cash flow forecast 2026"])
    ws.append([])
    ws.append(["Line", dt.datetime(2026, 1, 5), dt.datetime(2026, 1, 12)])
    for r in (["Receipts", 100, 110], ["Payroll", -50, -55]):
        ws.append(r)
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
    g = ironxl.inspect(tmp_path / "w.ixl")["regions"][0]
    cols = [f["id"] for f in g["fields"] if f["role"] == "input"]
    for days, ok in ((("2026-01-05", "2026-01-12"), True), (("2026-04-06", "2026-04-13"), False)):
        ironxl.amend(tmp_path / "w.ixl", {"field_bindings": {g["id"]: dict(zip(cols, days))}})
        src = G.write_csv(tmp_path / "w.csv", ["Line", *days], [["Receipts", 120, 130], ["Payroll", -60, -65]])
        p = ironxl.plan(tmp_path / "w.ixl", [src], period="2026")
        rec = _forged(tmp_path, p, lambda ops, pl: _ready(pl))
        assert (rec.status == "pass") if ok else (rec.status == "fail" and any(
            "column '2026-04-06' is dated 2026-04-06, the field it feeds 2026-01-05" in i for i in rec.items)), (
            days, rec.items, [e.message for e in p.exceptions])


def test_with_history_given_the_comparative_of_a_formula_total_says_history_holds_no_totals(tmp_path):
    wb = Workbook()
    for r in [["Funds FY2025"], [], ["Line", "Unrestricted", "Restricted", "Total 2025", "Total 2024"],
              ["Grants", 10, 20, "=B4+C4", 25], ["Donations", 5, 1, "=B5+C5", 7]]:
        wb.active.append(r)
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
    rid = ironxl.inspect(tmp_path / "w.ixl")["regions"][0]["id"]
    ironxl.amend(tmp_path / "w.ixl", {"historical": {f"{rid}:total_2024": {"policy": "rollforward"}}})
    head = ["Line", "Unrestricted", "Restricted"]
    cur = G.write_csv(tmp_path / "funds_2026.csv", head, [["Grants", 11, 21], ["Donations", 6, 2]])
    his = G.write_csv(tmp_path / "funds_2025.csv", head, [["Grants", 10, 20], ["Donations", 5, 1]])
    for history, says, proposal in ((None, "supply it with history", {"supply_history": "2025"}),
                                    ({"2025": [his]}, "'Total 2025' is a formula total, and history supplies data",
                                     None)):
        p = ironxl.plan(tmp_path / "w.ixl", [cur], period="2026", history=history)
        e = next(e for e in p.exceptions if e.id == f"hist-missing-{rid}-total_2024")
        assert p.status == "review" and says in e.message and e.proposal == proposal, (e.message, e.proposal)


def test_the_opening_input_of_a_region_nothing_feeds_is_a_kept_constant_under_a_rolled_title(tmp_path):
    wb = Workbook()
    for r in [["Cash forecast FY2025"], [], ["Line", "W1", "W2", "W3"], ["Opening cash", 100, "=B8", "=C8"],
              ["Receipts", 50, 60, 70], ["Payments", -20, -30, -40], ["Net", "=SUM(B5:B6)", "=SUM(C5:C6)", "=SUM(D5:D6)"],
              ["Closing", "=B4+B7", "=C4+C7", "=D4+D7"]]:
        wb.active.append(r)
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
    cur = G.write_csv(tmp_path / "cash_2026.csv", ["Line", "W1", "W2", "W3"],
                      [["Receipts", 55, 65, 75], ["Payments", -25, -35, -45]])
    p = ironxl.plan(tmp_path / "w.ixl", [cur], period="2026")
    e = next(e for e in p.exceptions if e.kind == "stale_constant")
    assert p.status == "review" and e.refs == ["Sheet!B4"] and e.proposal == {
        "rule": "role_overrides", "role_overrides": {"Sheet!B4": "assumption"}}, [x.message for x in p.exceptions]


def test_a_pack_of_month_sheets_rolls_its_years_and_keeps_its_quarters_and_months(tmp_path):
    wb = Workbook()
    wb.active.title = "Jan"
    for m in ("Jan", "Feb", "Mar"):
        ws = wb[m] if m == "Jan" else wb.create_sheet(m)
        for r in [[f"Management accounts {m} 2025"], [], ["Account", "Amount"], ["Rent", 10], ["Travel", 20]]:
            ws.append(r)
    wb.create_sheet("Summary")["A1"] = "Q1 2025 summary"
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
    files = [G.write_csv(tmp_path / f"tb_{m.lower()}_2026.csv", ["Account", "Amount"], [["Rent", 11], ["Travel", 21]])
             for m in ("Jan", "Feb", "Mar")]
    p = ironxl.plan(tmp_path / "w.ixl", files, period="2026")
    got = {o["sheet"]: o["value"] for o in p.operations if o["op"] == "set_value" and o["cell"] == "A1"}
    assert got == {"Jan": "Management accounts Jan 2026", "Feb": "Management accounts Feb 2026",
                   "Mar": "Management accounts Mar 2026", "Summary": "Q1 2026 summary"}, [
        e.message for e in p.exceptions]


def test_one_review_for_an_unreadable_column_and_the_absence_proposal_names_its_options(tmp_path):
    wb = Workbook()
    for r in [["KPIs FY2025"], [], ["Region", "Revenue", "Margin"], ["North", 1000, 0.1], ["South", 2000, 0.2],
              ["East", 3000, 0.3]]:
        wb.active.append(r)
    for r in (4, 5, 6):
        wb.active.cell(r, 3).number_format = "0.0%"
    wb.save(tmp_path / "k.xlsx")
    ironxl.learn(tmp_path / "k.xlsx", out=tmp_path / "k.ixl")
    src = G.write_csv(tmp_path / "k.csv", ["region", "revenue", "margin"], [["North", 1, "12.5"], ["South", 2, "13"]])
    p = ironxl.plan(tmp_path / "k.ixl", [src], period="2026")
    kinds = [e.id.split("-")[0] for e in p.exceptions if e.kind == "invalid_value"]
    assert kinds == ["unclear"], [e.message for e in p.exceptions]
    e = next(e for e in p.exceptions if e.kind == "missing_input")
    assert e.proposal == {"supply": "East", "or_rule": "region_policies.absence", "region": e.region_id,
                          "options": ["carryforward", "remove", "zero"]}


def test_the_independent_reading_takes_cp1252_mixed_percents_by_value_and_periods_at_their_grain(tmp_path):
    from ironxl.verify.sources import as_period, column_rules, other_period, period_tokens, read_source, to_decimal

    def sub_periods(name):
        return {t[2:] for t in period_tokens(name) if t[3] in "QM"}
    (tmp_path / "cp.csv").write_bytes("account,amount\nCafé,100\n".encode("cp1252"))
    assert [r for _l, r in read_source(tmp_path / "cp.csv")["cp"]] == [{"account": "Café", "amount": "100"}]
    (tmp_path / "bad.csv").write_bytes(b"account,amount\nCaf\x81,100\n")       # undefined in cp1252: refused
    with pytest.raises(ValueError):
        read_source(tmp_path / "bad.csv")
    vals = ["12.5%", "0", "0.4", None]
    rule = column_rules(None, vals, percent=True)            # value by value, always
    assert rule[3] and [to_decimal(v, *rule) for v in vals] == [
        (Decimal("0.125"), True), (Decimal(0), True), (None, False), (None, True)]
    assert as_period("FY26") == (2026, "Y", None)
    q1, jan, apr = as_period("Q1 2026"), as_period("Jan 2026"), as_period("Apr 2026")
    assert [other_period(g, sub_periods(n)) for g, n in ((q1, "tb_jan_2026"), (q1, "tb_apr_2026"),
                                                          (q1, "sales_q2_2026"), (jan, "sales_q1_2026"),
                                                          (apr, "sales_q1_2026"), (jan, "tb_jan_2026"))] == [
        False, True, True, False, True, False]


def test_a_series_shifts_by_the_plans_delta_in_each_labels_own_unit(tmp_path):
    def book(titles, period):
        wb = Workbook()
        wb.active.title = titles[0][0]
        for sheet, title in titles:
            ws = wb[sheet] if sheet in wb.sheetnames else wb.create_sheet(sheet)
            for r in [[title], [], ["Account", "Amount"], ["Rent", 10], ["Travel", 20]]:
                ws.append(r)
        wb.save(tmp_path / "w.xlsx")
        ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
        files = [G.write_csv(tmp_path / f"tb_{sheet.lower()}.csv", ["Account", "Amount"], [["Rent", 11], ["Travel", 21]])
                 for sheet, _t in titles]
        p = ironxl.plan(tmp_path / "w.ixl", files, period=period)
        return p, {o["sheet"]: o["value"] for o in p.operations if o["op"] == "set_value" and o["cell"] == "A1"}
    # a month series under a quarter plan: the latest month (Dec 2025) is in Q4 2025, one quarter -> three months
    p, got = book([("Oct", "Accounts Oct 2025"), ("Nov", "Accounts Nov 2025"), ("Dec", "Accounts Dec 2025")], "Q1 2026")
    assert got == {"Oct": "Accounts Jan 2026", "Nov": "Accounts Feb 2026", "Dec": "Accounts Mar 2026"}, [
        e.message for e in p.exceptions]
    # a month series under a month plan, across the year end; and a quarter series under a month plan: not exact
    p, got = book([("Nov", "Accounts Nov 2025"), ("Dec", "Accounts Dec 2025")], "Mar 2026")
    assert got == {"Nov": "Accounts Feb 2026", "Dec": "Accounts Mar 2026"}, [e.message for e in p.exceptions]
    p, got = book([("Q3", "Sales Q3 2025"), ("Q4", "Sales Q4 2025")], "Jan 2026")
    assert got == {} and {e.id for e in p.exceptions if e.kind == "period"} >= {"relabel-Q3!A1", "relabel-Q4!A1"}


def _dated(tmp_path, title, b2, period):
    """A title, an 'As at' date in B2 and a records region fed by a CSV, planned for ``period``: (plan, {cell: op})."""
    wb = Workbook()
    for r in [[title], ["As at", b2], [], ["Supplier", "Amount"], ["Aviva", 100], ["Sage", 50], ["Total", "=SUM(B5:B6)"]]:
        wb.active.append(r)
    wb.active["B2"].number_format = "dd/mm/yyyy"
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
    p = ironxl.plan(tmp_path / "w.ixl", [G.write_csv(tmp_path / "p.csv", ["Supplier", "Amount"],
                                                       [["Aviva", 110], ["Sage", 55]])], period=period)
    return p, {o["cell"]: (o["value"], o["type"]) for o in p.operations if o["op"] == "set_value" and o["row"] < 3}


def test_a_period_end_date_cell_rolls_once_approved_and_is_written_as_a_date_in_its_own_format(tmp_path):
    from ironxl.writer.recreate import execute
    p, got = _dated(tmp_path, "Prepayments schedule", dt.date(2025, 12, 31), "2026")    # no year but the date's
    e = next(e for e in p.exceptions if e.kind == "stale_constant")
    assert p.status == "review" and got == {} and e.proposal == {
        "rule": "role_overrides", "role_overrides": {"Sheet!B2": "assumption"},
        "options": {"Sheet!B2": ["assumption", "period_date"]}}, [x.message for x in p.exceptions]
    ironxl.amend(tmp_path / "w.ixl", {"role_overrides": {"Sheet!B2": "period_date"}})
    p = ironxl.plan(tmp_path / "w.ixl", [tmp_path / "p.csv"], period="2026")
    got = {o["cell"]: (o["value"], o["type"]) for o in p.operations if o["op"] == "set_value" and o["row"] < 3}
    assert p.status == "ready" and got == {"B2": ("2026-12-31", "date")}, [e.message for e in p.exceptions]
    execute(p, p._bundle, tmp_path / "o.xlsx", overwrite=True)
    cell = openpyxl.load_workbook(tmp_path / "o.xlsx")["Sheet"]["B2"]
    assert (cell.value, cell.number_format) == (dt.datetime(2026, 12, 31), "dd/mm/yyyy")
    with pytest.raises(Exception, match="not in \\['assumption', 'period_date'\\]"):
        ironxl.amend(tmp_path / "w.ixl", {"role_overrides": {"Sheet!B2": "input"}})


def test_a_loan_start_on_the_first_of_january_is_kept_for_review_not_rolled(tmp_path):
    p, got = _dated(tmp_path, "Loan schedule FY2025", dt.date(2025, 1, 1), "2026")
    e = next(e for e in p.exceptions if e.kind == "stale_constant")
    assert p.status == "review" and "B2" not in got and e.refs == ["Sheet!B2"] and e.proposal["options"] == {
        "Sheet!B2": ["assumption", "period_date"]}, [x.message for x in p.exceptions]


@pytest.mark.parametrize("period,a1,b2", [
    ("Dec 2026", "Aged creditors report as at 31 December 2026", "2026-12-31"),      # a month-end: the period's end
    ("Nov2026", "Aged creditors report as at 30 November 2026", "2026-11-30"),
    ("2026", "Aged creditors report as at 30 November 2026", "2026-11-30")])
def test_a_dated_title_and_its_as_at_cell_move_to_the_period_given(tmp_path, period, a1, b2):
    p, got = _dated(tmp_path, "Aged creditors report as at 30 November 2025", dt.date(2025, 11, 30), period)
    assert p.status == "ready" and got == {"A1": (a1, "text"), "B2": (b2, "date")}, [e.message for e in p.exceptions]


def test_a_mid_month_date_marking_the_period_is_review_under_a_month_plan(tmp_path):
    p, got = _dated(tmp_path, "Report as at 15 November 2025", dt.date(2025, 11, 15), "Dec 2026")
    assert got == {} and {e.id for e in p.exceptions if e.severity == "review"} >= {
        "relabel-Sheet!A1", "period-date-Sheet!B2"}, [e.message for e in p.exceptions]
    p, got = _dated(tmp_path, "Report as at 15 November 2025", dt.date(2025, 11, 15), "2026")    # a year: exact
    assert got == {"A1": ("Report as at 15 November 2026", "text"), "B2": ("2026-11-15", "date")}


@pytest.mark.parametrize("label,period,want", [("Balance at 28 Feb 2025", "2026", "Balance at 28 Feb 2026"),
                                               ("Balance at 29 February 2024", "2025", "Balance at 28 February 2025"),
                                               ("Balance at 28-Feb-2027", "2028", "Balance at 29-Feb-2028"),
                                               ("Balance at 2027-02-28", "2028", "Balance at 2028-02-29")])
def test_a_month_end_in_a_label_stays_a_month_end(tmp_path, label, period, want):
    p, vals = _book(tmp_path, [[label], [], ["Account", "Amount"], ["Rent", 10], ["Travel", 20]],
                    [["Account", "Amount"], ["Rent", 11], ["Travel", 21]], period=period)
    assert vals["A1"] == want, [e.message for e in p.exceptions]


def test_dates_the_region_keeps_are_compared_as_calendar_dates(tmp_path):
    wb = Workbook()
    for r in [["Trial balance FY2025"], [], ["Account", "Amount"], ["Rent", 10], ["Travel", 20]]:
        wb.active.append(r)
    inv = wb.create_sheet("Invoices")
    for r in [["Open invoices FY2025"], [], ["Invoice", "Invoice Date", "Amount"],
              ["INV-1", dt.date(2025, 11, 12), 40], ["INV-2", dt.date(2025, 10, 15), 30], ["Total", None, "=SUM(C4:C5)"]]:
        inv.append(r)
    for r in (4, 5):
        inv.cell(r, 2).number_format = "dd/mm/yyyy"
    wb.save(tmp_path / "w.xlsx")
    ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
    rid = next(g["id"] for g in ironxl.inspect(tmp_path / "w.ixl")["regions"] if g["sheet"] == "Invoices")
    ironxl.amend(tmp_path / "w.ixl", {"region_policies": {rid: {"source": "none"}}})
    p = ironxl.plan(tmp_path / "w.ixl", [G.write_csv(tmp_path / "tb_2026.csv", ["Account", "Amount"],
                                                       [["Rent", 11], ["Travel", 21]])], period="2026")
    rec = _forged(tmp_path, p, lambda ops, pl: _ready(pl))       # its kept values are review; their dates stay
    assert not any("values stay" in i for i in rec.items), rec.items


def test_the_independent_reading_of_dates(tmp_path):
    from ironxl.verify.sources import date_order, to_date
    assert date_order(["14/11/2026", "05/08/2026", "2026-10-02"]) == "dmy" and date_order(["11/14/2026"]) == "mdy"
    assert date_order(["13/01/2026", "01/13/2026"]) is False and date_order(["01/02/2026", "1 Nov 2026"]) is None
    when = dt.datetime(2026, 11, 1)
    assert {to_date(v)[0] for v in ("2026-11-01", "1 Nov 2026", "01-Nov-2026", "1 November 2026", "Nov 1, 2026",
                                     "November 1 2026", dt.date(2026, 11, 1))} == {when}
    assert to_date("01/11/2026", "dmy")[0] == when == to_date("11/01/2026", "mdy")[0]
    assert to_date("2026-11-01T13:30:00")[0] == dt.datetime(2026, 11, 1, 13, 30)
    for bad, order in (("01/11/2026", None), ("01/11/26", "dmy"), ("31/02/2026", "dmy"), ("1 Nov 26", None),
                       ("45231", None), (45231, None)):
        assert to_date(bad, order) == (None, False), bad
    assert to_date("") == (None, True)


def test_the_period_grammar_of_rule_g():
    from ironxl.infer.periods import parse_period, period_tokens, unread
    for texts, want in ((("2026", "FY2026", "FY26", "FY'26", "CY2026"), (2026, "Y", None)),
                        (("Q1 2026", "2026-Q1", "2026Q1", "Q1-26", "Q1'26", "Q1_2026", "Q1 FY26", "Q1 FY2026", "FY26 Q1",
                          "FY2026 Q1"), (2026, "Q", 1)),
                        (("Dec 2026", "December 2026", "Dec2026", "Dec-26", "Dec'26", "Dec_2026", "DEC 2026", "2026-12", "2026_12", "2026.12", "202612", "12/2026", "12-2026", "12_2026",
                          "2026/12"), (2026, "M", 12))):
        assert [parse_period(t) for t in texts] == [want] * len(texts), texts
    assert parse_period("Sept 2026") == (2026, "M", 9)
    for t in ("31 Dec 2026", "2026-13", "13/2026", "H1 2026", "Dec 26", "2026-12-31"):
        assert parse_period(t) is None, t
    assert period_tokens("tb_20260331.csv") == [] and period_tokens("TB 2026.03.csv") == [(3, 10, 2026, "M", 3)]
    assert period_tokens("Balance sheet as at 31 December 2025") == []         # a full date is a date token
    for t in ("2025-26", "2025/26", "FY2025/26", "2025 - 2026"):                # a split year: its end year
        assert parse_period(t) == (2026, "Y", None) and len(period_tokens(t)) == 1, t
    assert parse_period("2011-12") == (2012, "Y", None) and parse_period("2025-27") is None
    assert period_tokens("Budget 2025-26 Q4") == [(7, 14, 2026, "Y", None)] and unread("Budget 2025-26 Q4") == "Q4"
    assert [parse_period(t) for t in ("FY 2026", "FY 26", "Q1/2026", "Dec. 2026", "1/2026", "01/2026", "01-2026",
                                      "01.2026", "2026.01")] == [(2026, "Y", None)] * 2 + [(2026, "Q", 1)] + [
        (2026, "M", 12)] + [(2026, "M", 1)] * 5
    for t in ("2026-1", "2026_1", "2026.1", "1-2026", "13/2026", "2026-13"):   # a year joined to no token: unread
        assert parse_period(t) is None and period_tokens(t) == [] and unread(f"Version {t}") == t, t
    assert period_tokens("GL 2025-12 and FY2024") == [(3, 10, 2025, "M", 12), (15, 21, 2024, "Y", None)]


@pytest.mark.parametrize("title,period", [("Balances Week 52 2025", "Jan 2026"), ("Balance sheet P12 2025", "Jan 2026"),
                                          ("Bilanz Dezember 2025", "2026"), ("Half-year report H2 2025", "Q1 2026"),
                                          ("Sales Q4 2025-26", "Q1 2027"), ("Sales Jan-Mar 2025", "Q1 2026")])
def test_a_label_with_a_sub_year_marker_no_rule_reads_is_never_rolled(tmp_path, title, period):
    p, vals = _book(tmp_path, _rows(title, ["Account", "Amount"], [["Rent", 1]]), [["account", "amount"], ["Rent", 5]],
                    period=period)
    assert "A1" not in vals and p.status == "review" and any(
        e.id == "relabel-Sheet!A1" and "sub-year marker" in e.message for e in p.exceptions), (
        vals, [e.message for e in p.exceptions])


def test_a_footer_naming_the_period_is_a_period_label_cell(tmp_path):
    rows = _rows("Sales FY2025", ["Account", "Amount"], [["Rent", 1], ["Travel", 2]]) + [
        [], ["Reviewed for the Dec 2025 close"], ["Policy adopted 2019"]]
    p, vals = _book(tmp_path, rows, [["account", "amount"], ["Rent", 5], ["Travel", 6]], period="Jan 2026")
    from ironxl.ir.bundle import load_bundle
    cells = load_bundle(tmp_path / "w.ixl").blueprint.period.cells
    assert vals["A8"] == "Reviewed for the Jan 2026 close" and "A9" not in vals, vals
    assert "Sheet!A8" in cells and "Sheet!A9" not in cells, cells


def test_any_typed_date_of_the_reference_year_outside_regions_is_kept_for_review(tmp_path):
    def run(day):           # a 'Period end' date no label names, on a sheet with no period label
        wb = Workbook()
        for r in [["Loan schedule FY2025"], [], ["Supplier", "Amount"], ["Aviva", 100], ["Sage", 50],
                  ["Total", "=SUM(B4:B5)"]]:
            wb.active.append(r)
        notes = wb.create_sheet("Notes")
        notes.append(["Period end", day])
        notes["B1"].number_format = "dd/mm/yyyy"
        wb.save(tmp_path / "w.xlsx")
        ironxl.learn(tmp_path / "w.xlsx", out=tmp_path / "w.ixl")
        return ironxl.plan(tmp_path / "w.ixl", [G.write_csv(tmp_path / "p.csv", ["Supplier", "Amount"],
                                                              [["Aviva", 110], ["Sage", 55]])], period="2026")
    p = run(dt.date(2025, 6, 30))
    e = next((e for e in p.exceptions if e.id == "kept-Notes!B1"), None)
    assert p.status == "review" and e is not None and e.proposal["options"] == {
        "Notes!B1": ["assumption", "period_date"]} and not any(o.get("sheet") == "Notes" for o in p.operations), [
        x.message for x in p.exceptions]
    assert not any(e.id == "kept-Notes!B1" for e in run(dt.date(2024, 6, 30)).exceptions)   # another year's
