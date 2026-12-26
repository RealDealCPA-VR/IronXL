"""The planner and the verifier implement each shared rule independently (docs/architecture.md). These tests
feed one corpus through both sides' entry points and require the same reading, so the two sides cannot drift apart:
a string one side reads as a period and the other does not is either a false failure or a check that never runs."""
import pytest

from ironxl.infer import periods as P
from ironxl.mapping.normalize import norm_key
from ironxl.mapping.readers import name_readers as producing_readers
from ironxl.verify import sources as S
from ironxl.verify.reconcile import name_readers as verifying_readers

WHOLE = ["2026", "FY2026", "FY26", "FY'26", "CY2026", "FY 2026", "FY 26", "Q1 2026", "2026-Q1", "2026Q1", "Q1-26",
         "Q1'26", "Q1_2026", "Q1/2026", "q1 2026", "Q1 FY26", "Q1 FY2026", "FY26 Q1", "FY2026 Q1", "Dec 2026",
         "December 2026", "Dec2026", "Dec-26", "Dec'26", "Dec_2026", "dec 2026", "Dec. 2026", "Sept 2026", "2026-12",
         "2026_12", "2026.12", "202612", "12/2026", "1/2026", "01/2026", "12-2026", "12_2026", "2026/12", "2011-12",
         "2025-26", "2025/26", "FY2025/26", "2025-27", "20261231", "13/2026", "2026-13", "1899-12", "Q5 2026", "26",
         "Q1", "Dec", "2026-1", "2026_1", "2026.1", "2011.12", "2011_12", "2011/12", "H1 2026", "Week 52 2025", "P12 2025", "Dec 2026 - Feb 2027"]

LABELS = ["Balances Dec 2025", "Sales commission Q4 2025", "Bilanz Dezember 2025", "Half-year report H2 2025",
          "Balance sheet P12 2025", "Balances Week 52 2025", "Balances 2025/12", "Q4 2025-26", "2025-26 Q4",
          "FY2025/26 Q1", "Dec 2025/26", "Jan-Mar 2026", "as at 31 December 2025", "tb_202603", "tb_03_2026",
          "TB 2026.03", "tb_20260331", "Notes to the Dec 2025 balances", "Loan 2018 facility", "Budget FY2025",
          "Jul 2024 - Jun 2025", "YTD Mar 2026", "Reviewed for the Dec 2025 close", "Profit for 2025",
          "Compared with Q3 2025", "Mars 2026", "Mai 2026", "Q1 FY26 pack", "Version 2026-1", "Budget 2025-26",
          "Q1/2026 forecast", "FY 26 budget", "Dec. 2025 accruals"]

KEYS = ["6000.1", "6000.01", "2025.01", "2025-01", "2026.1", "1999.12", "Jan 2026", "Jan", "2025/01", "Rent", "1-2026",
        "2026/1", "2026-1-15", "1.2026", "01/2025", "1/2025", "2026-01-15", "202601", "2026/01/15",
        "15/01/2026", "01/15/2026", "2026.01.15", "2026_01", "2011-12", "2025-26",
        "2000-01", "202503", "2026-01/15", "202613", "2011.12", "2011_12", "2011/12"]


def _tokens(fn, text):
    return [(y, k, i) for _s, _e, y, k, i in fn(text) if k != "D"]      # 'D': a full date, read by rule E apart


@pytest.mark.parametrize("text", WHOLE)
def test_a_period_given_whole_is_read_the_same_on_both_sides(text):
    assert P.parse_period(text) == S.as_period(text)
    assert _tokens(P.period_tokens, text) == _tokens(S.period_tokens, text)


@pytest.mark.parametrize("text", LABELS)
def test_a_label_or_file_name_names_the_same_periods_on_both_sides(text):
    assert _tokens(P.period_tokens, text) == _tokens(S.period_tokens, text)
    assert bool(P.unread(text)) == bool(S.unread_marks(text))


@pytest.mark.parametrize("key", KEYS)
def test_a_key_is_a_month_on_both_sides_or_on_neither(key):
    assert str(norm_key(key)).startswith("month:") == str(S.key_text(key)).startswith("month:")


READERS = ['=SUMIFS(B2:B9,A2:A9,"Sales")', '=SUMIF(A2:A9,"Rent",B2:B9)', '=COUNTIFS(A:A,"x",C:C,">5")',
           '=VLOOKUP("Rent",A2:C9,2,0)', '=HLOOKUP("Q1",A1:F3,2,0)', '=INDEX(B2:B9,MATCH("Rent",A2:A9,0))',
           '=XLOOKUP(S!A1,A2:A9,B2:B9)', '=XMATCH("Rent",A2:A9)', '=LOOKUP("Rent",A2:A9,B2:B9)',
           '=SUMPRODUCT((A2:A9="Sales")*B2:B9)', '=SUMPRODUCT(--(A2:A9=S!A2),B2:B9)', '=SUM(IF(A2:A9<>"x",B2:B9))',
           '=DSUM(A1:C9,"Amount",E1:E2)', '=GETPIVOTDATA("Amount",A3,"Region","North")',
           '=SUMIFS(B2:B9,A2:A9,"S*")', '=SUMIFS(B2:B9,A2:A9,"<>x")', '=SUMIFS(B2:B9,A2:A9,S!A1)',
           '=SUMIFS(B2:B9,A2:A9,D1&"")', '=COUNTIF(A2:A9,"=Rent")', '=A2="Sales"', '=SUM(B2:B9)',
           '=FILTER(B2:B9,A2:A9="Sales")', '=SUMIFS(Sheet2!B:B,Sheet2!A:A,"Rent")',
           "=SUMIFS('My Sheet'!B2:B9,'My Sheet'!A2:A9,\"Rent\")"]
_TEXT = {("S", 1, 1): "Harbor Co", ("S", 2, 1): "Pine"}


def _reads(fn, formula):
    return sorted((box, None if names is None else tuple(sorted(names)))
                  for box, names in fn(formula, "S", 20, 5, {}, lambda s, r, c: _TEXT.get((s, r, c))))


@pytest.mark.parametrize("formula", READERS)
def test_a_formula_reads_the_same_ranges_by_the_same_names_on_both_sides(formula):
    assert _reads(producing_readers, formula) == _reads(verifying_readers, formula)
