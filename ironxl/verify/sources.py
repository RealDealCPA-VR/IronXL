"""Independent source re-reader for verification.

Deliberately separate from ``ironxl.adapters.data`` and ``ironxl.mapping.normalize``: the verifier re-reads
every input file itself, checks its hash against the plan, and parses values with its own (documented,
equivalent) rules. A parsing bug in the planner path therefore shows up as a reconciliation mismatch
instead of being silently agreed with.
"""
from __future__ import annotations

import csv
import datetime as dt
import functools
import io
import json
import re
import unicodedata
from decimal import Decimal
from pathlib import Path

from ..adapters.package import sha256_file as file_sha256

_SYMBOLS = {"us$": "USD", "$": "USD", "a$": "AUD", "c$": "CAD", "nz$": "NZD", "hk$": "HKD", "s$": "SGD", "r$": "BRL",
            "mx$": "MXN", "€": "EUR", "£": "GBP", "¥": "JPY"}
_CODES = ("usd", "eur", "gbp", "jpy", "cad", "aud", "chf", "inr", "mxn")
# a currency written on a value or header: symbols anywhere ('<letters>$' is never a bare, USD '$': 'A$' is AUD,
# an unknown 'Z$' stays 'Z$'), codes only standing alone ('_' separates)
_MARK = re.compile(r"(?<![a-z])(?:" + "|".join(_CODES) + r")(?![a-z])|(?<![a-z])(?:[a-z]{1,3}\$|[$€£¥])", re.I)
_PERIOD = re.compile(r"(?:(?:fy|cy|q[1-4]|h[12]|w(?:ee)?k? ?\d{1,2}) ?)+(?:19|20)\d\d|(?:19|20)\d\d (?:q[1-4]|h[12])"
                     r"|(?:(?:q[1-4]|h[12]) ?)?(?:fy|cy) ?\d\d")
_GROUPS = re.compile(r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?")              # the only accepted use of ','
_DOTS = re.compile(r"[+-]?\d{1,3}(?:\.\d{3})+")      # '1.100': ambiguous unless the column shows '.' is decimal
_COMMAS = re.compile(r"[+-]?\d{1,3}(?:,\d{3})+")     # '1,100': ambiguous where ',' is the decimal mark
_EU = re.compile(r"\d{1,3}(?:\.\d{3})+(?:,\d+)?|\d+(?:,\d+)?")     # a column of decimal commas: every value so,
_EU_SURE = re.compile(r"\d{1,3}(?:\.\d{3})+,\d+")                     # one at least written '545.210,75'
_BLANKS = ("", "null", "none", "n/a", "na", "-", "\u2014")
_YEAR = re.compile(r"(?:19|20)\d\d")
EXCEL_MAX = Decimal("9.99999999999999E+307")
_MONTHS = ("january", "february", "march", "april", "may", "june", "july", "august", "september", "october",
           "november", "december")


class Records(list):
    """[(line, record)] of one table; ``decimal_comma``: read from a ';'-delimited file; ``stated``: what the source
    says of all its values outside the columns (file name, title lines, JSON metadata), for their scale and
    currency."""
    decimal_comma = False
    stated = ""


def _records(recs, stated) -> Records:
    out = Records(recs)
    out.stated = " | ".join(str(x) for x in stated if str(x or "").strip())
    return out


def read_source(path: str | Path) -> dict[str, list[tuple[int, dict]]]:
    """table name -> [(line, record)]. Names follow the documented convention: CSV/TSV -> file stem,
    JSON list -> stem, JSON {'tables': {...}} -> each key, XLSX -> 'stem:Sheet'."""
    p = Path(path)
    raw = p.read_bytes()
    ext = p.suffix.lower()
    if ext in (".csv", ".tsv", ".txt"):
        try:        # a UTF-16 BOM: UTF-16; else UTF-8; else Windows-1252, whose undefined bytes are refused
            text = raw.decode("utf-16" if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else "utf-8-sig")
        except UnicodeDecodeError:
            if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
                raise
            text = raw.decode("cp1252")
        try:
            delim = "\t" if ext == ".tsv" else csv.Sniffer().sniff(text[:4096], delimiters=",;\t|").delimiter
        except csv.Error:
            delim = ","
        rows = list(csv.reader(io.StringIO(text), delimiter=delim))
        h = _csv_header(rows)
        header = _names(rows[h]) if rows else []
        out = _records([(i, {c: (r[j] if j < len(r) and r[j].strip() != "" else None) for j, c in enumerate(header)})
                        for i, r in enumerate(rows[h + 1:], start=h + 2) if any(c.strip() for c in r)],
                       [p.stem] + [c for r in rows[:h] for c in r])
        out.decimal_comma = delim == ";"
        return {p.stem: out}
    if ext == ".json":
        data = json.loads(raw.decode("utf-8-sig"))
        if isinstance(data, list):
            return {p.stem: _records([(i, r if isinstance(r, dict) else {}) for i, r in enumerate(data, start=1)],
                                     [p.stem])}
        meta = [p.stem] + [f"({v})" for k, v in data.items() if re.search(r"unit|scale|currenc|ccy", k, re.I) and
                           isinstance(v, (str, int))]        # {"units": "thousands", "currency": "EUR"}
        return {name: _records([(i, r if isinstance(r, dict) else {}) for i, r in enumerate(recs, start=1)], meta)
                for name, recs in data["tables"].items()}
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True, read_only=True)
        out = {}
        for ws in wb.worksheets:
            ws.reset_dimensions()
            rows = list(ws.iter_rows(values_only=True))
            start = next((i for i, r in enumerate(rows) if any(v not in (None, "") for v in r)), None)
            if start is None:
                continue
            start = _header_at(rows, start)
            header = _names(rows[start])
            out[f"{p.stem}:{ws.title}"] = _records(
                [(i, {c: (r[j] if j < len(r) else None) for j, c in enumerate(header)})
                 for i, r in enumerate(rows[start + 1:], start=start + 2) if any(v not in (None, "") for v in r)],
                [p.stem] + [v for r in rows[:start] for v in r])
        wb.close()
        return out
    raise ValueError(f"unsupported source {p.name}")


def _csv_header(rows) -> int:
    """Title lines ('ACME LTD', 'Trial balance as at 31/12/2026': one filled cell at most) above the header are
    skipped: the header is the first row of two or more names, none a number (a year may be), no row below wider."""
    def filled(r):
        return [v.strip() for v in r if v.strip()]
    h = next((i for i, r in enumerate(rows) if len(filled(r)) > 1), 0)
    ok = h and any(filled(r) for r in rows[:h]) and all(len(r) <= len(rows[h]) for r in rows[h + 1:] if filled(r))
    return h if ok and all(_YEAR.fullmatch(v) or to_decimal(v)[0] is None for v in filled(rows[h])) else 0


def _header_at(rows, start: int) -> int:
    """Skip titles (rows holding only a text in column A) when a row of two or more names follows them."""
    def title(r):
        return bool(r) and isinstance(r[0], str) and all(v in (None, "") for v in r[1:])
    i = start
    while i < len(rows) and (title(rows[i]) or all(v in (None, "") for v in rows[i])):
        i += 1
    names = [v for v in rows[i] if v not in (None, "")] if i < len(rows) and title(rows[start]) else []
    return i if len(names) > 1 and all(isinstance(v, str) for v in names) else start


def _marks(text) -> set[str]:
    return {_SYMBOLS.get(m.lower(), m.upper()) for m in _MARK.findall(str(text))}


def _names(header) -> list[str]:
    return [f"col{j + 1}" if v is None or str(v).strip() == "" else str(v).strip() for j, v in enumerate(header)]


_PCT_WORD = re.compile(r"%|(?<![a-z])(?:per ?cent|pct)(?![a-z])", re.I)


def points(f) -> bool:
    """A field of percentage points: headed '%' (or 'percent', 'pct') or showing a literal '%' ('0.00"%"', '0.00\\%'),
    but not %-formatted ('Rate (%)' holding 7.5)."""
    return f.unit != "percent" and bool(_PCT_WORD.search(f.header or "") or "%" in (f.number_format or ""))


def said_percent(header, values) -> bool:
    """A source column headed '%' (or 'percent', 'pct') whose values carry no '%' of their own."""
    return bool(_PCT_WORD.search(str(header or ""))) and not any("%" in str(v) for v in values if v is not None)


def column_rules(region_cur: str | None, values, semicolon: bool = False, percent: bool = False,
                 pts: bool = False, header=None, by_value: bool = False) -> tuple:
    """(currency, mark, pts, each) for ``to_decimal`` over one source column. ``each``: a column mixing '12%' with
    bare numbers, read ``by_value``: '12%' as usual, a bare 0 as 0, any other bare value invalid on
    its own record (0.4: 40% or 0.4%?). Currency: the region's, else the one marked
    on the column's values (None if unmarked); False (no value is readable) if the values mix currencies, mix '12%'
    with bare numbers, are dates as often as not (fewer: the dates alone are invalid), give a ``percent`` field
    bare numbers above 1 (unless the column ``header`` says '%': then all above 1 are percentage points, pts
    'hundredths'; any at most 1, unreadable), or give a field of percentage points (``pts``) only bare fractions
    (0.075: 7.5 points, or 0.075?). Mark: 'eu' for a column of decimal commas ('545.210,75'); ',' for a
    ';'-delimited file or a decimal comma ('1,5'); '.' if a value shows a decimal point ('950.5') or ','
    thousands; else None."""
    vals = [v.strip() if isinstance(v, str) else v for v in values if v not in (None, "")]
    strs = [v for v in vals if isinstance(v, str)]
    marked = {c for v in strs for c in _marks(v)}
    pct = [isinstance(v, str) and "%" in v for v in vals]
    big = [abs(to_decimal(v)[0] or 0) > 1 for v in vals]
    said = percent and said_percent(header, vals)
    if said and vals and all(big):
        pts = "hundredths"
    dated = sum(map(is_date, vals))
    each = any(pct) and not all(pct)
    unclear = len(marked) > 1 or (each and not by_value) or (dated and 2 * dated >= len(vals)) or \
        (percent and not any(pct) and (not all(big) if said else any(big))) or \
        (pts is True and vals and not any(pct) and not any(big))
    bodies = [_body(v) for v in strs if v.lower() not in _BLANKS]
    if bodies and all(_EU.fullmatch(b) for b in bodies) and any(_EU_SURE.fullmatch(b) for b in bodies):
        mark = "eu"
    elif semicolon or any(re.search(r"\d,\d", v) and not to_decimal(v)[1] for v in strs):
        mark = ","
    else:
        mark = "." if any(to_decimal(v)[1] and (_COMMAS.search(v) or re.search(r"\d\.(\d{1,2}|\d{4,})(?!\d)", v))
                          for v in strs) else None
    return (False if unclear else region_cur or next(iter(marked), None)), mark, pts, each


_DATE = re.compile(r"\d{4}-\d{1,2}-\d{1,2}(?:[ t][\d:.]+)?|\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}|\d{1,2}[ -][a-z]{3,9}[ -]\d{2,4}",
                   re.I)


def is_date(v) -> bool:
    """A date written as one: a date object, '2026-01-31', '31/01/2026', '31-Jan-2026'."""
    return isinstance(v, (dt.date, dt.datetime)) or isinstance(v, str) and bool(_DATE.fullmatch(v.strip()))


def _body(s: str) -> str:
    """The digits of a text value: no currency, brackets, trailing minus or sign."""
    s = _MARK.sub("", s).strip()
    s = s[1:-1].strip() if s.startswith("(") and s.endswith(")") else s
    return (s[:-1] if s.endswith("-") else s).strip().lstrip("+-").strip()


def to_decimal(raw, currency=None, mark: str | None = ".", pts: bool | str = False,
               each: bool = False) -> tuple[Decimal | None, bool]:
    """(value, ok). None/blank -> (None, True). Invalid -> (None, False): unparseable; ',' other than in
    thousands groups of three ('1,5', '1.234,56', '1 234'); '1.100' unless ``mark`` is '.'; '1,100' if it is ',';
    beyond Excel's range or (unless a float) its 15 significant digits; or marked with a currency other than
    ``currency`` (see ``column_rules``; False: no value of the column is valid). ``mark`` 'eu': a column of
    decimal commas ('545.210,75'), where any other writing is invalid. ``pts`` 'hundredths': read 80 as 0.8.
    ``each``: a bare value other than 0 is invalid (its column mixes it with '12%')."""
    if raw is None or isinstance(raw, float) and raw != raw:
        return None, True
    if isinstance(raw, bool) or currency is False and str(raw).strip().lower() not in _BLANKS:
        return None, False
    if isinstance(raw, (int, float)):
        v = Decimal(repr(raw)) if isinstance(raw, float) else Decimal(raw)
    else:
        s = str(raw).strip()
        if s.lower() in _BLANKS:
            return None, True
        marks = _marks(s)
        if len(marks) > 1 or (marks and currency and marks != {currency}):
            return None, False
        s = _MARK.sub("", s).strip()
        neg = s.startswith("(") and s.endswith(")")
        s = s[1:-1].strip() if neg else s
        if neg and not re.match(r"[\d.]", s):           # '(-5)': which sign?
            return None, False
        if not neg and re.fullmatch(r"[\d.,]+-", s):
            neg, s = True, s[:-1]
        pct = s.endswith("%")
        if pct:
            s = s[:-1].strip()
        if mark == "eu":
            if not _EU.fullmatch(s.lstrip("+-")):
                return None, False
            s = s.replace(".", "").replace(",", ".")
        elif (mark != "." and _DOTS.fullmatch(s)) or (mark == "," and _COMMAS.fullmatch(s)) or \
                ("," in s and not _GROUPS.fullmatch(s)):
            return None, False
        if not re.fullmatch(r"[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?", s.replace(",", ""), re.A | re.I):  # ASCII only
            return None, False
        v = Decimal(s.replace(",", ""))
        v = (-v if neg else v) / (100 if pct and not pts else 1)      # '7.5%' is 7.5 percentage points
    v = v / 100 if pts == "hundredths" else v        # a column headed '%' holding 80 for 80%
    if each and v and "%" not in str(raw):
        return None, False
    if not v.is_finite() or abs(v) > EXCEL_MAX or not isinstance(raw, float) and len(v.normalize().as_tuple()
                                                                                    .digits) > 15:
        return None, False
    return v, True


def region_currency(reg) -> str | None:
    """The currency of a region: its fields' number formats, else the one its title names."""
    units = [f.unit for f in reg.fields if f.unit not in (None, "number", "percent", "date")]
    if units:
        return units[-1]
    named = _marks(reg.title or "")
    return named.pop() if len(named) == 1 else None


def month_axis_start(reg) -> int:
    """First month of a fiscal month axis: consecutive ascending months wrapping from December to January
    (Jul..Jun -> 7). Any other axis (Apr..Dec, Dec..Jan) is a calendar one: 1."""
    ks = [key_text(r.key) for r in reg.rows] if reg.semantic.get("axis") == "month" else []
    ms = [int(k[-2:]) for k in ks if k and k.startswith("month:")]
    s = ms[0] if ms else 1
    return s if s > 1 and len(ms) > 13 - s and ms == [(s - 1 + i) % 12 + 1 for i in range(len(ms))] else 1


_YEARS = re.compile(r"(?<!\d)((?:19|20)\d\d)(?:\s*[-/_–—]\s*((?:19|20)?\d\d))?(?!\d)")
_SHORT = re.compile(r"(?<![a-z])(?:(?:fy|cy)[\s_]?'?|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[-'_])"
                    r"(\d\d)(?![\d,/:])", re.I)
_STAMP = re.compile(r"(?<!\d)(?:19|20)\d\d([-_.]?)(?:0[1-9]|1[0-2])\1(?:[0-2]\d|3[01])(?!\d)")


def years_named(text, file: bool = False) -> list[str]:
    """The years a file name (``file``) or a column label is for, read here and not with the planner's rules: a
    split year ('2025-26', 'FY2025/26', '2025_26') is its END year; a two-digit year counts only after FY/CY or a
    month and -, ' or _ ('FY25', 'Jan-25'); in a file name a date stamp ('2027-01-05') is not a year."""
    t, out = str(text or ""), set()
    if file:
        t = _STAMP.sub(" ", t.split("@FY")[0])
    for m in _YEARS.finditer(t):
        split = m[2] and int(m[2]) % 100 == (int(m[1]) + 1) % 100
        out |= {str(int(m[1]) + 1)} if split else {m[1]} | ({m[2]} if m[2] and len(m[2]) == 4 else set())
    return sorted(out | {"20" + m[1] for m in _SHORT.finditer(t)})


_MON3 = "|".join(f"{m[:3]}(?:{m[3:]})?" for m in _MONTHS).replace("sep(?:tember)?", "sep(?:t(?:ember)?)?")
# a quarter or a month with its year, read here and not with the planner's rules: 'Q1 2026', '2026-Q1', 'q1_26',
# 'Dec 2026', 'December-26', 'dec2026', '2026-12', '12/2026'; not a month with a day ('31 Dec 2025', '2025-12-31')
_SUB = re.compile(r"(?<![a-z0-9])(?:q([1-4])[\s_\-/]*((?:19|20)\d\d|\d\d)|((?:19|20)\d\d)[\s_\-/]*q([1-4])|"
                  rf"(?<!\d[\s_\-/.])({_MON3})[\s_\-'/.,]*((?:19|20)\d\d|\d\d)(?![,\s]*\d)|"
                  r"(?<!\d[\s_\-/.])((?:19|20)\d\d)[-_](0?[1-9]|1[0-2])(?![-/._]?\d)|"
                  r"(?<!\d[\s_\-/.])(0?[1-9]|1[0-2])/((?:19|20)\d\d))(?![a-z0-9])", re.I)


def sub_periods(text) -> set[tuple[int, str, int]]:
    """The quarters and months a name or label names: {(year, 'quarter' | 'month', index)}."""
    out = set()
    for m in _SUB.finditer(str(text or "")):
        y = lambda g: int(g) if len(g) == 4 else 2000 + int(g)       # noqa: E731
        if m[1] or m[4]:
            out.add((y(m[2] or m[3]), "quarter", int(m[1] or m[4])))
        elif m[5]:
            out.add((y(m[6]), "month", [x[:3] for x in _MONTHS].index(m[5][:3].lower()) + 1))
        elif m[7] and int(m[8]) % 100 != (int(m[7]) + 1) % 100 or m[9]:      # '2025-26' is a split year
            out.add((int(m[7] or m[10]), "month", int(m[8] or m[9])))
    return out


def as_period(text) -> tuple[int, str, int] | None:
    """A whole period ('2026', 'FY2026', 'FY26', 'Q1 2026', 'Dec 2026', '2026-12'): (year, kind, index), else
    None."""
    t = str(text or "").strip()
    if m := re.fullmatch(r"(?:fy\s?)?((?:19|20)\d\d)|fy\s?(\d\d)", t, re.I):
        return int(m[1] or "20" + m[2]), "year", 0
    found = [m for m in _SUB.finditer(t)]
    return next(iter(sub_periods(t))) if len(found) == 1 and found[0].group(0) == t else None


def other_period(given, subs) -> bool:
    """Whether the quarters and months a name gives (``subs``) say another period than ``given``, at its
    granularity: for a quarter, another quarter, or months none of which fall in it; for a month, another month,
    or quarters none of which hold it."""
    qs = {(y, i) for y, k, i in subs if k == "quarter"}
    ms = {(y, i) for y, k, i in subs if k == "month"}
    y, kind, i = given
    if kind == "quarter":
        return bool(qs and (y, i) not in qs or ms and not any(my == y and (mi - 1) // 3 + 1 == i for my, mi in ms))
    if kind == "month":
        return bool(ms and (y, i) not in ms or qs and (y, (i - 1) // 3 + 1) not in qs)
    return False


# rule D, read here independently: a date is a date value; ISO 'YYYY-MM-DD' (a time after 'T' or a space); a day,
# month name and year ('1 Nov 2026', '01-Nov-2026', '1 November 2026', 'Nov 1, 2026', 'November 1 2026'); or a
# numeric day and month, in the table's order, with '/', '-' or '.' and a year of 4 digits
_ISO_WHEN = re.compile(r"(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,6}))?)?)?")
_NAMED_WHEN = re.compile(rf"(\d{{1,2}})[ \-]({_MON3})[ \-]+(\d+)|({_MON3}) (\d{{1,2}}),? (\d+)", re.I)
_NUM_WHEN = re.compile(r"(\d{1,2})([/.\-])(\d{1,2})\2(\d+)")


def date_order(values) -> str | bool | None:
    """The day/month order of a table's numeric dates (all its values): 'dmy' if a first part is above 12, 'mdy'
    if a second is; False if both (none can be read); None if nothing tells."""
    parts = [(int(m[1]), int(m[3])) for v in values if isinstance(v, str) and (m := _NUM_WHEN.fullmatch(v.strip()))
             and len(m[4]) == 4]
    dmy, mdy = any(a > 12 for a, _b in parts), any(b > 12 for _a, b in parts)
    return False if dmy and mdy else "dmy" if dmy else "mdy" if mdy else None


def to_date(raw, order=None) -> tuple[dt.datetime | None, bool]:
    """(the calendar date and time, ok): None/blank -> (None, True); a value no date, a 2-digit year, a day that
    does not exist (31/02), or a numeric date of no known ``order`` -> (None, False)."""
    if raw is None or isinstance(raw, str) and raw.strip().lower() in _BLANKS:
        return None, True
    if isinstance(raw, dt.datetime):
        return raw, True
    if isinstance(raw, dt.date):
        return dt.datetime(raw.year, raw.month, raw.day), True
    t = str(raw).strip() if isinstance(raw, str) else ""
    try:
        if m := _ISO_WHEN.fullmatch(t):
            return dt.datetime(*(int(g) for g in m.groups()[:6] if g is not None),
                               int((m[7] or "0").ljust(6, "0"))), True
        if m := _NAMED_WHEN.fullmatch(t):
            d, mon, y = (m[1], m[2], m[3]) if m[1] else (m[5], m[4], m[6])
            if len(y) == 4:
                return dt.datetime(int(y), [x[:3] for x in _MONTHS].index(mon[:3].lower()) + 1, int(d)), True
        if (m := _NUM_WHEN.fullmatch(t)) and len(m[4]) == 4 and order in ("dmy", "mdy"):
            d, mon = (m[1], m[3]) if order == "dmy" else (m[3], m[1])
            return dt.datetime(int(m[4]), int(mon), int(d)), True
    except ValueError:
        pass
    return None, False


def same_when(a, b) -> bool:
    """Two cell values naming the same calendar date and time (a date value, or ISO text as the blueprint keeps
    it), when either is a date."""
    wa, wb = (to_date(v)[0] if isinstance(v, (dt.date, str)) else None for v in (a, b))
    return wa is not None and wa == wb


def period_text(p) -> str:
    return str(p[0]) if p[1] == "year" else f"Q{p[2]} {p[0]}" if p[1] == "quarter" else \
        f"{_MONTHS[p[2] - 1][:3].title()} {p[0]}"


_KIN = ({"amount", "amt", "balance", "value", "total", "sum", "net"}, {"type", "category", "class", "group", "kind"},
        {"account", "acct", "name", "description", "item", "line", "line item", "gl account", "account name"},
        {"revenue", "sale", "income", "rev"}, {"expense", "cost", "spend", "opex"}, {"month", "period", "date", "mo"})
_NOISE = re.compile(r"(?:fy|cy|q[1-4]|h[12])?(?:19|20)?\d\d|fy|cy|" + "|".join(_CODES) +
                    r"|thousands?|millions?|billions?|000s?|k|m|mn|bn|in|of|the")


_YEAR_VALUE = re.compile(r"(?:fy|cy)? ?'?(?:19|20)\d\d(?:[-/_](?:19|20)?\d\d)?", re.I)


def period_columns(recs) -> dict[str, list[str]]:
    """Columns whose every value is a year ('2026', 'FY2026', '2025-26'): column -> the years they name."""
    out = {}
    for c in {c for _l, r in recs for c in r}:
        vals = [str(r.get(c)).strip() for _l, r in recs if str(r.get(c) or "").strip()]
        if vals and all(_YEAR_VALUE.fullmatch(v) for v in vals):
            out[c] = sorted({y for v in vals for y in years_named(v)})
    return out


def source_years(names, recs) -> list[str]:
    """The periods a re-read source says it is for: years in its file or table name, in its year columns and in
    its headers ('Actual 2026'); none if it says nothing."""
    return sorted({y for n in names for y in years_named(n, file=True)} | {
        y for ys in period_columns(recs).values() for y in ys} | {
        y for c in {c for _l, r in recs for c in r} for y in years_named(c)})


def same_header(a, b, kin: bool = True) -> bool:
    """Whether two headers name the same thing, read here and not with the matcher's rules: equal words once case,
    accents, punctuation, plurals, years, period marks, currency and scale are left out, or (``kin``) words of one
    kind ('Amount' / 'Balance'). Headers with no words left (a bare 'FY2025') say nothing against each other."""
    def words(t):
        t = unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode().casefold()
        return " ".join(re.sub(r"ies$", "y", w) if w.endswith("ies") else w[:-1] if len(w) > 3 and w.endswith("s")
                        and not w.endswith("ss") else w for w in re.findall(r"[a-z0-9]+", t) if not _NOISE.fullmatch(w))
    wa, wb = words(a), words(b)
    return wa == wb or kin and any(wa in k and wb in k for k in _KIN)


def key_text(v, year: str | None = None, start: int = 1) -> str | None:
    # cached for text only: equal values of other types (Decimal('1.10') == Decimal('1.1')) read differently
    return (_key_text if type(v) is str else _key_text.__wrapped__)(v, year, start)


@functools.lru_cache(maxsize=1 << 18)
def _key_text(v, year: str | None = None, start: int = 1) -> str | None:
    """Case/space/punctuation-insensitive identity text (independent of mapping.normalize). A month keeps its
    year ('month:2025-01'); only a month of ``year`` compares as a yearless 'month:01', and of the year before as
    'month:@p-01'. With a fiscal month axis starting at month ``start`` > 1, its months ``start``..12 belong to the
    next year. A period label ('q1 2025', not 'loan 2025') writes those two years as '@y' and '@p'."""
    if v is None:
        return None
    import datetime as dt
    if isinstance(v, float) and v == int(v):
        v = int(v)
    raw = str(v).strip().casefold()
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})(?:[-/.]\d{1,2})?|(\d{1,2})[-/.](\d{4})", raw)
    n = re.fullmatch(r"([a-z]+)\.?(?:[\s,.-]+(\d{4})|[-'](\d{2}))?", raw)     # 'jan-25', "jan'25": 20YY
    mo = next((i + 1 for i, name in enumerate(_MONTHS) if len(n.group(1)) >= 3 and name.startswith(n.group(1))),
              None) if n else None
    if isinstance(v, (dt.date, dt.datetime)):
        k = f"month:{v.year}-{v.month:02d}"
    elif m and 1 <= int(m.group(2) or m.group(3)) <= 12:
        k = f"month:{m.group(1) or m.group(4)}-{int(m.group(2) or m.group(3)):02d}"
    elif mo:
        y = n.group(2) or n.group(3) and "20" + n.group(3)
        k = f"month:{y}-{mo:02d}" if y else f"month:{mo:02d}"
    else:
        k = re.sub(r"\s+", " ", re.sub(r"[^\w]+", " ", raw.replace("&", " and "))).strip() or None
    if k and str(year).isdigit():
        y = int(year)
        if re.fullmatch(r"month:\d{4}-\d\d", k):
            mo = int(k[-2:])
            fy = int(k[6:10]) + (1 < start <= mo)
            return {y: f"month:{mo:02d}", y - 1: f"month:@p-{mo:02d}"}.get(fy, k)
        if _PERIOD.fullmatch(k):        # 'q1 2025', 'q1 fy25' -> 'q1 @y', 'q1 fy@y'
            two = {f"{y % 100:02d}": "@y", f"{(y - 1) % 100:02d}": "@p"}
            k = re.sub(r"(?<![a-z])(fy ?|cy ?)(\d\d)$", lambda m: m[1] + two.get(m[2], m[2]), k)
            return re.sub(rf"(?<!\d){y}(?!\d)", "@y", re.sub(rf"(?<!\d){y - 1}(?!\d)", "@p", k))
    return k


__all__ = ["read_source", "to_decimal", "column_rules", "region_currency", "month_axis_start", "key_text",
           "file_sha256"]
