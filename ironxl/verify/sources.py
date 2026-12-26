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
                 pts: bool = False, header=None) -> tuple:
    """(currency, mark, pts, each) for ``to_decimal`` over one source column. ``each``: a column mixing '12%' with
    bare numbers, read value by value: '12%' as usual, a bare 0 as 0, any other bare value invalid on
    its own record (0.4: 40% or 0.4%?). Currency: the region's, else the one marked
    on the column's values (None if unmarked); False (no value is readable) if the values mix currencies, are
    dates as often as not (fewer: the dates alone are invalid), give a ``percent`` field bare numbers above 1 (unless the column ``header`` says '%': then all above 1 are percentage points, pts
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
    unclear = len(marked) > 1 or (dated and 2 * dated >= len(vals)) or \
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


_MON3 = "|".join(f"{m[:3]}(?:{m[3:]})?" for m in _MONTHS).replace("sep(?:tember)?", "sep(?:t(?:ember)?)?")
MONTH_NAME = r"jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|" \
    r"oct(?:ober)?|nov(?:ember)?|dec(?:ember)?"
# rule G, read here and not with the planner's rules. One pattern, its alternatives tried in this order at each
# place: a full date (rule E: day, month and year), a quarter, a month by name, a numeric month, a split year, a year
_Y4 = r"(?:19|20)\d\d"
_TOKENS = re.compile(
    rf"(?P<d1>(?<![a-z\d/.-])(?P<d1d>\d{{1,2}})(?:st|nd|rd|th)?[\s./-]*(?P<d1m>{MONTH_NAME})\.?[\s./,-]*"
    rf"(?P<d1y>{_Y4})(?!\d))"
    rf"|(?P<d2>(?<![a-z])(?P<d2m>{MONTH_NAME})\.?\s+(?P<d2d>\d{{1,2}})(?:st|nd|rd|th)?,?\s+(?P<d2y>{_Y4})(?!\d))"
    rf"|(?P<d3>(?<!\d)(?P<d3y>{_Y4})-(?P<d3m>\d{{1,2}})-(?P<d3d>\d{{1,2}})(?!\d))"
    rf"|(?P<d4>(?<![\d/.-])(?P<d4a>\d{{1,2}})(?P<d4s>[/.-])(?P<d4b>\d{{1,2}})(?P=d4s)(?P<d4y>{_Y4})(?!\d))"
    rf"|(?P<q1>(?<![a-z0-9])q(?P<q1q>[1-4])(?:[\s_\-/']*(?:fy|cy)[\s_]?'?(?P<q1f>{_Y4}|\d\d)|[\s_\-/]*(?P<q1y>{_Y4})"
    rf"|[-'_](?P<q1s>\d\d))(?!\d))"
    rf"|(?P<q2>(?<![a-z0-9])(?:(?:fy|cy)[\s_]?'?(?P<q2f>{_Y4}|\d\d)|(?P<q2y>{_Y4}))[\s_\-/]*q(?P<q2q>[1-4])"
    rf"(?![a-z0-9]))"
    rf"|(?P<m1>(?<![a-z])(?P<m1m>{MONTH_NAME})\.?(?:[\s_\-/.']*(?P<m1y>{_Y4})|[-'_](?P<m1s>\d\d))(?!\d))"
    rf"|(?P<m2>(?<![\d.])(?P<m2y>{_Y4})(?P<m2s>[-_./]?)(?P<m2m>0[1-9]|1[0-2])(?!\d))"
    rf"|(?P<m3>(?<![\d./-])(?:(?P<m3m>0[1-9]|1[0-2])[-_./]|(?P<m3n>[1-9])/)(?P<m3y>{_Y4})(?!\d))"
    rf"|(?P<nx>(?<![\d.])(?:19|20)\d\d[-_./]\d+(?!\d)|(?<![\d./-])\d+[-_./](?:19|20)\d\d(?!\d))"
    rf"|(?P<y1>(?<![a-z0-9])(?:fy|cy)[\s_]?'?(?P<y1y>{_Y4}|\d\d)(?!\d))"
    rf"|(?P<y2>(?<!\d)(?P<y2y>{_Y4})(?!\d))", re.I)
_STAMP = re.compile(r"(?<!\d)(?:19|20)\d\d(?:0[1-9]|1[0-2])(?:[0-2]\d|3[01])(?!\d)")
# a split year ('2025-26', 'FY2025/26', '2011-12'): one token of its end year, and no other token across it; two
# years not consecutive ('2025-27'), none; a year joined to a month of two digits is a month ('2026-12')
_SPLIT = re.compile(r"(?:(?<![a-z0-9])(?:fy|cy)[\s_]?'?)?(?<!\d)((?:19|20)\d\d)\s*[-/_\u2013\u2014]\s*((?:19|20)?\d\d)"
                    r"(?![-/_\u2013\u2014]?\d)", re.I)


def _splits(t: str) -> list[tuple[int, int, int | None]]:
    """The split years of ``t``: (start, end, end year), the year None for two years not consecutive."""
    out = []
    for m in _SPLIT.finditer(t):
        y, z = int(m[1]), int(m[2])
        if z % 100 == (y + 1) % 100:
            out.append((m.start(), m.end(), y + 1))
        elif len(m[2]) == 4 or z > 12:
            out.append((m.start(), m.end(), None))
    return out


def _yy(g: str) -> int:
    return int(g) if len(g) == 4 else 2000 + int(g)


def _mon(name: str) -> int:
    return [m[:3] for m in _MONTHS].index(name[:3].lower()) + 1


def _date(y, m, d) -> dt.date | None:
    try:
        return dt.date(int(y), int(m), int(d))
    except ValueError:
        return None


def period_tokens(text) -> list[tuple]:
    """Rule G: every period token of a label or a file name, in order: (start, end, year, kind, index), kind 'Y'
    (index None), 'Q' (1-4) or 'M' (1-12); and 'D' for a full date (rule E: '30 November 2025', '30th Nov 2025',
    'November 30, 2025', '2025-11-30', '30/11/2025', day first unless the numbers say otherwise), index the date.
    A split year ('2025-26', '2025/26', 'FY2025/26', '2011-12') is one 'Y' token of its END year; a two-digit year
    counts only after FY/CY, a month or a quarter ('FY26', "Dec'26", 'Q1-26'); an 8-digit stamp is no token."""
    t = str(text or "")
    splits = _splits(t)
    out = [(a, b, y, "Y", None) for a, b, y in splits if y]
    for a, b, _y in splits:
        t = t[:a] + " " * (b - a) + t[b:]
    pos = 0
    while m := _TOKENS.search(t, pos):
        g, kind = m.group, m.lastgroup
        a, b = m.span()
        if _STAMP.match(t, a) and kind in ("m2", "y2"):        # 20260331: no period
            pos = _STAMP.match(t, a).end()
            continue
        if kind in ("d1", "d2", "d3"):
            k = kind
            tok = (int(g(k + "y")), "D", _date(g(k + "y"), g(k + "m") if k == "d3" else _mon(g(k + "m")), g(k + "d")))
        elif kind == "d4":
            x, y = int(g("d4a")), int(g("d4b"))
            tok = (int(g("d4y")), "D", _date(g("d4y"), x, y) if x <= 12 < y else _date(g("d4y"), y, x))
        elif kind == "q1":
            tok = (_yy(g("q1f") or g("q1y") or g("q1s")), "Q", int(g("q1q")))
        elif kind == "q2":
            tok = (_yy(g("q2f") or g("q2y")), "Q", int(g("q2q")))
        elif kind == "m1":
            tok = (_yy(g("m1y") or g("m1s")), "M", _mon(g("m1m")))
        elif kind == "m2":
            tok = (int(g("m2y")), "M", int(g("m2m")))
        elif kind == "m3":
            tok = (int(g("m3y")), "M", int(g("m3m") or g("m3n")))
        elif kind == "nx":                      # '2026-1', '13/2026': a year joined to digits no period reads
            pos = b
            continue
        elif kind == "y1":
            tok = (_yy(g("y1y")), "Y", None)
        else:
            tok = (int(g("y2y")), "Y", None)
        if tok[1] == "D" and tok[2] is None:     # no such day: not a date; its year still is
            a = b - 4
            tok = (int(t[a:b]), "Y", None)
        out.append((a, b) + tok)
        pos = b
    return sorted(out)


def as_period(text) -> tuple[int, str, int | None] | None:
    """Rule G: a whole period ('2026', 'FY2026', 'FY26', 'Q1 2026', 'Dec 2026', '2026-12', '2011-12'):
    (year, 'Y' | 'Q' | 'M', index or None), else None."""
    t = str(text or "").strip()
    toks = period_tokens(t)
    return toks[0][2:] if len(toks) == 1 and toks[0][:2] == (0, len(t)) and toks[0][3] != "D" else None


# rule G: sub-year marks no token reads (halves, accounting periods, weeks, months named in another language): a
# label holding one is never rolled
# rule G: sub-year marks no period reads; a label holding one is never rolled. The same words as the planner's
# (infer/periods.py), kept here and not imported
_FOREIGN = ("januar", "j\u00e4nner", "jaenner", "j\u00e4n", "februar", "m\u00e4rz", "maerz", "m\u00e4r", "mai", "juni",
            "juli", "oktober", "okt", "dezember", "dez", "janvier", "janv", "f\u00e9vrier", "fevrier", "f\u00e9vr",
            "fevr", "mars", "avril", "juin", "juillet", "juil", "ao\u00fbt", "aout", "septembre", "octobre",
            "novembre", "d\u00e9cembre", "decembre", "d\u00e9c", "enero", "febrero", "marzo", "abril", "abr", "mayo",
            "junio", "julio", "agosto", "septiembre", "setiembre", "octubre", "noviembre", "diciembre", "dic",
            "gennaio", "febbraio", "aprile", "maggio", "giugno", "giu", "luglio", "lug", "settembre", "ottobre", "ott",
            "dicembre", "januari", "februari", "maart", "mrt", "mei", "augustus", "janeiro", "fevereiro", "fev",
            "mar\u00e7o", "maio", "junho", "julho", "setembro", "outubro", "novembro", "dezembro")
_W = "A-Za-z0-9\u00c0-\u024f"
_UNREAD = re.compile(rf"(?<![{_W}])(?:H[12]|HY[12]|half[- ]year|P(?:1[0-3]|[1-9])|period\s*(?:1[0-3]|[1-9])|"
                     r"W(?:5[0-3]|[1-4]\d|[1-9])|wk\.?\s*(?:5[0-3]|[1-4]\d|[1-9])|week\s*(?:5[0-3]|[1-4]\d|[1-9])|"
                     + "|".join(_FOREIGN) + rf")(?![{_W}])", re.I)
_JOINED = re.compile(r"(?<![\d.])(?:19|20)\d\d[-_./]\d+(?!\d)|(?<![\d./-])\d+[-_./](?:19|20)\d\d(?!\d)")  # '2026-1
_BARE = re.compile(rf"(?<![A-Za-z0-9])(?:Q[1-4]|{MONTH_NAME})(?![A-Za-z])", re.I)


def unread_marks(text) -> list[str]:
    """Rule G: the sub-year marks of a label that no period reads ('H2', 'P12', 'Week 52', 'Dezember'); a year
    joined to digits that form no token ('2026-1', '2025-27', '13/2026'); and, in a label with a period or a split year, a
    quarter or capitalised month no token holds ('Q4 2025-26', 'Jan-Mar 2026': nothing but the split year is read
    across one)."""
    t = str(text or "")
    toks = period_tokens(t)
    splits = [(a, b) for a, b, _y in _splits(t)]
    held = [(a, b) for a, b, *_r in toks if (a, b) not in splits]
    bare = [m.group(0) for m in _BARE.finditer(t) if (toks or splits) and not any(
        a <= m.start() < b for a, b in held + splits) and (m[0][0] in "Qq" or m[0][:1].isupper())]
    joined = [m.group(0) for m in _JOINED.finditer(t) if not any(a < m.end() and m.start() < b for a, b, *_r in toks)]
    return [m.group(0) for m in _UNREAD.finditer(t)] + joined + bare


def years_named(text, file: bool = False) -> list[str]:
    """The years a file name (``file``) or a column label is for (rule G tokens; a split year by its END year); in a
    file name a date ('2027-01-05') or a date stamp (20270105) names no year."""
    t = str(text or "")
    t = t.split("@FY")[0] if file else t
    return sorted({str(y) for _a, _b, y, k, _i in period_tokens(t) if not (file and k == "D")})


def period_text(p) -> str:
    """A rule G period (year, kind, index) as text: '2026', 'Q1 2026', 'Jan 2026'."""
    return str(p[0]) if p[1] == "Y" else f"Q{p[2]} {p[0]}" if p[1] == "Q" else \
        f"{_MONTHS[p[2] - 1][:3].title()} {p[0]}"


def other_period(given, subs) -> bool:
    """Whether the quarters and months a name gives (``subs``: rule G (year, kind, index)) say another period than
    ``given``, at its granularity: for a quarter, another quarter, or months none of which fall in it; for a month,
    another month, or quarters none of which hold it."""
    qs = {(y, i) for y, k, i in subs if k == "Q"}
    ms = {(y, i) for y, k, i in subs if k == "M"}
    y, kind, i = given
    if kind == "Q":
        return bool(qs and (y, i) not in qs or ms and not any(my == y and (mi - 1) // 3 + 1 == i for my, mi in ms))
    if kind == "M":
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


_KIN = ({"amount", "amt", "balance", "value", "total", "sum", "net"}, {"type", "category", "class", "group", "kind"},
        {"account", "acct", "name", "description", "item", "line", "line item", "gl account", "account name"},
        {"revenue", "sale", "income", "rev"}, {"expense", "cost", "spend", "opex"}, {"month", "period", "date", "mo"})
_NOISE = re.compile(r"(?:fy|cy|q[1-4]|h[12])?(?:19|20)?\d\d|fy|cy|" + "|".join(_CODES) +
                    r"|thousands?|millions?|billions?|000s?|k|m|mn|bn|in|of|the")


def period_columns(recs) -> dict[str, list[str]]:
    """Columns whose every value is a period (rule G: '2026', 'FY2026', '2025-26', 'Q1 2026', '2026-01'): column ->
    the years they name."""
    out = {}
    for c in {c for _l, r in recs for c in r}:
        vals = [str(r.get(c)).strip() for _l, r in recs if str(r.get(c) or "").strip()]
        if vals and all(as_period(v) for v in vals):
            out[c] = sorted({str(as_period(v)[0]) for v in vals})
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
    toks = period_tokens(raw)        # rule G: a month ('jan-25', '2025-01'), or a date's (rule K: '6000.01' is neither)
    ymd = re.fullmatch(r"((?:19|20)\d\d)([-/.])(0[1-9]|1[0-2])\2\d{1,2}", raw)     # rule K2: a date, year first only
    whole = (0, len(raw), int(ymd[1]), "M", int(ymd[3])) if ymd else \
        toks[0] if len(toks) == 1 and toks[0][:2] == (0, len(raw)) and toks[0][3] == "M" and not raw.isdigit() \
        else None                       # K2: a compact '202601' is a code here (years fold: 202503 is 202603)
    n = re.fullmatch(r"([a-z]+)\.?", raw)                                     # a month named with no year: 'Jan'
    mo = next((i + 1 for i, name in enumerate(_MONTHS) if len(n.group(1)) >= 3 and name.startswith(n.group(1))),
              None) if n else None
    if isinstance(v, (dt.date, dt.datetime)):
        k = f"month:{v.year}-{v.month:02d}"
    elif whole:
        k = f"month:{whole[2]}-{(whole[4] if whole[3] == 'M' else whole[4].month):02d}"
    elif mo:
        k = f"month:{mo:02d}"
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
