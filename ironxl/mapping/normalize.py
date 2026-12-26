"""Value and key normalisation with exact decimals.

Numbers are parsed to :class:`decimal.Decimal` (never float) so that source-to-output
reconciliation is exact. Keys are canonicalised (case, punctuation, whitespace, ``&``/``and``,
month names -> ``month:MM``; a month that carries a year -> ``month:YYYY-MM``) so that matching is robust
but deterministic.
"""
from __future__ import annotations

import datetime as dt
import re
from functools import lru_cache
from decimal import Decimal

MONTHS = _MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september",
           "october", "november", "december"]
_MONTH_RE = re.compile(r"^(?:(\d{4})[-/.](\d{1,2})(?:[-/.]\d{1,2})?|(\d{1,2})[-/.](\d{4}))$")
CURRENCIES = {"us$": "USD", "$": "USD", "a$": "AUD", "c$": "CAD", "nz$": "NZD", "hk$": "HKD", "s$": "SGD",
              "r$": "BRL", "mx$": "MXN", "€": "EUR", "£": "GBP", "¥": "JPY", "usd": "USD", "eur": "EUR",
              "gbp": "GBP", "jpy": "JPY", "cad": "CAD", "aud": "AUD", "chf": "CHF", "inr": "INR", "mxn": "MXN"}
# active ISO 4217 codes: in headers and source titles they name a currency written in capitals ('SEK', 'kEUR')
ISO4217 = frozenset("""AED AFN ALL AMD ANG AOA ARS AUD AWG AZN BAM BBD BDT BGN BHD BIF BMD BND BOB BOV BRL BSD BTN BWP
BYN BZD CAD CDF CHE CHF CHW CLF CLP CNY COP COU CRC CUP CVE CZK DJF DKK DOP DZD EGP ERN ETB EUR FJD FKP GBP GEL GHS GIP
GMD GNF GTQ GYD HKD HNL HTG HUF IDR ILS INR IQD IRR ISK JMD JOD JPY KES KGS KHR KMF KPW KRW KWD KYD KZT LAK LBP LKR LRD
LSL LYD MAD MDL MGA MKD MMK MNT MOP MRU MUR MVR MWK MXN MXV MYR MZN NAD NGN NIO NOK NPR NZD OMR PAB PEN PGK PHP PKR PLN
PYG QAR RON RSD RUB RWF SAR SBD SCR SDG SEK SGD SHP SLE SOS SRD SSP STN SVC SYP SZL THB TJS TMT TND TOP TRY TTD TWD TZS
UAH UGX USD USN UYI UYU UYW UZS VED VES VND VUV WST XAF XAG XAU XBA XBB XBC XBD XCD XCG XDR XOF XPD XPF XPT XSU XUA YER
ZAR ZMW ZWG""".split())
# codes must stand alone ('_' separates: 'balance_eur'); symbols may touch digits ('$1', '1€'); any other
# '<letters>$' ('Z$') is a dollar of its own, never USD
_CURRENCY = re.compile("|".join(rf"(?<![a-z]){re.escape(c)}" + "(?![a-z])" * c.isalpha()
                                for c in sorted(CURRENCIES, key=len)[::-1]) + r"|(?<![a-z])[a-z]{1,3}\$", re.I)
# a period label, whose year folds to a placeholder: 'Q1 2025', 'FY2025', 'H2 2024', 'Week 12 2025', '2025 Q1'
_PERIOD_LABEL = re.compile(r"(?:(?:fy|cy|q[1-4]|h[12]|w(?:ee)?k? ?\d{1,2}) ?)+(?:19|20)\d\d"
                           r"|(?:19|20)\d\d (?:q[1-4]|h[12])|(?:(?:q[1-4]|h[12]) ?)?(?:fy|cy) ?\d\d")    # 'Q1 FY25'
SHORT_YEAR = re.compile(r"(?<![a-z])((?:fy|cy)\s?'?|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[-'])"
                        r"(\d{2})(?!\s*[\d,/:])", re.I)     # 'FY25', 'Jan-25', "Jan'25"; not 'December 31, 2025'
_ASCII_NUMBER = re.compile(r"[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?", re.A | re.I)     # not '1_0_0', '١٠٠'
_GROUPED = re.compile(r"\d{1,3}(?:,\d{3})+(?:\.\d+)?")   # the only accepted use of ',': thousands groups
_DOT_GROUPS = re.compile(r"\d{1,3}(?:\.\d{3})+")          # '1.100': thousands or decimals?
_PLAIN = re.compile(r"-?\d+(?:\.\d+)?", re.A)
_WORD = re.compile(r"[^\W\d_]{4,}")                    # longer than any currency code
_COMMA_GROUPS = re.compile(r"\d{1,3}(?:,\d{3})+")
_EU = re.compile(r"\d{1,3}(?:\.\d{3})+(?:,\d+)?|\d+(?:,\d+)?")      # '545.210,75', '-125.000', '712,25', '0'
_EU_BOTH = re.compile(r"\d{1,3}(?:\.\d{3})+,\d+")                    # dot groups and a decimal comma: decisive
EXCEL_MAX = Decimal("9.99999999999999E+307")

SYNONYMS = {
    "amount": {"amount", "amt", "balance", "value", "total", "sum", "net"},
    "account": {"account", "acct", "account name", "name", "description", "line item", "gl account", "item"},
    "type": {"type", "category", "class", "classification", "group", "kind"},
    "month": {"month", "period", "date", "mo"},
    "revenue": {"revenue", "sales", "income", "rev"},
    "expenses": {"expenses", "expense", "costs", "cost", "spend", "opex"},
}


def parse_period(text) -> tuple[str, str, int | None] | None:
    """A period as (year, kind, index): a year '2026', 'FY2026', 'FY26' -> ('2026', 'year', None); a quarter 'Q1 2026',
    '2026-Q1', '2026Q1', 'Q1-26' -> ('2026', 'quarter', 1); a month 'Dec 2026', 'December 2026', 'Dec2026', 'Dec-26',
    '2026-12', '12/2026' -> ('2026', 'month', 12). None if it is none of these."""
    t = re.sub(r"\s+", " ", str(text or "").strip().lower())
    yy = r"'?((?:19|20)?\d\d)"

    def year(y):
        return y if len(y) == 4 else "20" + y
    if m := re.fullmatch(r"(?:(?:fy|cy) ?'?)?((?:19|20)\d\d)|(?:fy|cy) ?'?(\d\d)", t):
        return year(m[1] or m[2]), "year", None
    if m := re.fullmatch(rf"q([1-4])[ ./_-]?{yy}", t):
        return year(m[2]), "quarter", int(m[1])
    if m := re.fullmatch(r"((?:19|20)\d\d)[ ./_-]?q([1-4])", t):
        return m[1], "quarter", int(m[2])
    if (m := re.fullmatch(rf"([a-z]+)\.?[ ./_-]?{yy}", t)) and len(m[1]) >= 3 and (
            i := next((k + 1 for k, n in enumerate(_MONTHS) if n.startswith(m[1]) and (len(m[1]) == 3 or n == m[1]
                                                                                    or m[1] == "sept")), None)):
        return year(m[2]), "month", i
    if (m := re.fullmatch(r"((?:19|20)\d\d)[./_-](\d{1,2})|(\d{1,2})[./_-]((?:19|20)\d\d)", t)) and 1 <= int(
            m[2] or m[3]) <= 12:
        return m[1] or m[4], "month", int(m[2] or m[3])
    return None


_ISO_DATE = re.compile(r"(\d{4})-(\d{1,2})-(\d{1,2})(?:[t ](\d{1,2}):(\d\d)(?::(\d\d)(?:\.\d+)?)?)?")
_NUM_DATE = re.compile(r"(\d{1,2})([/.-])(\d{1,2})\2(\d{4}|\d\d)(?: (\d{1,2}):(\d\d)(?::(\d\d))?)?")
_DAY_NAME = re.compile(r"(\d{1,2})(?:st|nd|rd|th)?[ -]([a-z]+)\.?,?[ -](\d{4}|\d\d)")         # '1 Nov 2026', '01-Nov-2026'
_NAME_DAY = re.compile(r"([a-z]+)\.? (\d{1,2})(?:st|nd|rd|th)?,? (\d{4}|\d\d)")                # 'Nov 1, 2026'


def _month_word(w: str) -> int | None:
    return next((i + 1 for i, m in enumerate(_MONTHS) if w == m or w == m[:3] or w == "sept" and i == 8), None)


def _calendar(y, mo, d, hh=None, mm=None, ss=None):
    try:
        return dt.datetime(int(y), int(mo), int(d), int(hh), int(mm), int(ss or 0)) if hh is not None else \
            dt.date(int(y), int(mo), int(d))
    except ValueError:
        return None


def date_form(v) -> tuple[str, object] | None:
    """Rule D1: what a source value is as a date. ('date', a date or datetime) for a native date, ISO 'YYYY-MM-DD'
    (a time after 'T' or a space) or a month-name form ('1 Nov 2026', '01-Nov-2026', '1 November 2026', 'Nov 1,
    2026', 'November 1 2026'); ('numeric', (first, second, year, time)) for d/m/yyyy or m/d/yyyy with '/', '-' or
    '.', its order to be decided (``date_order``); ('invalid', why) for a date-shaped value that is no date (a
    two-digit year, 31/02/2026); None for anything else."""
    if isinstance(v, dt.datetime):
        return "date", (v if v.time() != dt.time() else v.date())
    if isinstance(v, dt.date):
        return "date", v
    if not isinstance(v, str):
        return None
    t = re.sub(r"\s+", " ", v.strip().lower())
    if m := _ISO_DATE.fullmatch(t):
        d = _calendar(*m.groups()[:3], *m.groups()[3:])
        return ("date", d) if d else ("invalid", "no such date")
    if m := _NUM_DATE.fullmatch(t):
        a, b, y = int(m[1]), int(m[3]), m[4]
        if len(y) == 2:
            return "invalid", "a two-digit year"
        return "numeric", (a, b, int(y), m.groups()[4:] if m[5] else None)
    for rx, day, mon, year in ((_DAY_NAME, 1, 2, 3), (_NAME_DAY, 2, 1, 3)):
        if (m := rx.fullmatch(t)) and (mo := _month_word(m[mon])):
            if len(m[year]) == 2:
                return "invalid", "a two-digit year"
            d = _calendar(m[year], mo, m[day])
            return ("date", d) if d else ("invalid", "no such date")
    return None


def date_order(values) -> str | None:
    """Rule D2: the day/month order the numeric dates among ``values`` (all of a table's date values) show: 'dmy'
    when some first part is above 12, 'mdy' when some second part is, 'conflict' when both, None when nothing
    decides (or no value is numeric)."""
    firsts = seconds = False
    for v in values:
        f = date_form(v)
        if f and f[0] == "numeric":
            firsts, seconds = firsts or f[1][0] > 12, seconds or f[1][1] > 12
    return "conflict" if firsts and seconds else "dmy" if firsts else "mdy" if seconds else None


def read_date(v, order: str | None) -> tuple[object, str]:
    """(the calendar date or datetime, 'ok') of a source value under day/month ``order`` ('dmy', 'mdy', or None
    when undecided); (None, 'null') when blank; (None, 'invalid') when it is no date, or numeric while the order is
    undecided or contradictory."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, "null"
    f = date_form(v)
    if f is None or f[0] == "invalid":
        return None, "invalid"
    if f[0] == "date":
        return f[1], "ok"
    a, b, y, time = f[1]
    if order not in ("dmy", "mdy"):
        return None, "invalid"
    d = _calendar(y, b, a, *(time or ())) if order == "dmy" else _calendar(y, a, b, *(time or ()))
    return (d, "ok") if d else (None, "invalid")


def month_token(text) -> str | None:
    """'Jan' -> 'month:01'; a month with a year ('2023-01', 'Jan 2025', 'Jan-25', a date) keeps it:
    'month:2023-01'."""
    if isinstance(text, (dt.date, dt.datetime)):
        return f"month:{text.year}-{text.month:02d}"
    s = str(text).strip().casefold()
    w = re.fullmatch(r"([a-z]+)\.?(?:[\s,.-]+(\d{4})|[-'](\d{2}))?", s)    # 'Jan-25', "Jan'25": 20YY; 'Jan 25' is not
    year = w and (w.group(2) or w.group(3) and "20" + w.group(3))
    month = next((i + 1 for i, m in enumerate(_MONTHS) if len(w.group(1)) >= 3 and m.startswith(w.group(1))),
                 None) if w else None
    if month is None:
        mm = _MONTH_RE.match(s)
        if not mm or not 1 <= int(mm.group(2) or mm.group(3)) <= 12:
            return None
        year, month = mm.group(1) or mm.group(4), int(mm.group(2) or mm.group(3))
    return f"month:{year}-{month:02d}" if year else f"month:{month:02d}"


def norm_text(s) -> str:
    t = str(s).strip().casefold().replace("&", " and ")
    t = re.sub(r"[^\w]+", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def norm_key(s, year: str | None = None, start: int = 1) -> str | None:
    """``year``: the period of this side's labels (the reference year for workbook keys, the target period for
    source data). Its months compare as ``month:MM`` like a yearless 'Jan', the prior year's as ``month:@p-MM``;
    months of other years stay ``month:YYYY-MM`` and never match. Period labels ('Q1 2025', not 'Loan 2025') fold
    the two years to '@y' / '@p' alike. ``start``: first month of a fiscal month axis; its months from ``start``
    through December belong to the year before (fiscal years are named by their end year)."""
    if s is None:
        return None
    # exact str only: 1, 1.0 and True hash alike and must not share a cache entry
    k = _norm_key_str(s) if type(s) is str else _norm_key(s)
    if k and str(year).isdigit():
        y = int(year)
        if len(k) == 13 and k.startswith("month:"):    # this side's year: 'month:01'; the prior one: 'month:@p-01'
            mm = int(k[-2:])
            fy = int(k[6:10]) + (1 < start <= mm)
            return f"month:{mm:02d}" if fy == y else f"month:@p-{mm:02d}" if fy == y - 1 else k
        if _PERIOD_LABEL.fullmatch(k):                  # 'q1 2025' -> 'q1 @y', 'q1 2024' -> 'q1 @p'; not 'loan 2024'
            return fold_years(k, y)
    return k


def fold_years(text: str, year) -> str:
    """``year`` written as '@y' and the year before as '@p' ('FY2025' -> 'FY@y' for 2025), so labels of two
    periods compare: a workbook's with its reference year, the source's with the target period."""
    if not str(year).isdigit():
        return text
    y, t = int(year), str(text)
    t = SHORT_YEAR.sub(lambda m: m[1] + {y % 100: "@y", (y - 1) % 100: "@p"}.get(int(m[2]), m[2]), t)  # 'Jan-25'
    return re.sub(rf"(?<!\d){y - 1}(?!\d)", "@p", re.sub(rf"(?<!\d){y}(?!\d)", "@y", t))


def period_label(s) -> bool:
    """A key that names a period ('Q1 2025', 'FY2025', 'Jan 2025', 'Jan-25'), so its year is a period label."""
    return len(month_token(s) or "") == 13 or bool(_PERIOD_LABEL.fullmatch(norm_text(s)))


def fiscal_start(months: list[int]) -> int:
    """First month of a fiscal axis: consecutive ascending months that wrap from December to January
    (Jul..Jun -> 7). Anything else (Apr..Dec, Dec..Jan) is a calendar axis: 1."""
    s = months[0] if months else 1
    wraps = s > 1 and len(months) > 13 - s and months == [(s - 1 + i) % 12 + 1 for i in range(len(months))]
    return s if wraps else 1


@lru_cache(maxsize=1 << 18)
def _norm_key_str(s: str) -> str | None:
    return _norm_key(s)


def _norm_key(s) -> str | None:
    if isinstance(s, float) and s == int(s):
        s = int(s)
    mt = month_token(s)
    if mt:
        return mt
    t = norm_text(s)
    return t or None


def norm_header(s) -> str:
    return norm_text(s).replace("_", " ")


def header_similarity(a: str | None, b: str | None) -> float:
    if not a or not b:
        return 0.0
    na, nb = norm_header(a), norm_header(b)
    if na == nb:
        return 1.0
    for group in SYNONYMS.values():
        if na in group and nb in group:
            return 0.85
    ta, tb = set(na.split()), set(nb.split())
    if ta and tb:
        j = len(ta & tb) / len(ta | tb)
        if j:
            return 0.4 + 0.4 * j
    from difflib import SequenceMatcher
    return round(0.6 * SequenceMatcher(None, na, nb).ratio(), 3)


def currencies(text) -> set[str]:
    """Currency codes named or symbolised in a value or a header."""
    return {CURRENCIES.get(m.lower(), m.upper()) for m in _CURRENCY.findall(str(text))}


def decimal_mark(values, semicolon: bool = False) -> str | None:
    """The decimal mark a source column uses: ',' if the file is ';'-delimited or a value has a decimal comma
    ('1,5'); '.' if a value shows a decimal point ('950.5') or ',' thousands ('1,234'); else None (unknown)."""
    strs = [v.strip() for v in values if isinstance(v, str)]
    if semicolon or any(re.search(r"\d,\d", v) and parse_number(v)[1] == "invalid" for v in strs):
        return ","
    dot = any(parse_number(v)[1] == "ok" and (_COMMA_GROUPS.search(v) or re.search(r"\d\.(\d{1,2}|\d{4,})(?!\d)", v))
              for v in strs)
    return "." if dot else None


def parse_number(raw, mark: str | None = ".") -> tuple[Decimal | None, str, str | None]:
    """Return (value, status, currency) with status in ok | null | invalid; currency is the code of a symbol or
    code written on the value (None if unmarked). Ambiguous text is invalid: '1,5', '1.234,56', two currencies;
    '1.100' unless ``mark`` (the column's decimal mark, see ``decimal_mark``) is '.'; '1,100' if it is ','. With
    ``mark`` 'eu' (a column of decimal commas, see ``eu_column``) '1.234,56' is 1234.56 and '1,234.50' invalid.
    So is anything beyond Excel's range or, unless already a float, its 15 significant digits."""
    if raw is None:
        return None, "null", None
    if isinstance(raw, bool):
        return None, "invalid", None
    if isinstance(raw, float) and raw != raw:
        return None, "null", None
    cur = None
    if isinstance(raw, (int, float, Decimal)):
        v = Decimal(repr(raw)) if isinstance(raw, float) else Decimal(raw)
    elif _PLAIN.fullmatch(raw if isinstance(raw, str) else "") and not (mark != "." and _DOT_GROUPS.fullmatch(raw)) \
            and not (mark == "eu" and "." in raw):
        v = Decimal(raw)                                  # the common case: '-1234.5', nothing else to decide
    else:
        s = str(raw).strip()
        if s == "" or s.lower() in ("null", "none", "n/a", "na", "-", "—"):
            return None, "null", None
        if not any(c.isdigit() for c in s) or _WORD.search(s):     # 'Rent', 'Account 0042': not a number
            return None, "invalid", None
        curs = currencies(s)
        if len(curs) > 1:
            return None, "invalid", None
        cur = next(iter(curs), None)
        s = _CURRENCY.sub("", s).strip()
        neg = s.startswith("(") and s.endswith(")")
        s = s[1:-1].strip() if neg else s
        if neg and not re.match(r"[\d.]", s):           # '(-5)', '(+5)': which sign?
            return None, "invalid", cur
        if not neg and s.endswith("-") and s[:-1].replace(",", "").replace(".", "").isdigit():
            neg, s = True, s[:-1]
        pct = s.endswith("%")
        if pct:
            s = s[:-1].strip()
        body = s.lstrip("+-")
        if mark == "eu":                                 # a column decided for decimal commas (``eu_column``)
            if not _EU.fullmatch(body):
                return None, "invalid", cur
            s = s.replace(".", "").replace(",", ".")
        elif (mark != "." and _DOT_GROUPS.fullmatch(body)) or (mark == "," and _COMMA_GROUPS.fullmatch(body)):
            return None, "invalid", cur
        if "," in s:
            if not _GROUPED.fullmatch(s.lstrip("+-")):
                return None, "invalid", cur
            s = s.replace(",", "")
        if not _ASCII_NUMBER.fullmatch(s):
            return None, "invalid", cur
        v = Decimal(s)
        if pct:
            v = v / Decimal(100)
        v = -v if neg else v
    if not v.is_finite() or abs(v) > EXCEL_MAX or (not isinstance(raw, float)
                                                    and len(v.normalize().as_tuple().digits) > 15):
        return None, "invalid", cur
    return v, "ok", cur


def _number_body(v) -> str | None:
    """The digits of a text value as ``parse_number`` reads them: no currency, sign, brackets or trailing minus."""
    s = _CURRENCY.sub("", str(v).strip()).strip()
    s = s[1:-1].strip() if s.startswith("(") and s.endswith(")") else s
    s = s[:-1] if s.endswith("-") else s
    return s.lstrip("+-").strip()


def eu_column(values) -> bool:
    """A column written with decimal commas: every text value reads one way only as '1.234.567,89' (dot thousands,
    comma decimals, or plain digits), and at least one shows both marks ('545.210,75'). Then '125.000' is 125000 and
    '712,25' 712.25; without such a value '1.100' and '1,5' stay unreadable (``parse_number``)."""
    seen = both = False
    for v in values:                                     # stops at the first value written another way
        if not isinstance(v, str) or not v.strip():
            continue
        b = _number_body(v)
        if not _EU.fullmatch(b):
            if parse_number(v)[1] == "null":             # a blank token ('n/a', '-')
                continue
            return False
        if _WORD.search(v) or len(currencies(v)) > 1:
            return False
        seen, both = True, both or bool(_EU_BOTH.fullmatch(b))
    return seen and both


def column_rules(region_cur: str | None, values, semicolon: bool = False, percent: bool = False,
                 points: bool = False, headed: bool = False, by_value: bool = False) -> tuple:
    """(currency, mark) to read one source column's values with: currency the region's, else the one marked on
    the values (None if unmarked); False (no value is readable) for the reason ``unclear`` gives, or when it mixes
    '12%' with bare numbers, unless read ``by_value`` (``mixed_percent``). Mark: 'eu' for a column of decimal
    commas (``eu_column``), else ``decimal_mark``."""
    vals = [v for v in values if v not in (None, "")]
    marked = {c for v in vals if isinstance(v, str) for c in currencies(v)}
    bad = unclear(values, percent, points, headed) or not by_value and mixed_percent(values)
    return (False if bad else region_cur or next(iter(marked), None)), (
        "eu" if eu_column(vals) else decimal_mark(vals, semicolon))


def unclear(values, percent: bool = False, points: bool = False, headed: bool = False) -> str | None:
    """Why no value of a source column can be read, or None: it mixes currencies; gives a ``percent`` field bare
    numbers above 1 (or, from a column ``headed`` '%', any bare number of 1 or less: 0.8 under 'Margin (%)' is 0.8%
    or 80%?); or gives a field of percentage ``points`` only bare fractions (is 0.075 7.5 points?)."""
    vals = [v for v in values if v not in (None, "")]
    marked = {c for v in vals if isinstance(v, str) for c in currencies(v)}
    pct = [isinstance(v, str) and "%" in v for v in vals]
    big = [abs(parse_number(v)[0] or 0) > 1 for v in vals]
    if len(marked) > 1:
        return f"its values mix currencies ({'/'.join(sorted(marked))})"
    if percent and not any(pct) and headed and not all(big):
        return "it is headed '%' but holds numbers of 1 or less: is 0.8 0.8% or 80%?"
    if percent and not any(pct) and not headed and any(big):
        return "it gives a percent field bare numbers above 1: is 12 12% or 1200%?"
    if points and vals and not any(pct) and not any(big):
        return "it gives a field of percentage points only fractions: is 0.075 7.5 points?"
    return None


def mixed_percent(values) -> bool:
    """Values written with '%' beside bare numbers ('20%', '0.4', '0'): each '%' value reads as usual, a bare 0 is
    0, and any other bare value is unreadable on its own record (is 0.4 40% or 0.4%?)."""
    vals = [v for v in values if v not in (None, "")]
    pct = [isinstance(v, str) and "%" in v for v in vals]
    return any(pct) and not all(pct)


def is_numeric_column(values: list) -> bool:
    seen = ok = 0
    for v in values:
        if v is None:
            continue
        seen += 1
        st = parse_number(v)[1]
        ok += st == "ok"
    return seen > 0 and (ok / seen >= 0.8 or eu_column(values))

