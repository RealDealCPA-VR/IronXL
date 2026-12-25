"""Value and key normalisation with exact decimals.

Numbers are parsed to :class:`decimal.Decimal` (never float) so that source-to-output
reconciliation is exact. Keys are canonicalised (case, punctuation, whitespace, ``&``/``and``,
month names and ISO-like dates -> ``month:MM``) so that matching is robust but deterministic.
"""
from __future__ import annotations

import datetime as dt
import re
from functools import lru_cache
from decimal import Decimal, InvalidOperation

_MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september",
           "october", "november", "december"]
_MONTH_RE = re.compile(r"^(?:(\d{4})[-/.](\d{1,2})(?:[-/.]\d{1,2})?|(\d{1,2})[-/.](\d{4}))$")
_CURRENCY = re.compile(r"^[\$€£¥]|[\$€£¥]$|\b(usd|eur|gbp|jpy)\b", re.I)

SYNONYMS = {
    "amount": {"amount", "amt", "balance", "value", "total", "sum", "net", "ytd"},
    "account": {"account", "acct", "account name", "name", "description", "line item", "gl account", "item"},
    "type": {"type", "category", "class", "classification", "group", "kind"},
    "month": {"month", "period", "date", "mo"},
    "revenue": {"revenue", "sales", "income", "rev"},
    "expenses": {"expenses", "expense", "costs", "cost", "spend", "opex"},
}


def month_token(text) -> str | None:
    if isinstance(text, (dt.date, dt.datetime)):
        return f"month:{text.month:02d}"
    s = str(text).strip().lower()
    if not s:
        return None
    parts = [x for x in re.split(r"[\s,.-]+", s) if x]
    if not parts or len(parts) > 2 or (len(parts) == 2 and not re.fullmatch(r"\d{4}", parts[1])):
        parts = None
    word = parts[0] if parts else ""
    for i, m in enumerate(_MONTHS):
        if word == m or (len(word) >= 3 and m.startswith(word) and word.isalpha()):
            return f"month:{i + 1:02d}"
    mm = _MONTH_RE.match(s)
    if mm:
        month = int(mm.group(2) or mm.group(3))
        if 1 <= month <= 12:
            return f"month:{month:02d}"
    return None


def norm_text(s) -> str:
    t = str(s).strip().casefold().replace("&", " and ")
    t = re.sub(r"[^\w]+", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def norm_key(s) -> str | None:
    if s is None:
        return None
    if type(s) is str:          # exact str only: 1, 1.0 and True hash alike and must not share an entry
        return _norm_key_str(s)
    return _norm_key(s)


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


def parse_number(raw) -> tuple[Decimal | None, str]:
    """Return (value, status) with status in ok | null | invalid."""
    if raw is None:
        return None, "null"
    if isinstance(raw, bool):
        return None, "invalid"
    if isinstance(raw, int):
        return Decimal(raw), "ok"
    if isinstance(raw, float):
        if raw != raw:
            return None, "null"
        return Decimal(repr(raw)), "ok"
    if isinstance(raw, Decimal):
        return raw, "ok"
    s = str(raw).strip()
    if s == "" or s.lower() in ("null", "none", "n/a", "na", "-", "—"):
        return None, "null"
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1].strip()
    if s.endswith("-") and s[:-1].replace(",", "").replace(".", "").isdigit():
        neg, s = True, s[:-1]
    s = _CURRENCY.sub("", s).strip()
    pct = s.endswith("%")
    if pct:
        s = s[:-1]
    s = s.replace(",", "").replace(" ", "").replace("\u00a0", "")
    try:
        v = Decimal(s)
    except InvalidOperation:
        return None, "invalid"
    if not v.is_finite():
        return None, "invalid"
    if pct:
        v = v / Decimal(100)
    return (-v if neg else v), "ok"


def is_numeric_column(values: list) -> bool:
    seen = ok = 0
    for v in values:
        if v is None:
            continue
        seen += 1
        _, st = parse_number(v)
        ok += st == "ok"
    return seen > 0 and ok / seen >= 0.8


def decimal_to_cell(v: Decimal):
    """Decimal -> int or float for writing into a cell (exact text is kept in the ledger)."""
    if v == v.to_integral_value():
        return int(v)
    return float(v)
