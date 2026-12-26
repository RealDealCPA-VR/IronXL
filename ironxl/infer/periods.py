"""Periods: a year ('2026', 'FY2026', 'FY26'), a quarter ('Q1 2026', '2026-Q1', '2026Q1', 'Q1-26') or a month ('Dec 2026',
'December 2026', 'Dec2026', 'Dec-26', '2026-12', '12/2026'), read as (year, kind, index): kind 'year' (index 0),
'quarter' (1-4) or 'month' (1-12). Labels are rolled token by token, keeping their style ('Jan', 'January', 'JAN')."""
from __future__ import annotations

import re

MONTHS = ("january", "february", "march", "april", "may", "june", "july", "august", "september", "october",
          "november", "december")
_MON = r"jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|" \
       r"oct(?:ober)?|nov(?:ember)?|dec(?:ember)?"
# a sub-year token inside a label, with its year: groups name what each form holds. A month inside a full date is
# no month ('31 December 2025', '31-Dec-2025', '1st Jan 2026', 'December 31, 2025', '2025-12-31'); '2011-12' is a
# split year
_DAY = r"(?<!\d\s)(?<!\d[-/.])(?<!\dst\s)(?<!\dnd\s)(?<!\drd\s)(?<!\dth\s)"
_TOKEN = re.compile(
    rf"(?<![A-Za-z0-9])(?:Q(?P<q1>[1-4])[\s\-/]*(?P<qy1>\d{{4}}|\d{{2}})|(?P<qy2>\d{{4}})[\s\-/]*Q(?P<q2>[1-4])|"
    rf"{_DAY}(?P<mon>{_MON})[\s\-'/.,]*(?P<my>\d{{4}}|\d{{2}})(?![,\s]*\d)|{_DAY}(?P<ny1>\d{{4}})-(?P<n1>\d{{1,2}})(?![-/.]\d)|"
    rf"{_DAY}(?P<n2>\d{{1,2}})/(?P<ny2>\d{{4}}))(?![A-Za-z0-9])", re.I)
_YEAR = re.compile(r"(?:FY\s?)?(\d{4})|FY\s?(\d{2})", re.I)


def _year(text: str) -> int:
    return int(text) if len(text) == 4 else 2000 + int(text)


def tokens(text) -> list[tuple[re.Match, int, str, int]]:
    """The quarter and month tokens of a label: (match, year, kind, index). '2025-26' is a split year, not a month."""
    out = []
    for m in _TOKEN.finditer(str(text or "")):
        if m["q1"] or m["q2"]:
            out.append((m, _year(m["qy1"] or m["qy2"]), "quarter", int(m["q1"] or m["q2"])))
        elif m["mon"]:
            out.append((m, _year(m["my"]), "month", next(i for i, n in enumerate(MONTHS, 1)
                                                         if n.startswith(m["mon"].lower()[:3]))))
        else:
            y, n = int(m["ny1"] or m["ny2"]), int(m["n1"] or m["n2"])
            if 1 <= n <= 12 and not (m["n1"] and len(m["n1"]) == 2 and n == (y + 1) % 100):
                out.append((m, y, "month", n))
    return out


def parse_period(text) -> tuple[int, str, int] | None:
    """A whole period string: (year, kind, index), or None if it names no one period."""
    t = str(text or "").strip()
    if m := _YEAR.fullmatch(t):
        return _year(m[1] or m[2]), "year", 0
    ts = tokens(t)
    return ts[0][1:] if len(ts) == 1 and ts[0][0].group(0) == t else None


def name(p: tuple[int, str, int]) -> str:
    """'2026', 'Q1 2026', 'Dec 2026'."""
    y, kind, i = p
    return str(y) if kind == "year" else f"Q{i} {y}" if kind == "quarter" else f"{MONTHS[i - 1][:3].title()} {y}"


def roll_token(m: re.Match, kind: str, idx: int, year: int) -> str:
    """Token ``m`` naming instead ``idx`` (of its ``kind``) of ``year``, in its own style."""
    s = m.group(0)
    if kind == "quarter":
        return re.sub(r"(?i)(Q)[1-4]", lambda q: f"{q[1]}{idx}", _with_year(s, m, year), count=1)
    if m["mon"]:
        old = m["mon"]
        word = MONTHS[idx - 1] if len(old) > 3 and old.lower() != "sept" else MONTHS[idx - 1][:3]
        word = word.upper() if old.isupper() else word.title() if old[0].isupper() else word
        return word + _with_year(s, m, year)[len(old):]
    n = m["n1"] or m["n2"]
    num = f"{idx:0{len(n)}d}"
    return _with_year(s, m, year).replace(n, num, 1) if m["n2"] else _with_year(s, m, year)[:-len(n)] + num


def _with_year(s: str, m: re.Match, year: int) -> str:
    """``s`` (the text of token ``m``) with its year written as ``year``, as long as it was."""
    for g in ("qy1", "qy2", "my", "ny1", "ny2"):
        if m[g]:
            a, b = m.start(g) - m.start(), m.end(g) - m.start()
            return s[:a] + str(year)[-len(m[g]):] + s[b:]
    return s
