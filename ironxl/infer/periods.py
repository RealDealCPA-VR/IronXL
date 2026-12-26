"""Periods, the producing side's one reader of them (rule G). A period is a year ('2026', 'FY2026', 'FY26', "FY'26",
'CY2026'), a quarter ('Q1 2026', '2026-Q1', '2026Q1', 'Q1-26', "Q1'26", 'Q1_2026', 'Q1 FY26', 'FY26 Q1') or a month
('Dec 2026', 'December 2026', 'Dec2026', 'Dec-26', "Dec'26", 'Dec_2026', '2026-12', '2026_12', '2026.12', '202612',
'12/2026', '12-2026', '12_2026', '2026/12'), read as (year, kind, index): kind 'Y' (index None), 'Q' (1-4) or 'M'
(1-12). A full date is no period token, nor is a split year ('2025-26', 'FY2025/26': rolled as a whole) or an 8-digit
date stamp. Labels are rolled token by token, keeping their style ('Jan', 'January', 'JAN')."""
from __future__ import annotations

import calendar
import datetime as dt
import re

MONTHS = ("january", "february", "march", "april", "may", "june", "july", "august", "september", "october",
          "november", "december")
_MON = r"jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|" \
       r"oct(?:ober)?|nov(?:ember)?|dec(?:ember)?"
_FY = r"FY\s?'?"
_ALONE = r"(?<![0-9][-_./])(?<![0-9])"                # a year joined to no digit group ('2026-1' is no token)
_TOKEN = re.compile(
    rf"(?<![A-Za-z0-9]){_FY}(?P<fq_y>\d{{4}}|\d{{2}})\s+Q(?P<fq_q>[1-4])(?![A-Za-z0-9])|"
    rf"(?<![A-Za-z0-9])Q(?P<qf_q>[1-4])\s+{_FY}(?P<qf_y>\d{{4}}|\d{{2}})(?![A-Za-z0-9])|"
    r"(?<![A-Za-z0-9])Q(?P<q_q>[1-4])(?:[ _\-/]?(?P<q_y4>\d{4})|[\-'](?P<q_y2>\d{2}))(?![A-Za-z0-9]|[-_./]\d)|"
    r"(?<![A-Za-z0-9])(?P<yq_y>\d{4})-?Q(?P<yq_q>[1-4])(?![A-Za-z0-9])|"
    rf"(?<![A-Za-z])(?<!\d\s)(?<!\d[-/.])(?P<mon>{_MON})(?:\.?[ _\-]?(?P<m_y4>\d{{4}})|[\-'](?P<m_y2>\d{{2}}))"
    r"(?![0-9]|[-_./]\d)|"
    r"(?<![0-9])(?P<n_y>\d{4})(?P<n_sep>[-_./]?)(?P<n_m>\d{2})(?![0-9]|[-_./]\d)|"
    r"(?<![0-9])(?<![0-9][-_./])(?:(?P<r_m1>\d{1,2})/|(?P<r_m>\d{2})[\-_.])(?P<r_y>\d{4})(?![0-9]|[-_./]\d)|"
    rf"(?<![A-Za-z0-9])(?:{_FY}|CY)(?P<fy4>\d{{4}})(?![0-9]|[-_./]\d)|(?<![A-Za-z0-9]){_FY}(?P<fy2>\d{{2}})(?![A-Za-z0-9])|"
    rf"{_ALONE}(?P<y>\d{{4}})(?![0-9]|[-_./]\d)", re.I)
# a split year ('2025-26', '2025/26', 'FY2025/26', '2025 - 2026'): one year token, its end year
_SPLIT_YEAR = re.compile(r"(?:(?<![A-Za-z0-9])(?:FY\s?'?|CY))?(?<!\d)((?:19|20)\d\d)\s*[-/_\u2013\u2014]\s*"
                         r"((?:19|20)?\d\d)(?![-/_\u2013\u2014]?\d)", re.I)
# a year joined by '-', '_', '.' or '/' to a digit group: read only as a token ('2026-12', '12/2026', '2025-26')
_JOINED = re.compile(r"(?<![0-9])(?:(?:19|20)\d\d(?:[-_./]\d+)+|\d+[-_./](?:19|20)\d\d)(?![0-9])")
_BARE = re.compile(rf"(?<![A-Za-z0-9])(?:Q[1-4]|{_MON})(?![A-Za-z])", re.I)
_YEARS = ("fq_y", "qf_y", "q_y4", "q_y2", "yq_y", "m_y4", "m_y2", "n_y", "r_y", "fy4", "fy2", "y")
# sub-year markers no rule here reads: a label holding one is never rolled
_FOREIGN = ("januar", "j\u00e4nner", "jaenner", "j\u00e4n", "februar", "m\u00e4rz", "maerz", "m\u00e4r", "mai", "juni",
            "juli", "oktober", "okt", "dezember", "dez", "janvier", "janv", "f\u00e9vrier", "fevrier", "f\u00e9vr",
            "fevr", "mars", "avril", "juin", "juillet", "juil", "ao\u00fbt", "aout", "septembre", "octobre",
            "novembre", "d\u00e9cembre", "decembre", "d\u00e9c", "enero", "febrero", "marzo", "abril", "abr", "mayo",
            "junio", "julio", "agosto", "septiembre", "setiembre", "octubre", "noviembre", "diciembre", "dic",
            "gennaio", "febbraio", "aprile", "maggio", "giugno", "giu", "luglio", "lug", "settembre", "ottobre", "ott",
            "dicembre", "januari", "februari", "maart", "mrt", "mei", "augustus", "janeiro", "fevereiro", "fev",
            "mar\u00e7o", "maio", "junho", "julho", "setembro", "outubro", "novembro", "dezembro")
_UNREAD = re.compile(r"(?<![A-Za-z0-9\u00c0-\u024f])(?:H[12]|HY[12]|half[- ]year|P(?:1[0-3]|[1-9])|period\s*(?:1[0-3]|[1-9])|"
                     r"W(?:5[0-3]|[1-4]\d|[1-9])|wk\.?\s*(?:5[0-3]|[1-4]\d|[1-9])|week\s*(?:5[0-3]|[1-4]\d|[1-9])|"
                     + "|".join(_FOREIGN) + r")(?![A-Za-z0-9\u00c0-\u024f])", re.I)


def _year(text: str) -> int:
    return int(text) if len(text) == 4 else 2000 + int(text)


def unread(text) -> str | None:
    """A sub-year marker in ``text`` that no rule reads ('H2', 'P12', 'Week 52', 'Dezember', a quarter or month of a
    split year 'Q4 2025-26'), or None."""
    t = str(text or "")
    if m := _UNREAD.search(t):
        return m.group(0)
    # a quarter or month no token holds ('Q4 2025-26', '2025-26 Q4', 'Revenue Q4 FY2025/26'), beside a year
    held = [(a, b) for a, b, *_ in period_tokens(t)] + [(m.start(), m.end()) for m in _DATE_IN.finditer(t)]
    for m in _JOINED.finditer(t):           # '2026-1', 'Version 2026.1': no token reads it
        if not any(a <= m.start() and m.end() <= b for a, b in held):
            return m.group(0)
    if held or _SPLIT_YEAR.search(t):
        for m in _BARE.finditer(t):
            if not any(a <= m.start() < b for a, b in held) and (m[0][0] in "Qq" or m[0][:1].isupper()):
                return m.group(0)
    return None


def tokens(text) -> list[tuple[re.Match, int, str, int | None]]:
    """The period tokens of a label or name, in order: (match, year, kind, index). A split year is one year token,
    its end year; a full date is none; a numeric month needs a year in 1900-2099 and a month 01-12."""
    t = str(text or "")
    splits = [m for m in _SPLIT_YEAR.finditer(t) if int(m[2][-2:]) == (int(m[1]) + 1) % 100]
    dates = [(m.start(), m.end()) for m in [*_DATE_IN.finditer(t), *splits]]
    out = [(m, int(m[1]) + 1, "Y", None) for m in splits]
    for m in _TOKEN.finditer(t):
        if any(a < m.end() and m.start() < b for a, b in dates):
            continue
        g = next(g for g in _YEARS if m[g])
        y = _year(m[g])
        if not 1900 <= y <= 2099:
            continue
        if m["fq_q"] or m["qf_q"] or m["q_q"] or m["yq_q"]:
            out.append((m, y, "Q", int(m["fq_q"] or m["qf_q"] or m["q_q"] or m["yq_q"])))
        elif m["mon"]:
            out.append((m, y, "M", next(i for i, n in enumerate(MONTHS, 1) if n.startswith(m["mon"].lower()[:3]))))
        elif m["n_m"] or m["r_m"] or m["r_m1"]:
            n = int(m["n_m"] or m["r_m"] or m["r_m1"])
            if 1 <= n <= 12 and not (m["n_m"] and m["n_sep"] in "-/_" and n == (y + 1) % 100):
                out.append((m, y, "M", n))
        else:
            out.append((m, y, "Y", None))
    return sorted(out, key=lambda x: x[0].start())


def period_tokens(text) -> list[tuple[int, int, int, str, int | None]]:
    """Every period token of a label or a file name, in order: (start, end, year, kind, index)."""
    return [(m.start(), m.end(), y, k, i) for m, y, k, i in tokens(text)]


def parse_period(text) -> tuple[int, str, int | None] | None:
    """A whole period string ('2026', 'FY2026', 'Q1 2026', 'Dec 2026', '2026-12'): (year, kind, index), or None."""
    t = str(text or "").strip()
    ts = tokens(t)
    return ts[0][1:] if len(ts) == 1 and ts[0][0].group(0) == t else None


def name(p: tuple[int, str, int | None]) -> str:
    """'2026', 'Q1 2026', 'Dec 2026'."""
    y, kind, i = p
    return str(y) if kind == "Y" else f"Q{i} {y}" if kind == "Q" else f"{MONTHS[i - 1][:3].title()} {y}"


def roll_token(m: re.Match, kind: str, idx: int | None, year: int) -> str:
    """Token ``m`` naming instead ``idx`` (of its ``kind``) of ``year``, in its own style."""
    if m.re is _SPLIT_YEAR:                 # 'FY2025/26' naming FY2027: 'FY2026/27'
        s, a, b = m.group(0), m.start(1) - m.start(), m.start(2) - m.start()
        return s[:a] + str(year - 1) + s[a + 4:b] + str(year)[-len(m[2]):] + s[b + len(m[2]):]
    new = {}
    g = next(g for g in _YEARS if m[g])
    new[g] = str(year)[-len(m[g]):]
    if kind == "Q":
        new[next(q for q in ("fq_q", "qf_q", "q_q", "yq_q") if m[q])] = str(idx)
    elif m["mon"]:
        old = m["mon"]
        word = MONTHS[idx - 1] if len(old) > 3 and old.lower() != "sept" else MONTHS[idx - 1][:3]
        new["mon"] = word.upper() if old.isupper() else word.title() if old[0].isupper() else word
    elif kind == "M":
        k = next(k for k in ("n_m", "r_m", "r_m1") if m[k])
        new[k] = f"{idx:0{len(m[k])}d}"
    s = m.group(0)
    for k in sorted(new, key=lambda k: -m.start(k)):
        s = s[:m.start(k) - m.start()] + new[k] + s[m.end(k) - m.start():]
    return s


# a full date inside a label: ISO '2025-11-30'; '30 November 2025', '30-Nov-2025', '1st Jan 2026'; 'November 30, 2025';
# numeric '30/11/2025' (day and month in either order, '/', '-' or '.'; a 4-digit year)
_DATE_IN = re.compile(
    rf"(?<![\w/.\-])(?:(?P<iy>\d{{4}})-(?P<im>\d{{2}})-(?P<id>\d{{2}})|"
    rf"(?P<d1>\d{{1,2}})(?P<o1>st|nd|rd|th)?[ \-](?P<m1>{_MON})\.?[ \-,]+(?P<y1>\d{{4}})|"
    rf"(?P<m2>{_MON})\.?\s+(?P<d2>\d{{1,2}})(?P<o2>st|nd|rd|th)?,?\s+(?P<y2>\d{{4}})|"
    rf"(?P<a>\d{{1,2}})(?P<sep>[/.\-])(?P<b>\d{{1,2}})(?P=sep)(?P<ny>\d{{4}}))(?![\w/\-]|\.\d)", re.I)


def _day(y: int, m: int, d: int) -> dt.date | None:
    try:
        return dt.date(y, m, d)
    except ValueError:
        return None


def label_dates(text) -> list[tuple[re.Match, list[dt.date]]]:
    """The full dates in a label: (match, the dates it can be). A numeric date names one when a part above 12
    tells day from month or both readings agree, else both; a date that does not exist, none."""
    out = []
    for m in _DATE_IN.finditer(str(text or "")):
        if m["iy"]:
            ds = [_day(int(m["iy"]), int(m["im"]), int(m["id"]))]
        elif m["m1"] or m["m2"]:
            mon = MONTHS.index(next(x for x in MONTHS if x.startswith((m["m1"] or m["m2"])[:3].lower()))) + 1
            ds = [_day(int(m["y1"] or m["y2"]), mon, int(m["d1"] or m["d2"]))]
        else:
            a, b, y = int(m["a"]), int(m["b"]), int(m["ny"])
            ds = [_day(y, b, a)] if a > 12 else [_day(y, a, b)] if b > 12 else list({_day(y, b, a), _day(y, a, b)})
        out.append((m, [d for d in ds if d]))
    return out


def month_end(d: dt.date) -> bool:
    return d.day == calendar.monthrange(d.year, d.month)[1]


def roll_date(d: dt.date, tgt: tuple[int, str, int], years: int) -> dt.date | None:
    """A date marking the period, moved to period ``tgt``. A year plan: by ``years``, a month-end staying a
    month-end (29 Feb 2024 -> 28 Feb 2025, 28 Feb 2027 -> 29 Feb 2028). A quarter or month plan: the last day of
    its month becomes the period's last day, the first day its first day; any other day, None (not exact)."""
    if tgt[1] == "Y":
        y = d.year + years
        return dt.date(y, d.month, calendar.monthrange(y, d.month)[1]) if month_end(d) else dt.date(y, d.month, d.day)
    first, last = ((tgt[2] - 1) * 3 + 1, tgt[2] * 3) if tgt[1] == "Q" else (tgt[2], tgt[2])
    if month_end(d):
        return dt.date(tgt[0], last, calendar.monthrange(tgt[0], last)[1])
    return dt.date(tgt[0], first, 1) if d.day == 1 else None


def write_date(m: re.Match, old: dt.date, new: dt.date) -> str:
    """Date ``m`` (naming ``old``) written as ``new``, in its own style."""
    if m["iy"]:
        return new.isoformat()
    if m["a"]:
        a, b = (m["a"], m["b"]) if (int(m["a"]), int(m["b"])) == (old.day, old.month) else (m["b"], m["a"])
        day, mon = f"{new.day:0{len(a)}d}", f"{new.month:0{len(b)}d}"
        return (f"{day}{m['sep']}{mon}" if a == m["a"] else f"{mon}{m['sep']}{day}") + f"{m['sep']}{new.year}"
    s, base = m.group(0), m.start()
    d, o, mo, y = ("d1", "o1", "m1", "y1") if m["d1"] else ("d2", "o2", "m2", "y2")
    word = MONTHS[new.month - 1] if len(m[mo]) > 3 and m[mo].lower() != "sept" else MONTHS[new.month - 1][:3]
    word = word.upper() if m[mo].isupper() else word.title() if m[mo][0].isupper() else word
    suffix = "" if not m[o] else "th" if 10 < new.day % 100 < 14 else {1: "st", 2: "nd", 3: "rd"}.get(new.day % 10, "th")
    parts = {d: f"{new.day:0{len(m[d])}d}", o: suffix.upper() if m[o] and m[o].isupper() else suffix, mo: word,
             y: str(new.year)}
    for g in sorted(parts, key=lambda g: -(m.start(g) if m[g] is not None else -1)):
        if m[g] is not None:
            s = s[:m.start(g) - base] + parts[g] + s[m.end(g) - base:]
    return s
