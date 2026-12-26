"""Deterministic, constrained mapping of new data onto blueprint regions.

Evidence precedence: approved rule (binding/alias) > exact normalised key > corroborated structure >
fuzzy candidate. Fuzzy candidates are *never* auto-accepted: they become review proposals.

Binding is a *global* constrained assignment, not a greedy walk:

* tables -> regions: score matrix by key-value overlap, solved as an optimal assignment; a region whose
  runner-up table scores within ``margin`` of the winner is **ambiguous** and is not bound automatically.
* source columns -> fields: candidates must be semantically compatible (data type, currency, scale, period);
  header evidence is scored, the assignment is solved optimally, and competing equally plausible columns
  make the binding ambiguous (review). There is no "last remaining numeric column" fallback: a column is
  never bound merely because it is the only one left.
* identity: records are matched on a (possibly composite) key. Region rows whose identity collides are
  never silently overwritten; they are reported and cannot receive values until resolved.
"""
from __future__ import annotations

import itertools
import json
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field, replace
from decimal import Decimal
from difflib import SequenceMatcher
from functools import lru_cache
from pathlib import Path

from ..adapters.data import Table, _blank
from ..infer.periods import _MON, MONTHS, parse_period, period_tokens, tokens
from ..infer.regions import YEAR_RE, name_years, years_in
from ..infer.roles import unit_from_format
from ..ir.schema import Binding, Blueprint, LedgerEntry, PlanException, Region, RegionRow
from .readers import name_readers
from .normalize import (CURRENCIES, ISO4217, column_rules, currencies, date_form, date_order, fiscal_start,
                        fold_years, header_similarity, is_numeric_column, mixed_percent, month_token, norm_header,
                        norm_key, norm_text, parse_number, read_date, unclear)

FUZZY_PROPOSAL = 0.78
MIN_TABLE_OVERLAP = 0.25


@lru_cache(maxsize=1)
def calibration() -> dict:
    """Auto-accept threshold and ambiguity margin, calibrated on held-out benchmark data
    (``benchmarks/calibrate.py`` writes ``calibration.json``; defaults are conservative)."""
    p = Path(__file__).with_name("calibration.json")
    # compiled-in values = the last calibration, so a missing file can never make matching less safe
    base = {"auto_accept": 0.85, "margin": 0.2, "table_margin": 0.15, "source": "compiled-in (calibrated)"}
    if p.exists():
        try:
            loaded = json.loads(p.read_text(encoding="utf-8"))
            # a calibration file may only tighten the compiled-in safety floor, never loosen it
            for k in ("auto_accept", "margin", "table_margin"):
                base[k] = max(base[k], float(loaded.get(k, 0)))
            base["source"] = loaded.get("source", base["source"])
        except (OSError, ValueError):
            pass
    return base


@dataclass
class RecordMatch:
    table: str
    line: int
    raw_key: object
    key: str | None                  # normalised identity (composite keys joined with " | ")
    status: str = "unmatched"       # mapped | new | quarantined | conflict | aggregated | ignored
    target: RegionRow | None = None
    via: str | None = None
    group: str | None = None
    values: dict[str, Decimal | None] = field(default_factory=dict)
    value_status: dict[str, str] = field(default_factory=dict)
    raw_values: dict[str, object] = field(default_factory=dict)
    labels: dict[str, object] = field(default_factory=dict)        # label field -> source text (the record's name)
    raw_group: object = None        # the category as the source writes it ('Harbor Co.'; group: 'Harbor Co')
    dates: dict[str, object] = field(default_factory=dict)        # date field -> calendar date/datetime (rule D)
    note: str = ""


@dataclass
class RegionMapping:
    region: Region
    binding: Binding | None
    matches: list[RecordMatch] = field(default_factory=list)
    absent: list[RegionRow] = field(default_factory=list)
    conflicted: list[RegionRow] = field(default_factory=list)
    unaddressable: list[RegionRow] = field(default_factory=list)


def _bindable_regions(bp: Blueprint) -> list[Region]:
    return [r for r in bp.regions if r.kind == "records" and any(f.role == "input" for f in r.fields)
            and bp.rules.region_policies.get(r.id, {}).get("source") != "none"]      # approved: values stay


def _aliases(bp: Blueprint, region: Region) -> dict[str, str]:
    return {norm_key(src): norm_key(dst) for scope in ("*", region.id)
            for src, dst in bp.rules.aliases.get(scope, {}).items()}


# --- optimal assignment (Hungarian / Kuhn-Munkres, maximising) -------------------------------------
def assign(scores: list[list[float]]) -> list[int | None]:
    """Row -> column maximising total score; ``-inf`` marks forbidden pairs. Returns None for unassigned rows."""
    n = len(scores)
    if n == 0:
        return []
    m = len(scores[0]) if scores[0] else 0
    if m == 0:
        return [None] * n
    # columns m..m+n-1 are "unassigned" dummies (score 0): leaving a row unbound is always allowed, so
    # forbidden pairs are never forced and the optimum maximises total score, not cardinality
    size = n + m
    big = 1e12
    cost = [[0.0] * size for _ in range(size)]
    for i in range(n):
        for j in range(m):
            s = scores[i][j]
            cost[i][j] = big if s is None or s == float("-inf") else -s
    u = [0.0] * (size + 1)
    v = [0.0] * (size + 1)
    p = [0] * (size + 1)
    way = [0] * (size + 1)
    for i in range(1, size + 1):
        p[0] = i
        j0 = 0
        minv = [float("inf")] * (size + 1)
        used = [False] * (size + 1)
        while True:
            used[j0] = True
            i0, delta, j1 = p[j0], float("inf"), 0
            for j in range(1, size + 1):
                if not used[j]:
                    cur = cost[i0 - 1][j - 1] - u[i0] - v[j]
                    if cur < minv[j]:
                        minv[j], way[j] = cur, j0
                    if minv[j] < delta:
                        delta, j1 = minv[j], j
            for j in range(size + 1):
                if used[j]:
                    u[p[j]] += delta
                    v[j] -= delta
                else:
                    minv[j] -= delta
            j0 = j1
            if p[j0] == 0:
                break
        while True:
            j1 = way[j0]
            p[j0] = p[j1]
            j0 = j1
            if j0 == 0:
                break
    out: list[int | None] = [None] * n
    for j in range(1, size + 1):
        i = p[j] - 1
        if 0 <= i < n and j - 1 < m and cost[i][j - 1] < big:
            out[i] = j - 1
    return out


# --- semantic compatibility --------------------------------------------------------------------------
_MONEY = r"(?:usd|eur|gbp|aud|cad|chf|jpy|inr|nzd|[$£€¥])"


# ISO codes that are also English words name no currency: 'TRIAL BALANCE - ALL ENTITIES'
_ISO = "(?:" + "|".join(sorted(ISO4217 - {"ALL", "TOP", "TRY", "PEN", "MAD", "SOS", "CUP", "BOB", "MOP", "GEL"})) + ")"


def _scale(text: str | None) -> int:
    """'Revenue (000s)', '£m', '(USD m)', 'EURm', '$bn', '(k)', 'kEUR', 'TEUR', 'Tsd.', 'Mio.', 'MEUR', 'Mrd.': the
    multiplier a header or a source title names (an ISO code prefixed by k, K or T: thousands; by M or m:
    millions)."""
    raw = (text or "").replace("_", " ")
    t = raw.lower()
    if re.search(rf"(?<!\w)(billions?|bn|{_MONEY} ?bn|mrd|milliarden?)(?!\w)", t):
        return 1_000_000_000
    if re.search(rf"(?<!\w)(millions?|millionen|mio|mm|mn|\(m\)|in m|{_MONEY} ?mn?)(?!\w)", t) or re.search(
            rf"(?<![A-Za-z])[Mm]{_ISO}(?![A-Za-z])", raw):
        return 1_000_000
    if re.search(rf"(?<!\w)(thousands?|tausend|tsd|000s?|'000|\(000\)|\(k\)|in k|{_MONEY} ?k)(?!\w)", t) or re.search(
            rf"(?<![A-Za-z])[kKT]{_ISO}(?![A-Za-z])", raw):
        return 1000
    return 1


_PCT_WORD = re.compile(r"%|(?<![a-z])(?:per ?cent|pct)(?![a-z])", re.I)      # 'Rate (%)', 'Margin percent'
_NAMED = (("EUR", r"euros?"), ("GBP", r"sterling|pounds?"), ("JPY", r"yen"),
          ("USD", r"(?:us|u\.s\.|american) dollars?"), ("CHF", r"swiss francs?"))
# a currency named but not known: it matches no other ('Canadian dollars', 'kronor', 'francs'); 'dollars' alone
# (or 'in dollars') is what '$' is
_DOLLARS = re.compile(r"(?<![a-z])(?:([a-z][a-z.]*) )?dollars?(?![a-z])")
_OTHER = re.compile(r"(?<![a-z])(krona|krone|kronor|kroner|yuan|renminbi|rupees?|pesos?|rand|ringgit|baht|zloty|"
                    r"forint|lira|dirham|riyal|shekel|(?<!swiss )francs?)(?![a-z])")


def _money(text) -> set[str]:
    """Currencies a header or source title names: known symbols and codes (also fused with a scale: 'EURm', 'USDbn',
    'kEUR'), any ISO 4217 code in capitals ('SEK'), names ('euros', 'sterling'); a currency named but not known
    ('Canadian dollars', 'kronor') is '?<name>', which matches no code."""
    t = str(text or "").replace("_", " ")
    low = re.sub(r"\s+", " ", t.lower())
    out = currencies(re.sub(r"(?i)(?<![a-z])([a-z]{3})(?:mn|bn|m|k)(?![a-z])", r"\1", t))
    out |= set(re.findall(rf"(?<![A-Za-z])(?:[kKTMm](?={_ISO}(?![A-Za-z])))?({_ISO})(?![A-Za-z])", t))
    out |= {code for code, name in _NAMED if re.search(rf"(?<![a-z])(?:{name})(?![a-z])", low)}
    for word in _DOLLARS.findall(low):
        if word in ("", "in"):
            out.add(CURRENCIES["$"])
        elif word not in ("us", "u.s.", "american"):
            out.add(f"?{word} dollars")
    return out | {f"?{noun}" for noun in _OTHER.findall(low)}


_GRAINS = (("month", r"jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|june?|july?|aug(ust)?|sep(t|tember)?|"
                     r"oct(ober)?|nov(ember)?|dec(ember)?|month(ly)?"), ("quarter", r"q[1-4]|quarter(ly)?"),
           ("half", r"h[12]|half"), ("year", r"fy|cy|annual|year(ly)?|full year"))


def _grain(text) -> str | None:
    """The period granularity a header names: a month, a quarter, a half or a year (most specific first)."""
    return next((g for g, rx in _GRAINS if re.search(rf"(?<![a-z])(?:{rx})(?![a-z])", str(text or "").lower())),
                None)


def column_dtype(values: list) -> str:
    vals = [v for v in values if v not in (None, "")]
    if not vals:
        return "empty"
    if all(isinstance(v, bool) or str(v).strip().lower() in ("true", "false", "yes", "no") for v in vals):
        return "bool"
    import datetime as dt
    if all(isinstance(v, (dt.date, dt.datetime)) for v in vals):
        return "date"
    dated = [isinstance(v, (dt.date, dt.datetime)) or bool(_DATE.fullmatch(str(v).strip())) for v in vals]
    if is_numeric_column(vals) or sum(dated) < len(vals) / 2 and is_numeric_column(     # a parameter/value column:
            [v for v, d in zip(vals, dated) if not d]):          # its date rows stay unreadable, each on its own
        return "number"
    if 2 * sum(date_form(v) is not None for v in vals) > len(vals):     # rule D3: mostly dates; the rest unreadable
        return "date"
    return "text"


_DATE = re.compile(r"(?:19|20)\d\d[-/.]\d{1,2}[-/.]\d{1,2}(?:[ t]\d\d:\d\d(?::\d\d)?)?|\d{1,2}[-/.]\d{1,2}[-/.](?:19|20)?\d\d",
                   re.I)


def _period_token(v) -> str | None:
    """The period a value or header names within its year: 'Jan', 'January 2026', 'Jan-26', a date -> 'm01';
    'Q1', 'Q1 2026' -> 'q1'; 'H2' -> 'h2'; 'P03', 'Period 3' -> 'p03'. Years alone are not such periods."""
    if v is None or isinstance(v, bool):
        return None
    mt = month_token(v)
    if mt:
        return "m" + mt[-2:]
    m = re.fullmatch(r"(?:(?:fy|cy)?(?:19|20)?\d\d )?(q[1-4]|h[12]|p(?:eriod)? ?\d{1,2})(?: (?:fy|cy)?(?:19|20)?\d\d)?",
                     norm_text(v))
    if not m:
        return None
    t = m.group(1).replace("eriod", "").replace(" ", "")
    return f"p{int(t[1:]):02d}" if t[0] == "p" else t


def region_context(reg: Region) -> dict:
    cur = next((f.unit for f in reversed(reg.fields) if f.unit and f.unit not in ("number", "percent", "date")), None)
    named = currencies(reg.title or "")
    cur = cur or (named.pop() if len(named) == 1 else None)
    return {"currency": cur, "scale": _scale(reg.title)}


def compatible(f, col: str, dtype: str, ctx: dict, period: str | None) -> tuple[bool, str]:
    """Numeric and date input fields are bound (see ``_bind_fields``): a date field only to a date column (rule D3),
    a numeric field never to one."""
    if dtype == "empty":
        return False, "column is empty"
    if getattr(f, "dtype", "number") == "date":
        return (True, "") if dtype in ("date", "none") else (False, f"field is a date, column is {dtype}")
    if dtype not in ("number", "none"):         # none: the table has no records, only its headers
        return False, f"field is numeric, column is {dtype}"
    said = ctx.get("stated", "")       # the table's file name, title lines, metadata: for columns that say nothing
    cc, fc = _money(col) or _money(said), _money(f.header) or ({ctx["currency"]} if ctx.get("currency") else set())
    if cc and fc and cc != fc:
        return False, f"currency {'/'.join(sorted(cc))} != {'/'.join(sorted(fc))}" + (
            f" (the source says '{said}')" if not _money(col) else "")
    if _grain(f.header) and _grain(col) and _grain(f.header) != _grain(col):
        return False, f"column is {_grain(col)}ly, field is {_grain(f.header)}ly"
    if (pf := _period_token(f.header)) and (pc := _period_token(col)) and pf != pc:      # 'Jan' never feeds 'Apr'
        return False, f"column is {col}, field is {f.header}"
    scale = _scale(f.header) if _scale(f.header) != 1 else ctx.get("scale", 1)     # 'Revenue ($000)'
    sc = _scale(col) if _scale(col) != 1 else _scale(said)
    if sc != scale:
        return False, f"scale x{sc} != x{scale}" + (f" (the source says '{said}')" if sc != _scale(col) else "")
    years = years_in(col)
    if years and f.id in ctx.get("rolled", ()) and set(years) <= set(years_in(f.header)):
        return True, ""             # headed like the field's rolled header: its period (rule B)
    if years and period and period not in years:
        return False, f"column is labelled {'/'.join(years)}, not the target period {period}"
    if years and not period and f.period and f.period not in years:
        return False, f"column is labelled {'/'.join(years)}, field is FY{f.period}"
    return True, ""


def keyers(bp: Blueprint, reg: Region, period: str | None):
    """``norm_key`` for the two sides of a region: workbook labels carry the reference year, source data the
    target period; a month axis that wraps from December to January is a fiscal year named by its end year."""
    months = [int(t[-2:]) for t in map(month_token, (r.key for r in reg.rows)) if t]
    start = fiscal_start(months) if reg.semantic.get("axis") == "month" else 1
    ref, raws = bp.period.reference, defaultdict(set)
    for r in reg.rows:
        raws[norm_key(r.key, ref, start)].add(str(r.key).strip().casefold())
    clash = {k for k, v in raws.items() if len(v) > 1}           # 'AA+', 'AA', 'AA-': the raw text tells them apart

    def keyer(year):
        return lambda s: str(s).strip().casefold() if (k := norm_key(s, year, start)) in clash else k
    return keyer(ref), keyer(period or ref)


# --- table <-> region binding ------------------------------------------------------------------------
def _key_overlap(table: Table, col: str, keys: set[str], aliases: dict[str, str], sk) -> float:
    vals = {sk(r.get(col)) for r in table.rows if r.get(col) not in (None, "")}
    vals.discard(None)
    if not vals or not keys:
        return 0.0
    hits = sum(1 for v in vals if v in keys or aliases.get(v) in keys)
    return hits / max(len(keys), 1) * min(1.0, hits / max(len(vals), 1) + 0.5)


def _texts(values) -> list[str]:
    return [str(int(v)) if isinstance(v, float) and v.is_integer() else str(v).strip()
            for v in values if v not in (None, "")]


def _codes(values) -> bool:
    """Account codes (1000, '00123'): integers, each once - a key compared as text, never an amount."""
    v = _texts(values)
    return bool(v) and len(set(v)) == len(v) and all(x.isdigit() for x in v)


def _years(header: str, values) -> bool:
    """A period column (not bound to a field): years only, under a year-like header ('Year', 'FY', 'Fiscal year',
    'Period') or repeated ('2025' on every record). Its records belong to the year they name. Codes 2010..2040: not."""
    v = _texts(values)
    named = re.fullmatch(r"(?:fiscal |financial )?(?:year|yr|fy|period)", norm_text(header).replace("_", " "))
    return bool(v) and all(re.fullmatch(r"(?:19|20)\d\d", x) for x in v) and bool(named or len(set(v)) < len(v))


def _rolled(bp: Blueprint, period: str | None) -> tuple[Blueprint, set]:
    """Rule B: blueprint ``bp`` as a plan for ``period`` labels it, to bind by: a field header or region title that is
    a period label the plan rolls to other months or quarters (``rolled_labels``: 'Jan-26' -> 'Apr-26' under Q2 2026)
    carries its rolled text. Also the (region, field) ids so rolled (their headers name the output's periods)."""
    if not period:
        return bp, set()
    from ..planner.plan import rolled_labels       # the planner's one roller (late: the planner imports this module)
    new, old = rolled_labels(bp, period), {f"{c.sheet}!{c.ref}": str(c.value) for c in bp.cells if c.kind == "s"}

    def moved(text, ref):
        a, b = tokens(text), tokens(new.get(ref)) if new.get(ref) and old.get(ref) == text else []
        return new[ref] if b and [x[2] for x in a] == [y[2] for y in b] and any(
            x[2] != "Y" and x[3] != y[3] for x, y in zip(a, b)) else text
    from ..formulas.references import cell_name
    regions, rolled = [], set()
    for reg in bp.regions:
        fields = [replace(f, header=h) if reg.header_row and f.header and (h := moved(
            f.header, f"{reg.sheet}!{cell_name(reg.header_row, f.col)}")) != f.header else f for f in reg.fields]
        rolled |= {(reg.id, f.id) for f, g in zip(fields, reg.fields) if f is not g}
        ref = next((r for r, t in old.items() if r.rpartition("!")[0] == reg.sheet and t == reg.title), None)
        regions.append(replace(reg, fields=fields, title=moved(reg.title, ref) if ref else reg.title))
    return replace(bp, regions=regions), rolled


def bind(bp: Blueprint, tables: list[Table], period: str | None) -> tuple[list[Binding], list[PlanException]]:
    cal = calibration()
    bp, rolled = _rolled(bp, period)
    excs: list[PlanException] = []
    regs = _bindable_regions(bp)
    best_col: dict[tuple[str, str], tuple[str | None, float]] = {}
    forced_of = {}
    repeated: dict[str, str] = {}
    asked = period or bp.period.reference       # 'tb_FY2025.xlsx', sheet 'FY2025': data of 2025, not of 2026
    pp = parse_period(asked) or (str(asked), "Y", None)
    period = str(pp[0]) if period else period     # 'Q1 2026': the year 2026, its quarter for the names below
    stale = {t.name: named for t in tables if (named := _named_for_another(t.name, pp))}
    excs += [PlanException(f"encoding-{t.name}", "info", "source_encoding", f"data table '{t.name}' is not UTF-8: "
                           "read as Windows-1252", [t.name]) for t in tables if t.encoding == "cp1252"]
    for name, named in stale.items():
        excs.append(PlanException(f"period-table-{name}", "review", "period", f"data table '{name}' is named for "
                                  f"{named}, not the target period {asked}; not bound", [name]))
    for reg in regs:
        wk, sk = keyers(bp, reg, period)
        keys = {wk(r.key) for r in reg.rows}
        aliases = _aliases(bp, reg)
        forced = bp.rules.table_bindings.get(reg.id)
        if forced and forced not in {t.name for t in tables}:      # 'NL01_tb_2026' approved: 'NL01_tb_2027' next year
            like = [t.name for t in tables if t.name not in stale and _unperiod_name(t.name) == _unperiod_name(forced)]
            forced = like[0] if len(like) == 1 else forced
        forced_of[reg.id] = forced
        for t in tables:
            bc, best = None, 0.0
            for col in t.columns if t.name not in stale else []:
                vals = [r.get(col) for r in t.rows]
                if is_numeric_column(vals) and not _codes(vals):
                    v = _texts(vals)
                    if v and all(x.isdigit() for x in v):        # codes, but one repeats: never a key
                        repeated[t.name] = f"; its column '{col}' repeats code {max(v, key=v.count)}"
                    continue
                sc = _key_overlap(t, col, keys, aliases, sk)
                if sc > best:
                    bc, best = col, sc
            empty = not t.rows and t.name not in stale and _headed_like(bp, reg, t)      # no records this period
            if (forced and t.name == forced or empty) and bc is None and t.name not in stale:   # the key's header
                kh = next((norm_header(f.header) for f in reg.fields if f.role == "key" and f.header), None)
                bc = next((c for c in t.columns if kh and norm_header(c) == kh), None)
            if forced:
                best = 1.0 if t.name == forced and bc else 0.0
            elif empty and bc:
                best = 1.0
            best_col[(reg.id, t.name)] = (bc, best)
    scores = [[(best_col[(r.id, t.name)][1] if best_col[(r.id, t.name)][1] >= MIN_TABLE_OVERLAP
                else float("-inf")) for t in tables] for r in regs]
    pinned = _evidence_pins(bp, regs, tables, scores, forced_of, cal["table_margin"])
    for i, j in pinned.items():         # name or header evidence settles a tie: only that pair can bind
        for k in range(len(tables)):
            if k != j:
                scores[i][k] = float("-inf")
        for k in range(len(regs)):
            if k != i:
                scores[k][j] = float("-inf")
    choice = assign(scores)
    bindings: list[Binding] = []
    used_t = set()
    unbound = []
    for i, reg in enumerate(regs):
        j = choice[i]
        if j is None:
            unbound.append(reg)
            continue
        t = tables[j]
        sc = scores[i][j]
        if not forced_of[reg.id] and i not in pinned:
            rivals = [tables[k].name for k in range(len(tables)) if k != j and scores[i][k] != float("-inf")
                      and scores[i][k] >= sc - cal["table_margin"]]
            rivals += [regs[k].id for k in range(len(regs)) if k != i and scores[k][j] != float("-inf")
                       and scores[k][j] >= sc - cal["table_margin"] and not forced_of[regs[k].id]]
            if rivals:
                names = {x.name for x in tables}
                ranked, told = _rank_tables(reg, [t.name] + [x for x in rivals if x in names],
                                            [x for x in regs if x.id in rivals])
                others = [x for x in [t.name] + rivals if x != ranked[0]]
                excs.append(PlanException(f"ambiguous-table-{reg.id}", "review", "ambiguous_binding",
                                          f"region {reg.id} ({reg.sheet}) matches table '{ranked[0]}' "
                                          f"({sc:.0%}) but also {others} almost as well" + (
                                              "" if told else "; nothing in the names tells them apart") +
                                          "; not bound until a table binding is approved", region_id=reg.id,
                                          proposal={"rule": "table_bindings", "region": reg.id, "candidates": ranked}))
                continue
        key_col = best_col[(reg.id, t.name)][0]
        lf = _long_format(reg, t, key_col, keyers(bp, reg, period)[1])
        if lf:
            col, toks, n = lf
            excs.append(PlanException(f"long-format-{reg.id}", "review", "unsupported",
                                      f"data table '{t.name}' is in long format: each key repeats once per period of "
                                      f"its column '{col}' ({', '.join(toks[:4])}{', ...' if len(toks) > 4 else ''}), "
                                      f"and {n} of those periods are columns of {reg.sheet}; long-format sources are "
                                      f"not supported (one record per key, one column per period), so it is not "
                                      f"bound", [t.source], region_id=reg.id))
            continue
        used_t.add(t.name)
        b = Binding(reg.id, t.name, key_col, confidence=round(min(0.99, sc), 3), period=period,
                    evidence=["approved table binding" if forced_of[reg.id] else
                              f"no records, headed like {reg.sheet}" if not t.rows else
                              f"key column '{key_col}' overlaps {sc:.0%} of region keys"])
        _bind_fields(bp, reg, t, b, period, excs, {fid for rid, fid in rolled if rid == reg.id})
        bindings.append(b)
        if not t.rows and bp.rules.region_policies.get(reg.id, {}).get("empty") != "allowed":
            excs.append(PlanException(f"empty-{reg.id}", "review", "empty_source",
                                      f"data table '{t.name}' has no records: every record of the region would be "
                                      "absent", [t.source], region_id=reg.id,
                                      proposal={"rule": "region_policies.empty", "region": reg.id, "empty": "allowed"}))
    spare = [t for t in tables if t.name not in used_t and t.name not in stale]  # none: its values stay, approved
    for reg in unbound:                 # a table headed exactly like the region, but with too few known keys
        like = [t.name for t in spare if _headed_like(bp, reg, t)]
        excs.append(PlanException(f"unbound-{reg.id}", "review", "unbound_region",
                                  f"no data source matches region {reg.id} ({reg.sheet}); its inputs are missing" + (
                                      f" (table '{like[0]}' has its columns, but few of its keys)" if len(like) == 1
                                      else ""), [f"{reg.sheet}!R{reg.first_row}:R{reg.last_row}"], region_id=reg.id,
                                  proposal={"rule": "table_bindings", "region": reg.id, "table": like[0]}
                                  if len(like) == 1 else None if spare else      # no table left that could feed it:
                                  {"rule": "region_policies.source", "region": reg.id, "source": "none"}))
    for t in tables:
        if t.name not in used_t:
            excs.append(PlanException(f"unused-table-{t.name}", "review", "unbound_table",
                                      f"data table '{t.name}' ({len(t.rows)} records) is not bound to any region; "
                                      f"records quarantined{repeated.get(t.name, '')}", [t.source]))
    return bindings, excs


_QUARTER_OF = {m: (m - 1) // 3 + 1 for m in range(1, 13)}


def _named_for_another(name: str, pp: tuple) -> str | None:
    """What a table's name says its period is, if that is not the target period ``pp`` (``parse_period``), compared
    at the target's grain: a year names another year; a quarter or a month another quarter or month of the target's
    ('sales_q2_2026' for Q1 2026; 'tb_jan_2026' for Q1 2026 is the target's). Its periods are the grammar's
    (``period_tokens``: 'tb_202603', 'tb_03_2026', 'TB 2026.03' name March 2026), and a month word standing alone."""
    toks = period_tokens(name.split("@FY")[0])
    ys = list(dict.fromkeys([*name_years(name), *(str(y) for _a, _b, y, _k, _i in toks)]))
    words = _name_tokens(name.split("@FY")[0])
    months = sorted({i for *_y, k, i in toks if k == "M"} | {k + 1 for k, n in enumerate(MONTHS) if n[:3] in words})
    quarters = sorted({i for *_y, k, i in toks if k == "Q"} | {int(q[1]) for q in words if re.fullmatch(r"q[1-4]", q)})
    label = " ".join([*(f"Q{q}" for q in quarters), *(MONTHS[m - 1][:3].title() for m in months), "/".join(ys)]).strip()
    year, kind, idx = pp
    other = ys and str(year) not in ys or kind == "Q" and (quarters and idx not in quarters or not quarters and months
                                                           and not any(_QUARTER_OF[m] == idx for m in months)) or \
        kind == "M" and (months and idx not in months or not months and quarters and _QUARTER_OF[idx] not in quarters)
    return label if other else None


def _unperiod_name(name: str) -> str:
    """A table's name without its period: 'NL01_tb_2026', 'NL01_tb_FY27', 'tb_jan_2026' -> 'nl01tb', 'tb'."""
    t = re.sub(rf"(?<![a-z0-9])(?:fy|cy)?'?(?:19|20)?\d\d(?![a-z0-9])|(?<!\d)(?:19|20)\d\d(?!\d)|"
               rf"(?<![a-z])(?:{_MONTH_WORD.pattern})(?![a-z])|(?<![a-z])(?:q[1-4]|h[12])(?![a-z0-9])", " ",
               str(name).casefold().replace("_", " "))
    return re.sub(r"[^a-z0-9]+", "", t)


_MONTH_WORD = re.compile(_MON)


def _name_tokens(text) -> set[str]:
    """The tokens of a name: split on non-letters and letter/digit boundaries, lowercased; months as their first
    three letters, quarters 'q1'..'q4'; numbers (years) set aside; other words kept ('uk_ltd_dec2026' -> uk, ltd,
    dec). A two-letter word ('uk') counts only where it matches."""
    t = str(text or "").lower()
    out = {"q" + q for q in re.findall(r"(?<![a-z])q([1-4])(?!\d)", t)}
    return out | {w[:3] if _MONTH_WORD.fullmatch(w) else w for w in re.findall(r"[a-z]+", t) if len(w) > 1}


def _region_tokens(reg: Region) -> set[str]:
    """A region's name tokens: its sheet's and its title's; a title naming months or quarters overrides the sheet's
    (a sheet 'Jan' titled 'TB Apr 2026' after a roll: rule B)."""
    sheet, title = _name_tokens(reg.sheet), _name_tokens(reg.title)
    sub = {w for w in sheet | title if _MONTH_WORD.fullmatch(w) or re.fullmatch(r"q[1-4]", w)}
    return (sheet - sub if title & sub else sheet) | title


def _distinguishing(regs: list[Region]) -> dict[str, set[str]]:
    """Region id -> its name tokens that no other of ``regs`` has ('jan' among Jan, Feb, Mar)."""
    toks = {r.id: _region_tokens(r) for r in regs}
    return {r.id: toks[r.id] - set().union(*(toks[o.id] for o in regs if o.id != r.id)) for r in regs}


def _rank_tables(reg: Region, names: list[str], rivals: list[Region]) -> tuple[list[str], bool]:
    """Candidate tables of a region, by name evidence (tokens only it has among ``rivals``), then name similarity,
    then name, never by position; and whether any name has more evidence than another (similarity is none)."""
    own = _distinguishing([reg] + rivals)[reg.id]
    stem = " ".join(sorted(_region_tokens(reg)))

    def key(n):
        return (-len(_name_tokens(n) & own), -SequenceMatcher(None, " ".join(sorted(_name_tokens(n))), stem).ratio())

    ranked = sorted(names, key=lambda n: (key(n), n))
    return ranked, len({key(n)[0] for n in ranked}) > 1


def _evidence_pins(bp: Blueprint, regs: list[Region], tables: list[Table], scores, forced_of,
                   margin: float) -> dict[int, int]:
    """Region i -> table j where regions tie for tables in key overlap and exact evidence, unique both ways, settles
    it: the table is named as the region's sheet ('north_ltd' / 'North Ltd'), or it alone has every value header of
    the region ('Actual' / 'Budget' side by side). The table must be a near-best match of the region; two tables
    tying for one region alone (a copy) stay ambiguous."""
    held = set(forced_of.values())
    near = {(i, j) for i in range(len(regs)) for j in range(len(tables)) if scores[i][j] != float("-inf")
            and not forced_of[regs[i].id] and tables[j].name not in held and scores[i][j] >= max(scores[i]) - margin}
    pins: dict[int, int] = {}
    tied = {j: [i for i, c in near if c == j] for j in range(len(tables))}

    def named(i, j):        # the table shares a token only region i has among the regions tied for it
        own = _distinguishing([regs[k] for k in tied[j]])
        tt = _name_tokens(tables[j].name)
        return bool(tt & own[regs[i].id]) and not any(tt & own[regs[k].id] for k in tied[j] if k != i)

    for evidence in (named, lambda i, j: _headed_like(bp, regs[i], tables[j], inputs_only=True)):
        pairs = {(i, j) for i, j in near if i not in pins and j not in pins.values() and evidence(i, j)}
        for i, j in pairs:              # a tie between regions for the table (not two copies of one source)
            if sum(1 for a, c in pairs if a == i or c == j) == 1 and any(a != i and c == j for a, c in near):
                pins[i] = j
    return pins


def _headed_like(bp: Blueprint, reg: Region, t: Table, inputs_only: bool = False) -> bool:
    """Every numeric input of the region (and, unless ``inputs_only``, its key) has a column of the same header."""
    ref = bp.period.reference
    cols = {norm_header(_fold(c, ref)) for c in t.columns} | {norm_header(_fold(c, str(int(ref) + 1)))
                                                              for c in t.columns if str(ref).isdigit()}
    heads = [f.header for f in reg.fields if f.role == "input" and f.dtype == "number" or (
        f.role == "key" and not inputs_only)]
    return bool(heads) and all(h and norm_header(_fold(h, ref)) in cols for h in heads)


def _long_format(reg: Region, t: Table, key_col: str | None, sk) -> tuple[str, list[str], int] | None:
    """(column, its periods, how many are the region's columns) when records repeating one key are told apart by a
    column of periods that name the region's value columns: 'Sales, Jan, 100' for a workbook with Jan..Dec."""
    heads = {_period_token(f.header) for f in reg.fields if f.role == "input"} - {None}
    if len(heads) < 2 or key_col is None:
        return None
    groups = defaultdict(list)
    for r in t.rows:
        if (k := sk(r.get(key_col))) is not None:
            groups[k].append(r)
    dups = [rs for rs in groups.values() if len(rs) > 1]
    for c in t.columns if dups else ():
        toks = [[_period_token(r.get(c)) for r in rs] for rs in dups]
        if c != key_col and all(None not in ts and len(set(ts)) == len(ts) for ts in toks):
            seen = sorted({x for ts in toks for x in ts})
            if len(set(seen) & heads) >= 2:
                return c, [str(r.get(c)) for r in dups[0]], len(set(seen) & heads)
    return None


def _bind_fields(bp: Blueprint, reg: Region, t: Table, b: Binding, period: str | None, excs,
                 rolled: set = frozenset()) -> None:
    """``rolled``: the fields whose headers are rolled period labels (rule B): compared at the target period."""
    cal = calibration()
    rules = bp.rules.field_bindings.get(reg.id, {})
    ctx = {**region_context(reg), "stated": t.stated, "rolled": rolled}

    def ref_of(g):          # the year a field's header is written for
        return period if g.id in rolled and period else bp.period.reference
    dtypes = {c: column_dtype([r.get(c) for r in t.rows]) if t.rows else "none" for c in t.columns}   # none: 0 records
    taken: set[str] = {b.key_column}
    # group column: text column whose values overlap the region's categories
    if reg.group_field:
        groups = {norm_key(r.group) for r in reg.rows if r.group}
        cands = []
        for c in t.columns:
            if c in taken or dtypes[c] != "text":
                continue
            vals = {norm_key(r.get(c)) for r in t.rows if r.get(c)}
            vals.discard(None)
            if vals:
                cands.append((len(vals & groups) / len(vals), c))
        cands.sort(key=lambda x: (-x[0], x[1]))
        gh = next((norm_header(f.header) for f in reg.fields if f.id == reg.group_field and f.header), None)
        if rules.get(reg.group_field):
            b.group_column = rules[reg.group_field]
            b.evidence.append(f"group '{reg.group_field}' <- '{b.group_column}' (approved binding)")
        elif not t.rows and (hc := next((c for c in t.columns if c not in taken and norm_header(c) == gh), None)):
            b.group_column = hc
            b.evidence.append(f"group '{reg.group_field}' <- '{hc}' (header)")
        elif cands and cands[0][0] >= 0.5:
            if len(cands) > 1 and cands[1][0] >= cands[0][0] - cal["margin"]:
                excs.append(PlanException(f"ambiguous-group-{reg.id}", "review", "ambiguous_binding",
                                          f"category field '{reg.group_field}' of {reg.id} could come from "
                                          f"'{cands[0][1]}' or '{cands[1][1]}'", region_id=reg.id,
                                          proposal={"rule": "field_bindings", "field": reg.group_field,
                                                    "candidates": [cands[0][1], cands[1][1]]}))
            else:
                b.group_column = cands[0][1]
                b.evidence.append(f"group '{reg.group_field}' <- '{b.group_column}' "
                                  f"({cands[0][0]:.0%} category overlap)")
        if b.group_column:
            taken.add(b.group_column)
    inputs = [f for f in reg.fields if f.role == "input"]
    for f in inputs:
        if f.dtype not in ("number", "date"):
            excs.append(PlanException(f"unsupported-field-{reg.id}-{f.id}", "review", "unsupported",
                                      f"input field '{f.header or f.id}' of {reg.id} holds {f.dtype} values; only "
                                      "numeric and date inputs are filled from data, so it is not bound",
                                      region_id=reg.id))
    inputs = [f for f in inputs if f.dtype in ("number", "date")]
    ign = bp.rules.ignore_columns
    free = [c for c in t.columns if c not in taken and dtypes[c] in ("text", "none") and c not in ign.get("*", [])
            + ign.get(t.name.split("@FY")[0], [])]
    for f in reg.fields:            # a record's name beside its code key: filled on new records, compared on others
        if f.role == "label":
            cands = sorted(((header_similarity(f.header, c), c) for c in free), reverse=True)
            if rules.get(f.id) in t.columns:
                b.label_columns[f.id] = rules[f.id]
            elif cands and cands[0][0] >= cal["auto_accept"] and (len(cands) < 2 or cands[1][0] < cands[0][0]):
                b.label_columns[f.id] = cands[0][1]
    taken |= set(b.label_columns.values())
    shared = defaultdict(list)          # an approved column read by several fields (or already the key/label/group)
    for f in inputs:
        if f.id in rules:
            shared[rules[f.id]].append(f.id)
    for f in inputs:
        if f.id in rules:
            if len(shared[rules[f.id]]) > 1 or rules[f.id] in taken:
                excs.append(PlanException(f"binding-conflict-{reg.id}-{f.id}", "review", "conflict",
                                          f"approved binding {f.id} <- '{rules[f.id]}', but that column is also "
                                          f"bound to {[x for x in shared[rules[f.id]] if x != f.id] or 'the key, a label or the category'}"
                                          "; a source column feeds one field, so it is not bound", region_id=reg.id))
                continue
            if rules[f.id] not in t.columns:
                excs.append(PlanException(f"binding-missing-{reg.id}-{f.id}", "review", "missing_field",
                                          f"approved binding {f.id} <- '{rules[f.id]}' but the column is absent",
                                          region_id=reg.id))
                continue
            ok, why = compatible(f, rules[f.id], dtypes[rules[f.id]], ctx, period or bp.period.reference)
            cy = _fold(rules[f.id], period or bp.period.reference)
            hs = {g.id: header_similarity(_fold(g.header or g.id, ref_of(g)), cy) for g in inputs}
            if ok and hs[f.id] < 1 and (crossed := next((g for g in inputs if hs[g.id] == 1), None)):
                ok, why = False, f"the column is labelled like field '{crossed.header or crossed.id}'"
            if not ok:         # an approval settles the choice between candidates, not scale, unit, period or label
                excs.append(PlanException(f"binding-period-{reg.id}-{f.id}", "review",
                                          "period" if why.startswith("column is labelled") else "incompatible_binding",
                                          f"approved binding {f.id} <- '{rules[f.id]}', but {why}", region_id=reg.id))
                continue
            b.field_map[f.id] = rules[f.id]
            taken.add(rules[f.id])
            b.evidence.append(f"{f.id} <- '{rules[f.id]}' (approved binding)")
    free_f = [f for f in inputs if f.id not in b.field_map]
    above = {}                  # a field headed by a date ('05-Jan'): never another date's column
    for c in bp.cells:          # its header: the nearest typed date or text above the region in its column
        if c.sheet == reg.sheet and c.row < (reg.header_row or reg.first_row) + (reg.header_row is not None) and \
                c.kind in ("d", "s") and c.value is not None and c.row > above.get(c.col, (0, None))[0]:
            above[c.col] = (c.row, str(c.value)[:10] if c.kind == "d" else None)
    dated = {col: d for col, (_r, d) in above.items() if d}
    free_c = [c for c in t.columns if c not in taken]
    score: list[list[float]] = []
    raw: list[list[float]] = []          # compatible similarity, NOT threshold-filtered (rivals come from here)
    why: dict[tuple[str, str], str] = {}
    eps = 1e-9
    for f in free_f:
        row, rrow = [], []
        for c in free_c:
            ok, reason = compatible(f, c, dtypes[c], ctx, period)
            if not ok:
                why[(f.id, c)] = reason
                row.append(float("-inf"))
                rrow.append(float("-inf"))
                continue
            ref, cy = ref_of(f), _fold(c, period or bp.period.reference)     # 'FY2025' ~ '2026'
            hs = [_fold(h or "", ref) for h in (f.header, f.id)]
            hs = hs if re.search(r"@[yp]|\d\d", cy) else [h.replace("@y", "") for h in hs]   # 'Actual': this period's
            sc = max(header_similarity(h, cy) for h in hs)
            rrow.append(sc)
            row.append(sc if sc >= cal["auto_accept"] else float("-inf"))
            if sc < cal["auto_accept"]:
                why[(f.id, c)] = f"header evidence {sc:.2f} below auto-accept {cal['auto_accept']:.2f}"
        score.append(row)
        raw.append(rrow)
    choice = assign(score)
    proposals = {}
    for i, f in enumerate(free_f):
        j = choice[i]
        compat = [c for k, c in enumerate(free_c) if not why.get((f.id, c), "").startswith(("field is", "currency",
                                                                                           "scale", "column is"))
                  and not (f.col in dated and _header_dates(c) and dated[f.col] not in _header_dates(c))]
        if j is None:
            proposals[f.id] = compat
            continue
        c, sc = free_c[j], score[i][j]
        rivals = []
        for k, c2 in enumerate(free_c):
            if k == j or raw[i][k] == float("-inf") or raw[i][k] < sc - cal["margin"] - eps:
                continue
            owner = next((ii for ii, jj in enumerate(choice) if jj == k), None)
            if owner is not None and raw[owner][k] >= raw[i][k] + cal["margin"] - eps:
                continue        # c2 clearly belongs to another field
            rivals.append(c2)
        for ii, f2 in enumerate(free_f):
            if ii != i and raw[ii][j] != float("-inf") and raw[ii][j] >= sc - cal["margin"] - eps:
                if choice[ii] is None or raw[ii][choice[ii]] < raw[ii][j] + cal["margin"] - eps:
                    rivals.append(f"field {f2.id}")
        if rivals:
            excs.append(PlanException(f"ambiguous-field-{reg.id}-{f.id}", "review", "ambiguous_binding",
                                      f"field '{f.header or f.id}' of {reg.id}: '{c}' and {rivals} are equally "
                                      "plausible; not bound until a field binding is approved", region_id=reg.id,
                                      proposal={"rule": "field_bindings", "field": f.id,
                                                "candidates": [c] + [r for r in rivals if not r.startswith("field ")]}))
            proposals[f.id] = None
            continue
        b.field_map[f.id] = c
        b.evidence.append(f"{f.id} <- '{c}' (header similarity {sc:.2f}; type/currency/scale/period compatible)")
    bound = set(b.field_map.values())
    for fid, cs in proposals.items():
        if cs is not None:
            proposals[fid] = [c for c in cs if c not in bound]
    # not reported: the data feeds other fields of the region and has no numeric column to spare (Jan..Mar of a
    # Jan..Dec workbook); never when it feeds none (a wrong file) or a column is left (another currency, a header)
    spare = [c for c in t.columns if dtypes[c] == "number" and c not in bound and c not in taken]
    unreported = {fid for fid, cs in proposals.items() if cs == []} if bound and not spare else set()
    sole = defaultdict(list)            # 'Amount' the only candidate of Jan..Dec: it can feed one of them at most
    for fid, cs in proposals.items():
        if cs is not None and len(cs) == 1:
            sole[cs[0]].append(fid)
    for fid, cs in proposals.items():
        if cs is not None:
            proposals[fid] = [c for c in cs if len(sole[c]) < 2]
    for f in inputs:
        if f.id in b.field_map or proposals.get(f.id, []) is None:
            continue
        cands = proposals.get(f.id, [])
        reasons = {c: why[(f.id, c)] for c in free_c if (f.id, c) in why}
        # the data has no column that could hold the field (Apr..Dec of a YTD source): an approved null policy
        # reads it as null on every record (no column: field_map None), so the policy decides; else review
        none = f.id in unreported and f.id not in rules
        if none and (f.null_policy == "zero" or f.null_policy == "default" and f.default is not None):
            b.field_map[f.id] = None
            b.evidence.append(f"{f.id}: no column in the data; null on every record (approved null_policy "
                              f"{f.null_policy})")
            continue
        excs.append(PlanException(f"unbound-field-{reg.id}-{f.id}", "review", "missing_field",
                                  f"no source column has enough evidence for field '{f.header or f.id}' in region "
                                  f"{reg.id}; values unknown" + (f" (candidates: {cands})" if cands else "") + (
                                      "; the data has no column for it: approve a null policy to treat it as not "
                                      "reported" if none else ""),
                                  region_id=reg.id, proposal={"rule": "region_policies.fields", "region": reg.id,
                                                              "fields": {f.id: {"null_policy": "zero"}}, "field": f.id,
                                                              "candidates": [], "rejected": reasons} if none else
                                  {"rule": "field_bindings", "field": f.id, "candidates": cands, "rejected": reasons}))
    # identity (composite keys)
    ident = identity_fields(bp, reg)
    b.identity = ident
    for fid in ident:
        if fid == "key":
            b.key_columns["key"] = b.key_column
        elif fid == reg.group_field:
            if b.group_column:
                b.key_columns[fid] = b.group_column
        elif fid in rules and rules[fid] in t.columns:
            b.key_columns[fid] = rules[fid]
        elif fid in b.label_columns:                      # 'Invoice': the record's name, and part of its identity
            b.key_columns[fid] = b.label_columns[fid]
        else:
            fs = next((x for x in reg.fields if x.id == fid), None)
            cands = sorted(((header_similarity(fs.header if fs else fid, c), c) for c in t.columns
                            if c not in taken and dtypes[c] in ("text", "number")), reverse=True)
            if cands and cands[0][0] >= cal["auto_accept"] and (len(cands) < 2 or
                                                                 cands[1][0] < cands[0][0] - cal["margin"]):
                b.key_columns[fid] = cands[0][1]
    used = taken | set(b.field_map.values()) | set(b.key_columns.values())
    b.period_columns = [c for c in t.columns if c not in used and _years(c, [r.get(c) for r in t.rows])]
    missing_ident = [fid for fid in ident if fid not in b.key_columns]
    if missing_ident:
        fs = next((x for x in reg.fields if x.id == missing_ident[0]), None)
        cands = [c for sc, c in sorted(((header_similarity(fs.header if fs else missing_ident[0], c), c)
                                        for c in t.columns if c not in used and dtypes[c] in ("text", "number")),
                                       key=lambda x: -x[0]) if sc > 0]
        excs.append(PlanException(f"identity-{reg.id}", "review", "missing_field",
                                  f"records of {reg.id} are identified by {ident}, but the data has no column for "
                                  f"{missing_ident}; records cannot be matched safely", region_id=reg.id,
                                  proposal={"rule": "field_bindings", "region": reg.id, "field": missing_ident[0],
                                            "candidates": cands}))
    # an approved binding that nothing here reads is refused, never silently dropped
    honoured = {f.id for f in inputs} | set(b.label_columns) | set(ident) | (
        {reg.group_field} if reg.group_field and rules.get(reg.group_field) else set())
    for fid, col in rules.items():
        if fid in honoured:
            continue
        fs = next((x for x in reg.fields if x.id == fid), None)
        why = ("the column is absent" if col not in t.columns else "it is a comparative column: comparatives are filled from data of their own period (plan history), "
               "under a historical policy" if fs is not None and fs.role == "historical" else
               f"only numeric inputs are filled from data ('{fs.header or fid}' holds {fs.dtype} values)"
               if fs is not None and fs.role == "input" else
               f"field '{fid}' is not an input of {reg.id}" if fs is not None else f"{reg.id} has no field '{fid}'")
        excs.append(PlanException(f"binding-unused-{reg.id}-{fid}", "review", "incompatible_binding",
                                  f"approved binding {fid} <- '{col}' cannot be honoured: {why}", region_id=reg.id))


def identity_fields(bp: Blueprint, reg: Region) -> list[str]:
    """Fields that identify a record: an approved rule, else the key, else (group, key) if keys repeat."""
    rule = bp.rules.key_fields.get(reg.id)
    if rule:
        return list(rule)
    wk = keyers(bp, reg, None)[0]
    keys = [wk(r.key) for r in reg.rows]
    if len(set(keys)) == len(keys) or not reg.group_field:
        return ["key"]
    return [reg.group_field, "key"]


def _row_identity(reg: Region, rr: RegionRow, ident: list[str], model_values: dict, wk) -> str | None:
    parts = [wk(rr.key if fid == "key" else rr.group if fid == reg.group_field else model_values.get((rr.row, fid)))
             for fid in ident]
    return None if any(p is None for p in parts) else " | ".join(parts)


def match_records(bp: Blueprint, tables: list[Table], bindings: list[Binding], policy: str,
                  model=None) -> tuple[list[RegionMapping], list[LedgerEntry], list[PlanException]]:
    excs: list[PlanException] = []
    ledger: list[LedgerEntry] = []
    tmap = {t.name: t for t in tables}
    bmap = {b.region_id: b for b in bindings}
    out: list[RegionMapping] = []
    for reg in _bindable_regions(bp):
        b = bmap.get(reg.id)
        rm = RegionMapping(reg, b)
        out.append(rm)
        if b is None:
            rm.absent = list(reg.rows)
            continue
        t = tmap[b.table]
        year = b.period or bp.period.reference
        wk, sk = keyers(bp, reg, b.period)
        ignore = {sk(k) for k in bp.rules.ignore_keys}
        ctx = region_context(reg)
        fields = {f.id: f for f in reg.fields}
        pct = {f.id for f in reg.fields if f.unit == "percent"}
        pts = {f.id for f in reg.fields if f.unit != "percent" and (    # 'Rate (%)', '0.00"%"', '0.00\%': points
            _PCT_WORD.search(f.header or "") or "%" in (f.number_format or ""))}
        hun = {fid for fid, col in b.field_map.items() if fid in pct and _PCT_WORD.search(col)}   # 'Margin (%)': 80
        want = {fid: column_rules(ctx["currency"], [r.get(col) for r in t.rows], t.decimal_comma, fid in pct,
                                  fid in pts, fid in hun)
                for fid, col in b.field_map.items()}         # (currency|False, mark); '20%' beside '0.4' by value
        mixed = {(fid, line) for fid, col in b.field_map.items() if mixed_percent([r.get(col) for r in t.rows])
                 for line in t.lines}           # (field, line) of a column mixing '20%' with bare numbers
        dated = {fid for fid in b.field_map if fields[fid].dtype == "date"}
        order = _date_order(bp, reg, t, b, dated, excs) if dated else None
        ident = b.identity or ["key"]
        extra_vals = {}
        if model is not None:
            for fid in ident:
                fs = next((x for x in reg.fields if x.id == fid), None)
                if fs is not None and fid not in ("key", reg.group_field):
                    for rr in reg.rows:
                        ci = model.get(reg.sheet, rr.row, fs.col)
                        extra_vals[(rr.row, fid)] = None if ci is None else ci.value
        by_key: dict[str, RegionRow] = {}
        dup_rows: dict[str, list[RegionRow]] = {}
        for rr in reg.rows:
            k = _row_identity(reg, rr, ident, extra_vals, wk)
            if k is None:
                rm.unaddressable.append(rr)
                continue
            if k in by_key or k in dup_rows:
                dup_rows.setdefault(k, [by_key.pop(k)] if k in by_key else []).append(rr)
            else:
                by_key[k] = rr
        tell = _telling_fields(reg, ident, model, wk, extra_vals) if dup_rows else None
        for k, rows in dup_rows.items():
            rm.unaddressable += rows
            excs.append(PlanException(f"dup-target-{reg.id}-{k}", "review", "ambiguous_target",
                                      f"{len(rows)} rows of {reg.sheet} share the identity '{k}' "
                                      f"(rows {[r.row for r in rows]}); they are never filled by key until a "
                                      f"composite key rule (key_fields) distinguishes them",
                                      [f"{reg.sheet}!R{r.row}" for r in rows], region_id=reg.id,
                                      proposal={"rule": "key_fields", "region": reg.id, "key_fields": tell}
                                      if tell else None))
        aliases = _aliases(bp, reg)
        group_by_norm = {wk(r.group): r.group for r in reg.rows if r.group}
        pol = bp.rules.region_policies.get(reg.id, {})
        runs = [g for g, _ in itertools.groupby(wk(r.group) for r in reg.rows)]      # blocks: each group once
        positional = len(set(runs)) > 1 and len(runs) == len(set(runs)) or any(
            s.kind == "subtotal" for s in reg.summaries) or any(g.source_region == reg.id and g.filter_values
                                                                for g in bp.regions)
        key_pos = ident.index("key") if "key" in ident else None
        no_col = [fid for fid in ident if not b.key_columns.get(fid)]       # reported once (identity-...)
        by_row = {}         # (field, line) -> (currency|False, mark) where the field's cells differ in format by row
        hun_rows = set()    # (field, line) read as percentage points of a %-formatted row
        for fid, col in b.field_map.items() if model is not None else ():
            fmt = {rr.row: unit_from_format(ci.number_format) == "percent" for rr in reg.rows
                   if (ci := model.get(reg.sheet, rr.row, fields[fid].col)) is not None}
            if len(set(fmt.values())) < 2:
                continue        # one format for every row: the column's rule (``want``) reads them all
            # a Parameter/Value table: '7.25%' feeds the %-formatted row, '250000' a number row
            cls = {}
            for row, line in zip(t.rows, t.lines):
                parts = [sk(row.get(b.key_columns.get(g))) if b.key_columns.get(g) else None for g in ident]
                rr = None if None in parts else by_key.get(" | ".join(parts))
                if rr is not None and rr.row in fmt:
                    cls.setdefault(fmt[rr.row], []).append((line, row.get(col)))
            for c, items in cls.items():
                headed = c and bool(_PCT_WORD.search(col))          # 'Value (%)': 7.25 into a % row is 0.0725
                rule = column_rules(ctx["currency"], [v for _l, v in items], t.decimal_comma, c, fid in pts, headed)
                by_row.update({(fid, line): rule for line, _v in items})
                mixed.difference_update((fid, line) for line, _v in items)          # its rows' own values decide
                mixed.update((fid, line) for line, _v in items if mixed_percent([v for _l, v in items]))
                hun_rows.update((fid, line) for line, _v in items if headed)
        for fid, col in b.field_map.items():        # one review for a column none of whose values can be read
            why = want[fid][0] is False and not any(k[0] == fid for k in by_row) and unclear(
                [r.get(col) for r in t.rows], fid in pct, fid in pts, fid in hun)
            if why:             # (no reason for a column of blanks)
                excs.append(PlanException(f"unclear-{reg.id}-{fid}", "review", "invalid_value",
                                          f"source column '{col}' of {t.name} cannot be read into "
                                          f"'{fields[fid].header or fid}' of {reg.sheet}: {why}; its values are "
                                          "left unknown", [t.name], region_id=reg.id))
        keyless = []
        relabels = []           # (record, label field, new, old)
        for row, line in zip(t.rows, t.lines):
            raw_key = row.get(b.key_column)
            parts = [sk(row.get(b.key_columns.get(fid))) if b.key_columns.get(fid) else None for fid in ident]
            ident_key = None if any(p is None for p in parts) else " | ".join(parts)
            m = RecordMatch(t.name, line, raw_key, ident_key)
            for fid, col in b.field_map.items():
                if fid in dated:            # rule D: the calendar date; as a serial number in values
                    d, st = read_date(row.get(col), order)
                    m.values[fid], m.value_status[fid] = (None if d is None else _serial(d, model)), st
                    m.dates[fid], m.raw_values[fid] = d, row.get(col)
                    continue
                cur_want, mark = by_row.get((fid, line), want[fid])
                v, st, cur = parse_number(row.get(col), mark)
                v = v.scaleb(2) if fid in pts and v is not None and "%" in str(row.get(col)) else v    # 7.5% -> 7.5
                hundredths = (fid, line) in hun_rows if (fid, line) in by_row else fid in hun
                v = v.scaleb(-2) if hundredths and v is not None and "%" not in str(row.get(col)) else v   # 80 -> 0.8
                if st != "null" and (cur_want is False or (cur and cur != cur_want)):   # not the region's currency
                    v, st = None, "invalid"
                elif (fid, line) in mixed and v and "%" not in str(row.get(col)):  # '0.4' beside '20%': 40% or 0.4%?
                    v, st = None, "invalid"
                m.values[fid], m.value_status[fid] = v, st
                m.raw_values[fid] = row.get(col)
            m.labels = {fid: row.get(col) for fid, col in b.label_columns.items()}
            if b.group_column:
                g = row.get(b.group_column)
                m.group = group_by_norm.get(sk(g), str(g) if g is not None else None)
                m.raw_group = g
            rm.matches.append(m)
            if line in t.malformed:
                m.status, m.note = "quarantined", f"malformed record: {t.malformed[line]}"
                excs.append(PlanException(f"malformed-{t.name}-{line}", "review", "malformed_record",
                                          f"{t.name} line {line}: {t.malformed[line]}; record quarantined",
                                          [f"{t.name}:{line}"], region_id=reg.id))
                continue
            off = [c for c in b.period_columns if _texts([row.get(c)]) != [str(year)]]
            if off:
                m.status, m.note = "quarantined", f"{off[0]} {row.get(off[0])!r} is not {year}"
                excs.append(PlanException(f"period-{t.name}-{line}", "review", "period",
                                          f"{t.name} line {line} is dated {off[0]} {row.get(off[0])!r}, not the "
                                          f"target period {year}; its data is never placed under a {year} label",
                                          [f"{t.name}:{line}"], region_id=reg.id))
                continue
            if m.key is None and no_col:
                m.status, m.note = "quarantined", f"the data has no column for identity field(s) {no_col}"
                continue
            if m.key is None and _blank(raw_key) and None in ignore:          # approved: ignore_keys [""]
                m.status, m.note = "ignored", "blank key listed in approved ignore rules"
                continue
            if m.key is None:
                m.status, m.note = "quarantined", "record has no (complete) key value"
                excs.append(PlanException(f"nokey-{t.name}-{line}", "review", "malformed_record",
                                          f"{t.name} line {line} has no value for its key "
                                          f"({', '.join(c for c in b.key_columns.values() if c)}); quarantined",
                                          [f"{t.name}:{line}"], region_id=reg.id))
                keyless.append((m, excs[-1]))
                continue
            if sk(raw_key) in ignore:
                m.status, m.note = "ignored", "key listed in approved ignore rules"
                continue
            if m.key in by_key:
                m.status, m.target, m.via = "mapped", by_key[m.key], "exact"
            elif key_pos is not None and aliases.get(parts[key_pos]):
                alt = list(parts)
                alt[key_pos] = aliases[parts[key_pos]]
                ak = " | ".join(alt)
                if ak in by_key:
                    m.status, m.target, m.via = "mapped", by_key[ak], "alias"
            if m.status == "unmatched" and m.key in dup_rows:
                m.status, m.note = "conflict", "identity matches several workbook rows"
            if m.status == "mapped" and b.group_column and wk(m.group) != wk(m.target.group):
                rc = pol.get("reclassify", {})
                held = ("it has no category in the data" if wk(m.group) is None else    # '-', '?', blank
                        f"'{m.group}' is not a category of {reg.sheet}" if wk(m.group) not in group_by_norm else
                        "its category is set by position (group blocks, subtotals or filtered statements); moving a "
                        "row between groups is not supported" if positional else None)
                if not held and str(raw_key) in rc and wk(rc[str(raw_key)]) == wk(m.group):
                    m.note = "reclassified (approved)"
                else:
                    m.status, m.note = "quarantined", f"reclassified from '{m.target.group}' to '{m.group}'"
                    excs.append(PlanException(
                        f"reclass-{reg.id}-{m.key}", "review", "reclassified",
                        f"'{m.raw_key}' is '{m.target.group}' in {reg.sheet} but '{m.group}' in the data; "
                        f"{held or 'not written until the transfer is approved'}", [f"{t.name}:{m.line}"],
                        region_id=reg.id, proposal=None if held else {
                            "rule": "region_policies.reclassify", "region": reg.id,
                            "reclassify": {str(raw_key): m.group}}))
            for fid, text in m.labels.items() if m.status == "mapped" and model is not None else ():
                ci = model.get(reg.sheet, m.target.row, fields[fid].col)      # a bound label is data, like an input
                if norm_text(text or "") != norm_text("" if ci is None else ci.value or ""):
                    relabels.append((m, fid, text, None if ci is None else ci.value))
        _points_or_fractions(reg, rm, b, model, t, excs)
        for m, e in keyless:            # ',153098' under the accounts: an unlabelled total line
            if _blank(m.raw_key) and _sums_the_rest(m, rm.matches):
                e.message += "; its values are the sum of the other records (an unlabelled total)"
                e.proposal = {"rule": "ignore_keys", "ignore_keys": [""]}
        # duplicates / many-to-one
        targets: dict[int, list[RecordMatch]] = {}
        for m in rm.matches:
            if m.status == "mapped":
                targets.setdefault(m.target.row, []).append(m)
        for row, ms in targets.items():
            if len(ms) < 2:
                continue
            if pol.get("duplicates") == "sum":
                for m in ms:
                    m.status, m.note = "aggregated", f"{len(ms)} records summed into '{m.target.key}' (approved)"
            else:
                for m in ms:
                    m.status, m.note = "conflict", f"{len(ms)} records map to '{m.target.key}'"
                rm.conflicted.append(ms[0].target)
                per = _period_column(t, b, ms)
                excs.append(PlanException(f"conflict-{reg.id}-{row}", "review", "conflict",
                                          f"{len(ms)} source records ({', '.join(str(x.raw_key) for x in ms)}) map to "
                                          f"'{ms[0].target.key}' in {reg.sheet}; not written until resolved" + (
                                              f". They are told apart by the periods of column '{per}': a long-format "
                                              "source (one record per period), which is not supported; summing them "
                                              "is not proposed" if per else ""),
                                          [f"{reg.sheet}!R{row}"], region_id=reg.id,
                                          proposal=None if per else {"rule": "region_policies.duplicates",
                                                                     "region": reg.id, "duplicates": "sum"}))
        same, seen = [], []
        for fid, col in b.field_map.items():
            f = fields[fid]
            ref = [(m.values[fid], ci.value) for m in rm.matches if model is not None and m.status == "mapped"
                   and m.values.get(fid) is not None and (ci := model.get(reg.sheet, m.target.row, f.col)) is not None
                   and type(ci.value) in (int, float)]
            flips = [(v > 0) != (r > 0) for v, r in ref if v and r]
            same += [v == Decimal(repr(r)) for v, r in ref]
            seen += [v for v, _r in ref]
            if len(flips) > 1 and all(flips):
                excs.append(PlanException(f"sign-{reg.id}-{fid}", "review", "sign",
                                          f"every value of '{col}' has the opposite sign to '{f.header or fid}' in "
                                          f"the reference workbook ({len(flips)} rows); confirm the source's sign "
                                          "convention", region_id=reg.id))
        matched_rows = {m.target.row for m in rm.matches if m.target is not None}    # a held record is not absent
        unmatched_keys = {wk(r.key): r for r in reg.rows if r.row not in matched_rows}
        if len(ident) > 1:              # 'acme | inv-201' resembles 'acme | inv-101' only as a whole identity
            unmatched_keys = {_row_identity(reg, r, ident, extra_vals, wk): r for r in reg.rows
                              if r.row not in matched_rows and r not in rm.unaddressable}
        group_readers = None
        # new / unknown records
        new_keys = set()
        dated = any("@" in (wk(r.key) or "") for r in reg.rows)     # keys like 'Q1 2025'
        totals = _category_totals(rm.matches)
        claims: dict[str, list[PlanException]] = {}         # old key -> the renames proposed onto it
        for m in rm.matches:
            if m.status != "unmatched":
                continue
            plain = sk(m.raw_key) or m.key
            if re.match(r"month:\d|.*@p", plain) or (dated and YEAR_RE.search(plain)):
                m.status, m.note = "quarantined", f"month of another period than {year}"
                excs.append(PlanException(f"period-{reg.id}-{m.key}", "review", "period",
                                          f"'{m.raw_key}' is dated outside the target period {year}; its data is "
                                          f"never placed under a {year} label", [f"{t.name}:{m.line}"],
                                          region_id=reg.id))
                continue
            if _subtotal(m, totals):
                m.status, m.note = "quarantined", "a subtotal, not an account"
                excs.append(PlanException(f"subtotal-{reg.id}-{m.key}", "review", "subtotal",
                                          f"'{m.raw_key}' is a total (by its name, or it equals the sum of the other "
                                          f"records of its category); not inserted as an account",
                                          [f"{t.name}:{m.line}"], region_id=reg.id,
                                          proposal={"rule": "ignore_keys", "ignore_keys": [str(m.raw_key)]}
                                          if _TOTAL.search(str(m.raw_key)) else None))
                continue
            if len(ident) > 1:
                plain = m.key
            fuzzy = sorted(((SequenceMatcher(None, _unaccent(plain), _unaccent(k)).ratio(), k) for k in unmatched_keys
                            if k and not _distinct_codes(plain, k)), reverse=True)
            fuzzy = [(round(s, 3), unmatched_keys[k].key) for s, k in fuzzy if s >= FUZZY_PROPOSAL]
            near_keys = {k: r for k, r in unmatched_keys.items() if not _distinct_codes(plain, k)}
            token = _token_overlap(plain, near_keys) or _abbreviation(plain, near_keys)
            # an alias renames the key: never 'Acme' -> 'Acme' (the record differs in another identity field)
            fuzzy = [x for x in fuzzy if sk(x[1]) != sk(m.raw_key)]
            token = token if token is None or sk(token) != sk(m.raw_key) else None
            if fuzzy or token:
                cand = fuzzy[0][1] if fuzzy else token
                m.status, m.note = "quarantined", f"possible rename of '{cand}'"
                matched_rows |= {r.row for r in reg.rows if r.key == cand}        # held, not removed as absent
                excs.append(PlanException(f"rename-{reg.id}-{m.key}", "review", "ambiguous",
                                          f"'{m.raw_key}' is not a known key of {reg.sheet}; it resembles '{cand}'. "
                                          f"Approve an alias to map it.", [f"{t.name}:{m.line}"], region_id=reg.id,
                                          proposal={"rule": "aliases", "scope": reg.id, "alias": {str(m.raw_key): cand}}))
                claims.setdefault(cand, []).append(excs[-1])
                continue
            if m.key in new_keys:
                m.status, m.note = "conflict", "duplicate new key in source"
                excs.append(PlanException(f"dup-new-{reg.id}-{m.key}", "review", "conflict",
                                          f"new key '{m.raw_key}' appears more than once", [f"{t.name}:{m.line}"],
                                          region_id=reg.id))
                for other in rm.matches:
                    if other is not m and other.status == "new" and other.key == m.key:
                        other.status, other.note = "conflict", "duplicate new key in source"
                continue
            authorized = reg.expansion == "authorized" or (policy == "lenient" and reg.expansion == "proposed")
            if reg.group_field and (m.group is None or wk(m.group) not in group_by_norm):
                if group_readers is None:
                    gf = next((x for x in reg.fields if x.id == reg.group_field), None)
                    group_readers = _column_readers(model, reg, gf and gf.col)
                    named, span = _named_categories(model, reg, gf and gf.col, wk)
                    listed = named is None or set(group_by_norm) <= named       # a complete breakdown by name
                # a new category goes after the last record, unless categories are laid out in blocks or listed by
                # name elsewhere (a per-category summary naming every category would not list it: rule C)
                why = ("it has no category" if wk(m.group) is None else
                       "categories are laid out by position (group blocks, subtotals or filtered statements)"
                       if positional else f"{span} lists every category of {reg.sheet} by name; add a line for "
                       f"'{m.group}' in the workbook, or reclassify the record" if group_readers and listed else None)
                if why or not authorized:
                    m.status, m.note = "quarantined", "new record without a known category; placement unknown"
                    excs.append(PlanException(f"new-unplaced-{reg.id}-{m.key}", "review", "new_unmapped",
                                              f"new record '{m.raw_key}' has category '{m.group}' which does not exist "
                                              f"in {reg.sheet}; quarantined" + (f": {why}" if why else
                                                                                 ": region expansion is not authorized"),
                                              [f"{t.name}:{m.line}"], region_id=reg.id,
                                              proposal=None if why else {"rule": "region_policies.expansion",
                                                                         "region": reg.id, "expansion": "authorized"}))
                    continue
            if not authorized:
                m.status, m.note = "quarantined", "new record; region expansion not authorized"
                excs.append(PlanException(f"new-{reg.id}-{m.key}", "review", "new_unmapped",
                                          f"new record '{m.raw_key}'{f' ({m.group})' if m.group else ''} for "
                                          f"{reg.sheet}: region expansion is not authorized; quarantined",
                                          [f"{t.name}:{m.line}"], region_id=reg.id,
                                          proposal={"rule": "region_policies.expansion", "region": reg.id,
                                                    "expansion": "authorized"}))
                continue
            m.status, m.via = "new", "group" if m.group else "append"
            if any(not str(m.labels.get(f.id) or "").strip() for f in reg.fields if f.role == "label"):
                excs.append(PlanException(f"noname-{reg.id}-{m.key}", "review", "missing_field",
                                          f"new record '{m.raw_key}' has no name "
                                          f"({[f.header for f in reg.fields if f.role == 'label']}) in the data",
                                          [f"{t.name}:{m.line}"],
                                          region_id=reg.id, proposal={"rule": "field_bindings"}))
            new_keys.add(m.key)
        for es in claims.values():
            for e in es if len(es) > 1 else ():          # one old key is renamed to one new key, never to several
                e.proposal = None
                e.message = e.message.replace("Approve an alias to map it.", f"So do {len(es) - 1} other new keys; "
                                              "none is proposed as its alias")
        rm.absent = [r for r in reg.rows if r.row not in matched_rows and r not in rm.unaddressable]
        _relabel(reg, rm, relabels, model, t, excs)
        _respelt(bp, reg, rm, model, t, excs)
        distinctive = 2 * len({v for v in seen if v}) >= len(seen)      # not a list of 1s and 0.5s that rarely change
        if len(same) > 2 and all(same) and b.period not in (None, bp.period.reference) and (distinctive or (
                not rm.absent and all(m.target is not None or m.status == "ignored" for m in rm.matches))):
            excs.append(PlanException(f"unchanged-{reg.id}", "review", "unchanged",
                                      f"every value from '{t.name}' for {reg.sheet} equals the reference workbook's "
                                      f"({len(same)} values): is this last period's data again?", region_id=reg.id))
    # ledger
    for rm in out:
        for m in rm.matches:
            ledger.append(LedgerEntry(m.table, m.line, None if m.raw_key is None else str(m.raw_key), m.status,
                                      rm.region.id, m.target.key if m.target else None, m.via,
                                      {k: (None if v is None else str(v)) for k, v in m.values.items()}, m.note))
    bound_tables = {b.table for b in bindings}
    for t in tables:
        if t.name in bound_tables:
            continue
        for row, line in zip(t.rows, t.lines):
            ledger.append(LedgerEntry(t.name, line, None, "quarantined", None, None, None, {},
                                      "table not bound to any region"))
    return out, ledger, excs


_TOTAL = re.compile(r"(?<![a-z])(?:sub ?)?total(?![a-z])", re.I)         # 'Total Opex', 'Subtotal', 'Grand total'


def _relabel(reg: Region, rm: RegionMapping, relabels: list, model, t: Table, excs) -> None:
    """A record's bound label that changed is data (a promotion G1 -> G2), unless formulas read the label column by
    name (rule R, ``_column_readers``) and the old name would then be left in no row of it."""
    gone = {r.row for r in rm.absent} if reg.absence == "remove" else set()
    for fid in dict.fromkeys(fid for _m, fid, _n, _o in relabels):
        fld = next(f for f in reg.fields if f.id == fid)
        readers = _column_readers(model, reg, fld.col)
        after = {r.row: (ci.value if (ci := model.get(reg.sheet, r.row, fld.col)) is not None else None)
                 for r in reg.rows if r.row not in gone}
        after.update({m.target.row: m.labels.get(fid) for m in rm.matches if m.status == "mapped" and fid in m.labels})
        names = {norm_text(v or "") for v in after.values()} | {
            norm_text(m.labels.get(fid) or "") for m in rm.matches if m.status == "new"}
        for m, _f, new, old in (x for x in relabels if x[1] == fid):
            kind = "renamed" if readers and norm_text(old or "") not in names else "relabelled"
            excs.append(PlanException(f"{kind}-{reg.id}-{m.key}-{fid}", "review" if kind == "renamed" else "info", kind,
                                      f"'{m.raw_key}': {fld.header or fid} is '{new}' in the data, '{old}' in "
                                      f"{reg.sheet}" + (f"; formulas look '{old}' up by name ({readers[0]}); renaming "
                                                        "it would leave them reading nothing: update the formulas or "
                                                        "keep the name" if kind == "renamed" else ""),
                                      [f"{t.name}:{m.line}"], region_id=reg.id))


def _named_categories(model, reg: Region, col: int | None, wk) -> tuple[set | None, str]:
    """Rule C: the categories (folded by ``wk``) that the by-name readers of column ``col`` (rule R) name: None when
    a reader's names cannot be told. Also the cells involved, readers and the cells holding the names they compare
    ('Summary!A5:B7')."""
    from ..formulas.references import cell_name
    names: set | None = set()
    cells: dict[str, list[tuple[int, int]]] = {}
    for (fs, fr, fc), nm, held in _name_reads(model, reg, col):
        for sh, r, c in [(fs, fr, fc), *held]:
            cells.setdefault(sh, []).append((r, c))
        names = None if names is None or nm is None else names | {wk(x) for x in nm}
    span = ", ".join(f"{sh}!" + (cell_name(min(r for r, _ in rc), min(c for _, c in rc)) + (
        "" if len(set(rc)) == 1 else ":" + cell_name(max(r for r, _ in rc), max(c for _, c in rc)))) for sh, rc in
        cells.items())
    return names, span


def _points_or_fractions(reg: Region, rm: RegionMapping, b: Binding, model, t: Table, excs) -> None:
    """Rule P2: a numeric field with no '%' in its header or number format whose reference values (two at least,
    not zero) are all above 1 in absolute value, while the data's (not zero) are all fractions (0 < |v| < 1, never a
    whole number) or written with '%' (or the reverse: the reference's all fractions, and the data's all above 1 in
    absolute value with no '%'): review, its values not written."""
    for fid in b.field_map:
        f = next(x for x in reg.fields if x.id == fid)
        if "%" in (f.header or "") + (f.number_format or "") or f.dtype != "number" or model is None:
            continue
        ref = [abs(Decimal(str(ci.value))) for rr in reg.rows if (ci := model.get(reg.sheet, rr.row, f.col)) is not None
               and not ci.formula and isinstance(ci.value, (int, float)) and not isinstance(ci.value, bool) and ci.value]
        new = [m for m in rm.matches if m.value_status.get(fid) == "ok" and m.values.get(fid)]
        if len(ref) < 2 or not new:
            continue
        small = [abs(m.values[fid]) <= 1 and m.values[fid] % 1 or "%" in str(m.raw_values.get(fid)) for m in new]
        if all(v > 1 for v in ref) and all(small):
            why = "whole numbers", "fractions"
        elif all(v <= 1 and v % 1 for v in ref) and all(abs(m.values[fid]) > 1 and "%" not in str(m.raw_values.get(fid))
                                              for m in new):
            why = "fractions", "whole numbers"
        else:
            continue
        for m in rm.matches:
            if m.value_status.get(fid) == "ok" and m.values.get(fid) is not None:
                m.values[fid], m.value_status[fid] = None, "invalid"
        shown = ", ".join(f"{v.normalize():f}" for v in ref[:2])
        excs.append(PlanException(f"unclear-{reg.id}-{fid}", "review", "invalid_value",       # (one review)
                                  f"'{f.header or fid}' of {reg.sheet}: the workbook holds {why[0]} ({shown}) where the "
                                  f"data gives {why[1]} ({new[0].raw_values.get(fid)}); is it percent or points? "
                                  "Its values are not written", [t.name], region_id=reg.id))


def _serial(d, model) -> Decimal:
    """An Excel serial number of a date or datetime, in the workbook's date system (1900, or 1904)."""
    import datetime as dt
    base = dt.datetime(1904, 1, 1) if getattr(model, "date1904", False) else dt.datetime(1899, 12, 30)
    x = (d if isinstance(d, dt.datetime) else dt.datetime(d.year, d.month, d.day)) - base
    return Decimal(x.days) + (Decimal(x.seconds) / Decimal(86400)).quantize(Decimal("1e-10")) if x.seconds else \
        Decimal(x.days)


def _date_order(bp: Blueprint, reg: Region, t: Table, b: Binding, dated: set, excs) -> str | None:
    """Rule D2: the day/month order numeric dates of ``t`` are read in, from every date value of the table ('30/06'
    decides day-first), else the region's approved ``date_order``; None (numeric dates unread) when contradictory
    or undecided, with one review saying so."""
    cols = [c for c in t.columns if column_dtype([r.get(c) for r in t.rows]) == "date"]
    shown = date_order([r.get(c) for c in cols for r in t.rows])
    numeric = [v for fid in b.field_map if fid in dated for r in t.rows if (f := date_form(v := r.get(
        b.field_map[fid]))) and f[0] == "numeric"]
    if shown in ("dmy", "mdy") or not numeric:
        return shown
    if shown == "conflict":
        firsts = next(v for c in cols for r in t.rows if (f := date_form(v := r.get(c))) and f[0] == "numeric"
                      and f[1][0] > 12)
        seconds = next(v for c in cols for r in t.rows if (f := date_form(v := r.get(c))) and f[0] == "numeric"
                       and f[1][1] > 12)
        excs.append(PlanException(f"date-conflict-{t.name}", "review", "invalid_value",
                                  f"data table '{t.name}' writes dates day first ('{firsts}') and month first "
                                  f"('{seconds}'); none of its numeric dates ('{numeric[0]}') can be read",
                                  [t.name], region_id=reg.id))
        return None
    approved = bp.rules.region_policies.get(reg.id, {}).get("date_order")
    if approved in ("dmy", "mdy"):
        return approved
    excs.append(PlanException(f"date-order-{reg.id}", "review", "invalid_value",
                              f"no date in '{t.name}' tells whether '{numeric[0]}' is day/month/year or "
                              "month/day/year (no day above 12); its numeric dates are unread until a date order is "
                              "approved", [t.name], region_id=reg.id,
                              proposal={"rule": "region_policies.date_order", "region": reg.id,
                                        "options": ["dmy", "mdy"]}))
    return None


def _respelt(bp: Blueprint, reg: Region, rm: RegionMapping, model, t: Table, excs) -> None:
    """Rule R: a record's key or category written in the workbook's spelling, not the source's own text ('Harbor
    Co.' as 'Harbor Co'), is info, one item per field; review when formulas read that column by name (rule R)
    and the respelling was not approved (category: region_policies.reclassify {record: category}; key: aliases
    {source text: workbook text}). A matched key keeps the workbook's spelling and is flagged only under such
    readers."""
    pol = bp.rules.region_policies.get(reg.id, {})
    aliases = {**bp.rules.aliases.get("*", {}), **bp.rules.aliases.get(reg.id, {})}
    gf = next((f for f in reg.fields if f.id == reg.group_field), None)
    kf = next((f for f in reg.fields if f.role == "key"), None)
    seen: dict[str, list] = {}          # field id -> [(record, source text, written text)]
    for m in rm.matches:
        if m.status not in ("mapped", "new"):
            continue
        src = str(m.raw_group).strip() if m.raw_group is not None else None
        if gf is not None and src and m.group is not None and str(m.group) != src:
            seen.setdefault(gf.id, []).append((m, src, str(m.group)))
        if kf is not None and m.status == "mapped" and model is not None and not _blank(m.raw_key):
            ci = model.get(reg.sheet, m.target.row, kf.col)
            old = str(ci.value).strip() if ci is not None and ci.value is not None else None
            if old and old != str(m.raw_key).strip():
                seen.setdefault(kf.id, []).append((m, str(m.raw_key).strip(), old))
    for fid, items in seen.items():
        f = next(x for x in reg.fields if x.id == fid)
        readers = _column_readers(model, reg, f.col)
        if f is gf:
            rc = pol.get("reclassify", {})
            todo = [x for x in items if norm_text(rc.get(str(x[0].raw_key)) or "") != norm_text(x[2])]
            proposal = {"rule": "region_policies.reclassify", "region": reg.id,
                        "reclassify": {str(m.raw_key): w for m, _s, w in todo}}
        else:
            todo = [x for x in items if aliases.get(x[1]) != x[2]]
            proposal = {"rule": "aliases", "scope": reg.id, "alias": {s: w for _m, s, w in todo}}
        if not readers and f is kf:
            continue                    # a matched key keeps the workbook's spelling, as ever
        if readers and todo:
            excs.append(PlanException(
                f"respelt-{reg.id}-{fid}", "review", "respelt", "; ".join(
                    f"'{s}'{'' if str(m.raw_key).strip() == s else f' ({m.raw_key})'} is written as '{w}', which "
                    f"{readers[0]} looks up by name: the record is "
                    f"counted under it" for m, s, w in todo[:5]) + (f"; and {len(todo) - 5} more" if len(todo) > 5
                                                                    else ""),
                [f"{t.name}:{m.line}" for m, _s, _w in todo], region_id=reg.id, proposal=proposal))
        else:
            excs.append(PlanException(
                f"respelt-{reg.id}-{fid}", "info", "respelt", "; ".join(
                    f"'{s}' written as '{w}', the workbook's spelling" for _m, s, w in items[:5]) + (
                    f"; and {len(items) - 5} more" if len(items) > 5 else ""),
                [f"{t.name}:{m.line}" for m, _s, _w in items], region_id=reg.id))


def _sums_the_rest(m: RecordMatch, matches: list[RecordMatch]) -> bool:
    """Every value of ``m`` (one at least, not all zero) equals the sum of the other records' values."""
    vals = {fid: v for fid, v in m.values.items() if v is not None}
    return bool(vals) and any(vals.values()) and all(
        v == sum((x.values.get(fid) or 0 for x in matches if x is not m), Decimal(0)) for fid, v in vals.items())


def _telling_fields(reg: Region, ident: list[str], model, wk, extra_vals: dict) -> list[str] | None:
    """A key_fields rule under which the region's rows have distinct identities: the current identity plus the first
    label field (a record's name or number, 'Invoice') whose reference values tell the rows apart. ``extra_vals``:
    the reference values of the identity's own fields other than the key and the category."""
    if model is None:
        return None
    for f in reg.fields:
        if f.role != "label" or f.id in ident:
            continue
        vals = {(rr.row, f.id): (ci.value if (ci := model.get(reg.sheet, rr.row, f.col)) is not None else None)
                for rr in reg.rows}
        ids = [_row_identity(reg, rr, ident + [f.id], {**extra_vals, **vals}, wk) for rr in reg.rows]
        if None not in ids and len(set(ids)) == len(ids):
            return ident + [f.id]
    return None


def _name_reads(model, reg: Region, col: int | None, skip=frozenset()) -> list[tuple[tuple, set | None, list]]:
    """Cells outside the region whose formula reads column ``col`` of its rows by name (rule R, ``name_readers``):
    ((sheet, row, col), the names compared or None, the cells holding those names). Cells on a (sheet, row) in
    ``skip`` are left out."""
    out = []
    for fs, fr, fc, ci in (model.formula_cells() if model is not None and col else ()):
        if (fs, fr) in skip or (fs == reg.sheet and reg.first_row <= fr <= reg.last_row):
            continue
        held: list = []

        def text_at(sh, r, c, held=held):
            ct = model.get(sh, r, c)
            v = ct.value if ct is not None and not ct.formula and isinstance(ct.value, str) else None
            held.extend([(sh, r, c)] if v is not None else [])
            return v
        hits = [nm for (sh, r1, c1, r2, c2), nm in name_readers(ci.formula, fs, fr, fc, getattr(model, "tables", None)
                                                                 or {}, text_at)
                if sh == reg.sheet and c1 <= col <= c2 and r1 <= reg.last_row and r2 >= reg.first_row]
        if hits:
            out.append(((fs, fr, fc), None if None in hits else set().union(*hits), held))
    return out


def _column_readers(model, reg: Region, col: int | None, skip=frozenset()) -> list[str]:
    """The cells (``Sheet!A1``) whose formulas read column ``col`` of the region by name (``_name_reads``)."""
    from ..formulas.references import cell_name
    return [f"{fs}!{cell_name(fr, fc)}" for (fs, fr, fc), _n, _h in _name_reads(model, reg, col, skip)]


def _header_dates(header) -> set[str]:
    """The dates ('YYYY-MM-DD') a source column header can be: '2026-04-06'; '06/04/2026' either way round."""
    import datetime as dt
    h, out, parts = str(header or "").strip(), set(), []
    if m := re.fullmatch(r"((?:19|20)\d\d)[-/.](\d{1,2})[-/.](\d{1,2})(?:[ t]\d\d:\d\d(?::\d\d)?)?", h, re.I):
        parts = [(int(m[1]), int(m[2]), int(m[3]))]
    elif m := re.fullmatch(r"(\d{1,2})[-/.](\d{1,2})[-/.]((?:19|20)?\d\d)", h):
        y = int(m[3]) if len(m[3]) == 4 else 2000 + int(m[3])
        parts = [(y, int(m[2]), int(m[1])), (y, int(m[1]), int(m[2]))]
    for y, mo, d in parts:
        try:
            out.add(dt.date(y, mo, d).isoformat())
        except ValueError:
            pass
    return out


def _period_column(t: Table, b: Binding, ms: list[RecordMatch]) -> str | None:
    """A column, not bound, whose values are distinct periods across records ``ms`` (one key): long format."""
    rows = dict(zip(t.lines, t.rows))
    used = {b.key_column, b.group_column, *b.field_map.values(), *b.key_columns.values(), *b.label_columns.values()}
    for c in t.columns:
        toks = [_period_token(rows[m.line].get(c)) for m in ms]
        if c not in used and None not in toks and len(set(toks)) == len(toks):
            return c
    return None


def _category_totals(matches: list[RecordMatch]) -> dict:
    """{group: (record count, {field: sum of its values})}, for ``_subtotal``."""
    out: dict = {}
    for x in matches:
        n, sums = out.setdefault(x.group, [0, defaultdict(int)])
        out[x.group][0] = n + 1
        for fid, v in x.values.items():
            sums[fid] += v or 0
    return out


def _subtotal(m: RecordMatch, totals: dict) -> bool:
    """'Total Expense', or an amount equal to the sum of the other records of its category: a subtotal row."""
    if _TOTAL.search(str(m.raw_key)):
        return True
    n, sums = totals[m.group]
    return any(v and n > 2 and v == sums[fid] - v for fid, v in m.values.items())


def _fold(header: str, year) -> str:
    """A header with its own period's year as '@y' (the year before as '@p'), however written: 'Budget FY2025' for
    2025 and 'Budget 2026' for 2026 both read 'Budget @y'; 'Budget 2024' for 2026 stays itself."""
    return re.sub(r"(?<![a-z])(?:fy|cy) ?'?(?=@[yp])", "", fold_years(header, year), flags=re.I)


def _distinct_codes(a: str, b: str) -> bool:
    """'INV-2001' / 'INV-1001', 'INV26-0001' / 'INV25-0001', 'SKU-F' / 'SKU-E': codes differing in any digit, or
    only in a one-letter segment, are different records."""
    da, db = re.findall(r"\d", a), re.findall(r"\d", b)
    if da and db and da != db:
        return True
    sa, sb = re.split(r"[\W_]+", a), re.split(r"[\W_]+", b)
    diff = [(x, y) for x, y in zip(sa, sb) if x != y]
    return len(sa) == len(sb) and bool(diff) and all(x.isdigit() and y.isdigit() or len(x) == len(y) == 1
                                                     for x, y in diff)


def _unaccent(s: str) -> str:
    """'Société' -> 'Societe': a rename that only adds or drops accents resembles the old key fully."""
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def _token_overlap(key: str, unmatched: dict[str, RegionRow]) -> str | None:
    """'office rent' vs 'rent': all tokens of an unmatched key contained in the new key -> candidate."""
    toks = set(key.split())
    hits = [r.key for k, r in unmatched.items() if k and set(k.split()) <= toks and not k.startswith("month:")]
    return hits[0] if len(hits) == 1 else None


def _abbreviates(short: str, word: str) -> bool:
    """'mgmt' of 'management', 'dept' of 'department', 'acct' of 'account': the same first letter, the letters in
    order within the word, and at most 60% of its length ('rent' is not short for 'rental')."""
    short, word = short.rstrip("."), word.rstrip(".")
    it = iter(word[1:])
    return short.isalpha() and 2 <= len(short) <= 0.6 * len(word) and short[0] == word[0] and \
        all(ch in it for ch in short[1:])


def _abbreviation(key: str, unmatched: dict[str, RegionRow]) -> str | None:
    """'mgmt fee' vs 'management fee': the only unmatched key whose words the new key's match one for one, each
    the same word or abbreviating it (``_abbreviates``), and at least one abbreviated (either way round)."""
    new = key.split()
    hits = [r.key for k, r in unmatched.items() if k and not k.startswith("month:") and len(old := k.split()) == len(
        new) and new != old and all(a == b or _abbreviates(a, b) or _abbreviates(b, a) for a, b in zip(new, old))]
    return hits[0] if len(hits) == 1 else None


__all__ = ["bind", "match_records", "RegionMapping", "RecordMatch", "assign", "compatible", "identity_fields",
           "calibration"]
