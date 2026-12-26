"""Independent source-to-output reconciliation.

For every bound records region the verifier re-reads the source files itself (``verify.sources``), locates
each source record's row in the *output workbook* by reading its identity cells (not by trusting the plan's
row numbers), and checks every bound field value. In the other direction, every input cell of the region in
the output must be explained by a source record or by an approved policy: a value that matches no source
record is stale prior-period data and fails verification.

Outcome per value: consumed (landed exactly), excluded (approved ignore rule / empty column), or unresolved
(quarantined, conflicting, unbound) - unresolved values make the run ``review_required``; a value the plan
claims was consumed but that is not in the output makes it ``failed``.
"""
from __future__ import annotations

import dataclasses
import json
import re
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation

import functools

from openpyxl.formula.tokenizer import Token, Tokenizer

from ..formulas.engine_form import engine_formula
from ..formulas.references import cell_name
from ..ir.schema import Check
from .shadow import range_box
from .sources import (_MONTHS, as_period, column_rules, date_order, same_when, to_date, file_sha256, is_date, key_text, month_axis_start,
                      other_period, period_columns, period_text, points, read_source, region_currency, said_percent, same_header, source_years,
                      period_tokens, to_decimal, years_named)


def _dec(v) -> Decimal | None:
    if v is None or isinstance(v, bool):
        return None
    try:
        return Decimal(repr(v)) if isinstance(v, float) else Decimal(str(v))
    except (InvalidOperation, ValueError):
        return None


def _blank(ci) -> bool:
    return ci is None or ci.kind == "blank" or (ci.kind == "s" and str(ci.value or "").strip() == "")


def load_inputs(plan, in_memory: dict | None) -> tuple[dict, list[str], list[str]]:
    """plan table name -> [(line, record)], problems, unresolved."""
    tables, problems, unresolved = {}, [], []
    cache = {}
    for inp in plan.inputs:
        name, src = inp["name"], inp.get("source")
        if not src or src == "<python>":
            t = (in_memory or {}).get(name)
            if t is None:
                unresolved.append(f"{name}: in-memory records cannot be re-read independently")
                continue
            data = json.dumps([r for r in t.rows], sort_keys=True, default=str).encode()
            import hashlib
            if hashlib.sha256(data).hexdigest() != inp["sha256"]:
                problems.append(f"{name}: in-memory records differ from those planned")
            tables[name] = list(zip(t.lines, t.rows))
            continue
        try:
            if src not in cache:
                if file_sha256(src) != inp["sha256"]:
                    problems.append(f"{name}: source file {src} changed after planning")
                cache[src] = read_source(src)
        except (OSError, ValueError, KeyError) as exc:
            problems.append(f"{name}: cannot re-read {src}: {exc}")
            continue
        base = re.sub(r"#\d+$", "", name.split("@FY")[0])
        recs = cache[src].get(base)
        if recs is None:
            problems.append(f"{name}: table not found when re-reading {src}")
            continue
        if len(recs) != inp.get("rows"):
            problems.append(f"{name}: {len(recs)} records re-read, plan says {inp.get('rows')}")
        tables[name] = recs
    return tables, problems, unresolved


def reconcile(plan, bundle, out_model, final_rows, inputs, ref_model=None) -> tuple[Check, dict]:
    """``final_rows(region) -> list[int]``: output rows of a region (mapped reference rows + inserted rows);
    ``inputs``: what ``load_inputs`` returned; ``ref_model``: the reference workbook, for its formulas reading
    names (rule R)."""
    bp = bundle.blueprint
    regs = {r.id: r for r in bp.regions}
    tables, problems, unresolved = inputs
    ledger = {(e.table, e.line): e for e in plan.ledger}
    roles = {i["name"]: i.get("role", "current") for i in plan.inputs}
    stats = defaultdict(int)
    for name, recs in tables.items():
        for line, _rec in recs:
            if (name, line) not in ledger:
                problems.append(f"{name}:{line} is not accounted for in the plan ledger")
    # the period each source is used for (a history role's own, else the target) against what the source says
    # (a quarter or month too: a current source named for another one is not current)
    given = as_period(plan.params.get("period"))
    target, current = str(given[0]) if given else str(plan.params.get("period") or bp.period.reference), {
        i.get("sha256") for i in plan.inputs if i.get("role", "current") == "current"}
    period_of = {n: r.split(":", 1)[1] if r.startswith("history:") else target for n, r in roles.items()}
    stats["periods"] = {}
    for inp in (i for i in plan.inputs if i["name"] in tables):
        name = inp["name"]
        files = [name, re.split(r"[\\/]", str(inp.get("source")))[-1]]
        ev = stats["periods"][name] = source_years(files, tables[name])
        subs = {t[2:] for n in files for t in period_tokens(n.split("@FY")[0]) if t[3] in "QM"}
        said = (f"FY{'/'.join(ev)}" if ev and period_of[name] not in ev else
                ", ".join(map(period_text, sorted(subs))) if roles[name] == "current" and given and
                other_period(given, subs) else None)
        if said:                                 # bound: in the output; else its records wait (unresolved)
            (problems if name in {b.table for b in plan.bindings} else unresolved).append(
                f"{name}: the source is for {said} but is used as " + (
                    f"FY{period_of[name]}" if said.startswith("FY") else period_text(given)))
        if roles[name] != "current" and inp.get("sha256") in current:
            problems.append(f"{name}: a {roles[name]} input is the current period's own file")
    bound_regions, used = set(), defaultdict(set)
    for b in plan.bindings:
        hy = period_of.get(b.table)
        if roles.get(b.table) not in (None, "current") and b.table in tables and b.region_id in regs and \
                hy == bp.period.reference and not all(
                    ok for _v, ok in _vs_reference(bp, regs[b.region_id], b, tables[b.table], hy)):
            unresolved.append(f"{b.table}: FY{hy} values differ from the reference workbook's FY{hy}")
        if roles.get(b.table, "current") != "current" or b.table not in tables:
            continue
        reg = regs.get(b.region_id)
        if reg is None:
            problems.append(f"binding to unknown region {b.region_id}")
            continue
        bound_regions.add(reg.id)
        if not tables[b.table] and bp.rules.region_policies.get(reg.id, {}).get("empty") != "allowed":
            unresolved.append(f"{b.table}: no records, bound to {reg.id} without an approved region_policies empty: "
                              "allowed")
        _reconcile_region(bp, reg, b, tables[b.table], ledger, out_model, final_rows(reg), problems,
                          unresolved, stats, used[b.table], ref_model)
    # a table named for one bound region's sheet ('tb_jan_2026' for 'Jan') feeds that one, not another
    fed = {b.table: regs[b.region_id] for b in plan.bindings if b.region_id in regs and b.table in tables
           and roles.get(b.table, "current") == "current"}
    marks = {g.id: _region_words(bp, g, out_model) for g in fed.values()}
    own = {rid: t - set().union(*(o for r, o in marks.items() if r != rid)) for rid, t in marks.items()}
    for table, reg in fed.items():
        named = _name_tokens(table)
        other = next((regs[r] for r, t in own.items() if r != reg.id and named & t), None)
        if other and not named & own[reg.id]:
            unresolved.append(f"table '{table}' is named for sheet '{other.sheet}' but feeds '{reg.sheet}'")
    # every input lands somewhere: a table bound to nothing (a current one to no region, a history one to no
    # comparative field) leaves its records out of the output
    for name, recs in tables.items():
        left = [line for line, _r in recs if getattr(ledger.get((name, line)), "status", None) != "ignored"]
        if name not in {b.table for b in plan.bindings} and left:
            unresolved.append(f"{name}: a {roles.get(name, 'current')} input bound to "
                              f"{'no region' if roles.get(name, 'current') == 'current' else 'nothing'}; {len(left)} "
                              f"records (lines {left[:5]}) are not in the output")
    # bindable regions with no source: every input cell must be blank or an approved policy value
    for reg in bp.regions:
        if reg.kind != "records" or reg.id in bound_regions or not any(f.role == "input" for f in reg.fields):
            continue
        fixed = bp.rules.region_policies.get(reg.id, {}).get("source") == "none"     # approved: values stay
        ref = {(c.row, c.col): c.value for c in bp.cells if c.sheet == reg.sheet} if fixed else {}
        if fixed and len(final_rows(reg)) != len(reg.rows):
            problems.append(f"{reg.id}: a region whose values stay has {len(final_rows(reg))} rows, not "
                            f"{len(reg.rows)}")
        for rr, row in zip(reg.rows, final_rows(reg)):
            for f in reg.fields:
                ci = out_model.get(reg.sheet, row, f.col)
                got, want = None if ci is None else ci.value, ref.get((rr.row, f.col))
                if f.role == "input" and fixed and got != want and (_dec(got) is None or _dec(got) != _dec(want)) \
                        and not same_when(got, want):
                    problems.append(f"{reg.sheet}!{cell_name(row, f.col)}: {got!r}, but the region's values stay "
                                    f"({want!r})")
                elif f.role == "input" and not fixed:
                    _explain_unsourced(reg, f, row, out_model, problems, stats, unresolved)
    # columns: every non-empty source column is used in a role it really plays, or excluded by an approved rule
    for b in plan.bindings:
        if roles.get(b.table, "current") != "current":
            used[b.table] |= {b.key_column, b.group_column, *b.key_columns.values(), *b.field_map.values(),
                              *b.period_columns, *b.label_columns.values()}
    for name, recs in tables.items():
        base = name.split("@FY")[0]
        excluded = {c for t in ("*", base, name) for c in bp.rules.ignore_columns.get(t, [])}
        cols = []
        for _l, rec in recs:
            for c in rec:
                if c not in cols:
                    cols.append(c)
        for c in cols:
            n = sum(1 for _l, rec in recs if rec.get(c) not in (None, ""))
            if not n or c in used[name] or c in excluded:
                stats["excluded_values" if c in excluded else "values_in_used_columns"] += n
                continue
            if name in {b.table for b in plan.bindings}:
                unresolved.append(f"{name}: column '{c}' ({n} values) was not consumed")
            stats["unresolved_values"] += n
    if plan.status == "ready" and unresolved:
        problems.append(f"plan is marked ready but {len(unresolved)} source items are unresolved")
    status = "fail" if problems else ("warn" if unresolved else "pass")
    detail = (f"{stats['records']} source records re-read independently; {stats['values_ok']} values landed "
              f"exactly; {stats['policy_cells']} cells explained by approved policies; "
              f"{stats['blank_unknown']} unknown cells left blank")
    if unresolved:
        detail += f"; {len(unresolved)} unresolved"
    if problems:
        detail += f"; {len(problems)} PROBLEMS"
    return Check("source_reconciliation", "Independent source-to-output reconciliation", status, detail,
                 (problems + unresolved)[:60]), dict(stats)


def _vs_reference(bp, reg, b, recs, year, rules=None) -> list[tuple[Decimal, bool]]:
    """Per source value on a reference row: (the value, is it the reference workbook's own value there?)."""
    start, fields = month_axis_start(reg), {f.id: f for f in reg.fields}
    rowof = {key_text(rr.key, bp.period.reference, start): rr.row for rr in reg.rows}
    cells = {(c.row, c.col): _dec(c.value) for c in bp.cells if c.sheet == reg.sheet and c.kind == "n"}
    out = []
    for fid, col in b.field_map.items():
        rule = rules[fid] if rules else column_rules(region_currency(reg), [r.get(col) for _l, r in recs], getattr(
            recs, "decimal_comma", False), fields[fid].unit == "percent", points(fields[fid]), col)
        for _l, rec in recs:
            at = (rowof.get(key_text(rec.get(b.key_column), year, start)), fields[fid].col)
            if (v := to_decimal(rec.get(col), *rule)[0]) is not None and at in cells:
                out.append((v, v == cells[at]))
    return out


_TOTAL = re.compile(r"(?<![a-z])(?:sub ?)?total(?![a-z])", re.I)         # 'Total Opex', 'Subtotal', 'Grand total'


def _subtotal(rec, totals, b, rules) -> bool:
    """A total row: named so, or an amount equal to the sum of the other records of its category. ``totals``:
    {category: (record count, {field: sum})} over the whole table, from ``_category_totals``."""
    if _TOTAL.search(str(rec.get(b.key_column) or "")):
        return True
    n, sums = totals[key_text(rec.get(b.group_column)) if b.group_column else None]
    return any(v and n > 2 and v == sums[fid] - v
               for fid, col in b.field_map.items() if (v := to_decimal(rec.get(col), *rules[fid])[0]) is not None)


def _category_totals(recs, b, rules) -> dict:
    out: dict = {}
    for _l, r in recs:
        e = out.setdefault(key_text(r.get(b.group_column)) if b.group_column else None, [0, defaultdict(int)])
        e[0] += 1
        for fid, col in b.field_map.items():
            e[1][fid] += to_decimal(r.get(col), *rules[fid])[0] or 0
    return out


def _aliases(bp, reg) -> dict:
    out = {}
    for scope in ("*", reg.id):
        for k, v in bp.rules.aliases.get(scope, {}).items():
            out[key_text(k)] = key_text(v)
    return out


def _kt(v, year, start, clash) -> str | None:
    """``key_text``, or the casefolded text where keys of the region read alike ('AA+', 'AA', 'AA-')."""
    k = key_text(v, year, start)
    return str(v).strip().casefold() if k in clash else k


_CCY = r"(?:usd|eur|gbp|aud|cad|chf|jpy|inr|nzd|[$€£¥])"
_CCY_NAMES = (("eur", r"euros?"), ("gbp", r"sterling|pounds?"), ("jpy", r"yen"), ("usd", r"(?:(?:us|u\.s\.|american|in) |(?<![a-z.] ))dollars?"),
              ("chf", r"swiss francs?"))
# currencies named but not known: each one is its own (it never equals a field's)
_ODD_CCY = (r"(?<![a-z.])(?!(?:us|u\.s\.|american|in) )[a-z][a-z.]* dollars?|krona|krone|kronor|kroner|yuan|renminbi|"
            r"rupees?|pesos?|rand|ringgit|baht|zloty|forint|lira|dirham|riyal|shekel|(?<!swiss )francs?")
# active ISO 4217 codes: written in capitals they name a currency ('SEK'), prefixed a scale too ('kEUR', 'MEUR');
# not those that are English words ('ALL', 'TOP')
_ISO = "(?:" + "|".join(sorted(set("""AED AFN ALL AMD ANG AOA ARS AUD AWG AZN BAM BBD BDT BGN BHD BIF BMD BND BOB BOV BRL BSD BTN
BWP BYN BZD CAD CDF CHE CHF CHW CLF CLP CNY COP COU CRC CUP CVE CZK DJF DKK DOP DZD EGP ERN ETB EUR FJD FKP GBP GEL GHS
GIP GMD GNF GTQ GYD HKD HNL HTG HUF IDR ILS INR IQD IRR ISK JMD JOD JPY KES KGS KHR KMF KPW KRW KWD KYD KZT LAK LBP LKR
LRD LSL LYD MAD MDL MGA MKD MMK MNT MOP MRU MUR MVR MWK MXN MXV MYR MZN NAD NGN NIO NOK NPR NZD OMR PAB PEN PGK PHP PKR
PLN PYG QAR RON RSD RUB RWF SAR SBD SCR SDG SEK SGD SHP SLE SOS SRD SSP STN SVC SYP SZL THB TJS TMT TND TOP TRY TTD TWD
TZS UAH UGX USD USN UYI UYU UYW UZS VED VES VND VUV WST XAF XAG XAU XBA XBB XBC XBD XCD XCG XDR XOF XPD XPF XPT XSU XUA
YER ZAR ZMW ZWG""".split()) - {"ALL", "TOP", "TRY", "PEN", "MAD", "SOS", "CUP", "BOB", "MOP", "GEL"})) + ")"


def _scale_of(text) -> int:
    """The multiplier a header or a source's title names: '(000s)', '£m', '(USD m)', 'EURm', '$bn', '(k)', 'kEUR',
    'TEUR', 'MEUR', 'Tsd.', 'Mio.', 'Mrd.'."""
    raw = str(text or "").replace("_", " ")
    t = raw.lower()
    for scale, word, short, pre in (
            (10 ** 9, r"billions?|bn|mrd\.?|milliarden?", "bn", None),
            (10 ** 6, r"millions?|millionen|mm|mn|mio\.?|\(m\)|in m", "mn?", "[Mm]"),
            (1000, r"thousands?|tausend|tsd\.?|000s?|'000|\(000\)|\(k\)|in k", "k", "[kKT]")):
        if re.search(rf"(?<!\w)(?:{word}|{_CCY} ?(?:{short}))(?!\w)", t) or pre and re.search(
                rf"(?<![A-Za-z]){pre}{_ISO}(?![A-Za-z])", raw):
            return scale
    return 1


def _ccy_of(text) -> set[str]:
    """Currencies a header names: a code, also fused with a scale ('EURm', 'kEUR'), any ISO 4217 code in capitals
    ('SEK'), names ('euros', 'sterling'); one named but not known ('Canadian dollars', 'kronor') as itself."""
    raw = str(text or "").replace("_", " ")
    t = raw.lower()
    found = re.findall(rf"(?<![a-z])({_CCY})(?=(?:mn|bn|m|k)?(?![a-z]))", t) + [c.lower() for c in re.findall(
        rf"(?<![A-Za-z])(?:[kKTMm](?={_ISO}(?![A-Za-z])))?({_ISO})(?![A-Za-z])", raw)]
    return {{"$": "usd", "€": "eur", "£": "gbp", "¥": "jpy"}.get(c, c) for c in found} | {
        code for code, name in _CCY_NAMES if re.search(rf"(?<![a-z])(?:{name})(?![a-z])", t)} | {
        f"'{m}'" for m in re.findall(rf"(?<![a-z])(?:{_ODD_CCY})(?![a-z])", t)
        if not any(re.fullmatch(name, m) for _c, name in _CCY_NAMES)}


def _out_identity(reg, ident, row, out_model, year, start, clash) -> str | None:
    parts = []
    for fid in ident:
        f = next((x for x in reg.fields if x.id == fid), None)
        col = reg.key_col if fid == "key" else (f.col if f else None)
        ci = out_model.get(reg.sheet, row, col) if col else None
        parts.append(_kt(None if ci is None else ci.value, year, start, clash))
    return None if any(p is None for p in parts) else " | ".join(parts)


def _reconcile_region(bp, reg, b, recs, ledger, out_model, rows, problems, unresolved, stats, used,
                      ref_model=None) -> None:
    """``used``: filled with the source columns that play a real role here."""
    columns = {c for _l, r in recs for c in r}
    unreported = {}         # field -> its approved null policy's value: the data has no column for it (YTD)
    for fid in (fid for fid, col in b.field_map.items() if col is None):
        f = next((x for x in reg.fields if x.id == fid and x.role == "input"), None)
        fp = bp.rules.region_policies.get(reg.id, {}).get("fields", {}).get(fid) or {}
        want = unreported[fid] = Decimal(0) if fp.get("null_policy") == "zero" else _dec(
            fp.get("default", f and f.default)) if fp.get("null_policy") == "default" else None
        like = f and next((c for c in columns if same_header(f.header, c) or same_header(
            fid, c) or _month(f.header) and _month(f.header) == _month(c)), None)
        if f is None or want is None or like:
            problems.append(f"{b.table}: field {fid!r} of {reg.id} is read from no column, " + (
                f"although column '{like}' is headed like it" if like else "but it is not an input field"
                if f is None else "without an approved null policy (zero or a default)"))
    b = dataclasses.replace(b, field_map={fid: col for fid, col in b.field_map.items() if col is not None})
    ident = b.identity or ["key"]
    kcols = dict(b.key_columns) or {"key": b.key_column}
    aliases = _aliases(bp, reg)
    year, cur, start = b.period or bp.period.reference, region_currency(reg), month_axis_start(reg)
    pct = {f.id for f in reg.fields if f.unit == "percent"}
    totals = None                      # per-category sums, computed for the first new record
    named = years_named(b.table, file=True)
    if named and str(year) not in named:
        problems.append(f"{b.table} is named for {named}, not {year}, but its records were bound")
    hr = reg.header_row or reg.first_row - 1             # the output's header row: above the region's first row
    ohr = rows[0] - (reg.first_row - hr) if rows else hr
    shown = {}                         # rule B: a header rolled with the period is matched as the output shows it
    for f in reg.fields:
        head = out_model.get(reg.sheet, ohr, f.col) if ohr >= 1 else None
        if head is not None and isinstance(head.value, str) and period_tokens(str(f.header or "")):
            shown[f.id] = head.value
    for fid, col in b.field_map.items():               # a header naming a month or quarter: checked at its grain
        if (ys := years_named(col)) and str(year) not in ys and not any(
                t[3] in "QM" for t in period_tokens(shown.get(fid, ""))):
            problems.append(f"{b.table}: column '{col}' is labelled {'/'.join(ys)}, not {year}, but was bound")
    for fid, col in b.field_map.items():               # the month or quarter the output's header names
        if fid in shown and _other_grain(col, shown[fid]):
            problems.append(f"{b.table}: column '{col}' is for another period than its field's header "
                            f"{shown[fid]!r} in the output, but was bound")
    hr = reg.header_row or reg.first_row - 1
    dated = [f"{c.sheet}!{c.ref}" for c in bp.cells if c.kind == "d" and (
        c.sheet == reg.sheet and c.row == hr or f"{c.sheet}!{c.ref}" in bp.period.cells)]
    if dated and str(year) != bp.period.reference:
        unresolved.append(f"{dated[0]}: a date, not rolled from {bp.period.reference} to {year}")
    rules = {fid: column_rules(cur, [r.get(col) for _l, r in recs], getattr(recs, "decimal_comma", False), fid in pct,
                               any(points(f) for f in reg.fields if f.id == fid), col)
             for fid, col in b.field_map.items()}
    unresolved += [f"{b.table}: column '{col}' is headed in percent, but not every value is above 1: percentage "
                   "points or fractions?" for fid, col in b.field_map.items() if fid in pct and rules[fid][2] !=
                   "hundredths" and said_percent(col, vals := [r.get(col) for _l, r in recs]) and any(
                       v not in (None, "") for v in vals)]
    for fid, col in b.field_map.items():      # rule P2: points or fractions, by the reference's own values
        f = next((x for x in reg.fields if x.id == fid), None)
        if f is None or f.role != "input" or "%" in f"{f.header}{f.number_format}" or rules[fid][0] is False:
            continue
        at = {c.row: c.value for c in bp.cells if c.sheet == reg.sheet and c.col == f.col}
        ref = [abs(d) for rr in reg.rows if (d := _dec(at.get(rr.row)))]
        raw = [str(r.get(col)).strip() for _l, r in recs if str(r.get(col) or "").strip()]
        got = {x: v for x in raw if (v := to_decimal(x, *rules[fid])[0]) is not None}
        new = [(abs(v), "%" in x) for x, v in got.items() if v]
        ref = [d for d in ref if d]
        say, part = None, lambda d: d < 1 and d != d.to_integral_value()      # a fraction: 0 < |v| < 1
        if len(ref) >= 2 and new and all(d > 1 for d in ref) and all(part(v) or p for v, p in new):
            say = "whole numbers", "fractions"
        elif len(ref) >= 2 and new and all(map(part, ref)) and all(v > 1 and not p for v, p in new):
            say = "fractions", "whole numbers"
        if say:                       # unread, as the plan must leave it: a value written from it fails below
            unresolved.append(f"{b.table}: column '{col}': the workbook holds {say[0]} "
                              f"({', '.join(map(str, ref[:2]))}) where the data gives {say[1]} ({', '.join(raw[:2])})")
            rules[fid] = (False, *rules[fid][1:])
    raws = defaultdict(set)
    for rr in reg.rows:
        raws[key_text(rr.key, bp.period.reference, start)].add(str(rr.key).strip().casefold())
    clash = {k for k, v in raws.items() if len(v) > 1}
    unique = len({_kt(rr.key, bp.period.reference, start, clash) for rr in reg.rows}) == len(reg.rows)
    own = bp.rules.key_fields.get(reg.id) or (["key"] if unique or not reg.group_field else [reg.group_field, "key"])
    if set(ident) != set(own):
        problems.append(f"{b.table}: records identified by {ident}, but {reg.id}'s identity is {list(own)}")
    labels = {x.id for x in reg.fields if x.role == "label"}
    used.update(
        {b.key_column, *b.field_map.values(), *(c for fid, c in b.label_columns.items() if fid in labels),
         *(c for fid, c in b.key_columns.items() if fid in ident), *(set(b.period_columns) & set(period_columns(recs))),
         *([b.group_column] if reg.group_field else [])} - {None})
    ignore_keys = {_kt(k, year, start, clash) for k in bp.rules.ignore_keys}
    ref_group = {rr.row: rr.group for rr in reg.rows}
    groups = {key_text(rr.group) for rr in reg.rows}
    runs = [g for i, g in enumerate(key_text(rr.group) for rr in reg.rows) if i == 0 or g != key_text(
        reg.rows[i - 1].group)]
    positional = len(set(runs)) > 1 and len(runs) == len(set(runs)) or any(
        s.kind == "subtotal" for s in reg.summaries) or any(g.source_region == reg.id and g.filter_values
                                                            for g in bp.regions)
    grows = not positional and bp.rules.region_policies.get(reg.id, {}).get("expansion") == "authorized"
    moved = {key_text(k): key_text(g) for k, g in bp.rules.region_policies.get(reg.id, {}).get("reclassify",
                                                                                              {}).items()}
    approved = bp.rules.field_bindings.get(reg.id, {})
    heads = {c.col: c.value for c in bp.cells if c.sheet == reg.sheet and c.row == hr and c.kind == "d"}
    problems += [f"{b.table}: column '{c}' feeds {n} fields of {reg.id}; a source column feeds one"
                 for c, n in Counter(b.field_map.values()).items() if n > 1]
    for fid, col in b.field_map.items():
        f = next((x for x in reg.fields if x.id == fid), None)
        fh = shown.get(fid, f and f.header)
        other = f and next((x for x in reg.fields if x is not f and x.role == "input" and same_header(
            shown.get(x.id, x.header), col) and not same_header(fh, col)), None)
        exact = f and not same_header(fh, col, kin=False) and next(
            (c for c in columns if same_header(fh, c, kin=False)), None)
        if f and exact and not other and approved.get(fid) != col:
            problems.append(f"{b.table}: column '{col}' is bound to {fh!r}, although '{exact}' is headed so")
        elif f and (other or approved.get(fid) != col and not same_header(fh, col) and
                    not same_header(fid, col)):
            (unresolved if approved.get(fid) == col else problems).append(
                f"{b.table}: column '{col}' is bound to {fh or fid!r}" + (
                    f" but is labelled like {shown.get(other.id, other.header)!r}" if other else
                    ", whose header it does not match"))
        if f and (hd := _iso_day(heads.get(f.col))) and (cd := _iso_day(col)) and hd != cd:      # week of 5 Jan
            unresolved.append(f"{b.table}: column '{col}' is dated {cd}, the field it feeds {hd}")
        want = (_scale_of(f.header) if f and _scale_of(f.header) != 1 else _scale_of(reg.title))
        said = getattr(recs, "stated", "")    # the source's title lines, file name, metadata: for columns silent
        sc = _scale_of(col) if _scale_of(col) != 1 else _scale_of(said)
        if sc != want:
            problems.append(f"{b.table}: column '{col}' is in units of {sc}" + (
                "" if sc == _scale_of(col) else f" (the source says '{said}')") + f", the field of {want}")
        cc = _ccy_of(col) or _ccy_of(said)
        fc = _ccy_of(f and f.header) or _ccy_of(f and f.unit) or _ccy_of(cur) or _ccy_of(reg.title)
        if cc and fc and cc != fc:
            problems.append(f"{b.table}: column '{col}' is in {sorted(cc)}, the field in {sorted(fc)}")
    problems += [f"{b.table}: column '{c}' is bound as a label of {fid!r}, not a label field of {reg.id}"
                 for fid, c in b.label_columns.items() if fid not in labels]
    for c in columns - set(b.field_map.values()):      # 'Currency: EUR', 'Units: 000s'
        vals = {str(r.get(c)).strip().lower() for _l, r in recs if str(r.get(c) or "").strip()}
        if vals and all(re.fullmatch(_CCY, v) for v in vals) and _ccy_of(cur) and set().union(
                *map(_ccy_of, vals)) != _ccy_of(cur):
            problems.append(f"{b.table}: column '{c}' puts the amounts in {sorted(vals)}, the region in {cur}")
        if vals and all(re.fullmatch(r"\(?(?:thousands?|millions?|billions?|000s?|k|m|mn|bn)\)?", v) for v in vals) \
                and {_scale_of(f"({v.strip('()')})") for v in vals} != {_scale_of(reg.title)}:
            problems.append(f"{b.table}: column '{c}' puts the amounts in {sorted(vals)}, the region in units of "
                            f"{_scale_of(reg.title)}")
    index: dict[str, list[int]] = defaultdict(list)
    for row in rows:
        k = _out_identity(reg, ident, row, out_model, year, start, clash)
        if k is not None:
            index[k].append(row)
    fields = {f.id: f for f in reg.fields}
    ref_cells = {(c.row, c.col): c.value for c in bp.cells if c.sheet == reg.sheet}
    ref_fmt = {(c.row, c.col): c.number_format for c in bp.cells if c.sheet == reg.sheet}
    ref_rows = {}                      # the reference's own record identities -> its row
    for rr in reg.rows:
        parts = [_kt(rr.key if fid == "key" else rr.group if fid == reg.group_field else ref_cells.get(
            (rr.row, fields[fid].col)) if fid in fields else None, bp.period.reference, start, clash) for fid in ident]
        ref_rows[None if None in parts else " | ".join(parts)] = rr.row
    consumed_rows: dict[int, list] = defaultdict(list)
    present = set()                    # identities the source holds
    kof = {}                           # source line -> its identity
    unmatched = 0                      # records neither matched to a reference row nor ignored
    kept = []                          # (label field, old name, item): a renamed record whose old name stayed
    for line, rec in recs:
        stats["records"] += 1
        le = ledger.get((b.table, line))
        parts = [_kt(rec.get(kcols.get(fid)), year, start, clash) if kcols.get(fid) else None for fid in ident]
        k = None if any(p is None for p in parts) else " | ".join(parts)
        present.add(k)
        if k is not None and k not in index and "key" in ident:
            i = ident.index("key")
            if aliases.get(parts[i]):
                alt = list(parts)
                alt[i] = aliases[parts[i]]
                if " | ".join(alt) in index:
                    k = " | ".join(alt)
        status = le.status if le else "missing"
        kof[line] = k
        unmatched += status not in ("mapped", "aggregated", "ignored")
        where = f"{b.table}:{line}"
        if status in ("mapped", "aggregated", "new"):
            hits = index.get(k or "", [])
            if any(key_text(rec.get(c)) != str(year) for c in b.period_columns):
                problems.append(f"{where} is dated {[rec.get(c) for c in b.period_columns]}, not {year}, but was "
                                f"recorded as {status}")
                continue
            if len(hits) != 1:
                problems.append(f"{where} ({rec.get(b.key_column)!r}) is recorded as {status} but "
                                f"{'no' if not hits else len(hits)} output row(s) carry its identity")
                continue
            if status == "new":
                totals = totals or _category_totals(recs, b, rules)
            if status == "new" and _subtotal(rec, totals, b, rules):
                problems.append(f"{where} ({rec.get(b.key_column)!r}) is a subtotal but was inserted as a record")
            for f in reg.fields:          # the row's category and name are the record's own
                col = {"group": b.group_column, "label": b.label_columns.get(f.id)}.get(f.role)
                ci = out_model.get(reg.sheet, hits[0], f.col)
                out = key_text(None if ci is None else ci.value)
                if col and out != key_text(rec.get(col)) and f.role == "label" and status == "mapped" and \
                        out == key_text(ref_cells.get((ref_rows.get(k), f.col))):    # kept: see below
                    kept.append((f, out, f"{where}: {f.header or f.id} is {rec.get(col)!r} in the data but {out!r} "
                                         "in the output"))
                elif col and out != key_text(rec.get(col)):     # a bound label lands like a value
                    (unresolved if f.role == "label" and status == "aggregated" else problems).append(
                        f"{where}: {f.header or f.id} is {rec.get(col)!r} in the data but {out!r} in the output")
                elif f.role == "group" and out not in groups and not (grows and status == "new" and out):
                    problems.append(f"{where}: category {ci and ci.value!r} is not one of {reg.sheet}'s")
                elif f.role == "group" and k in ref_rows and out != key_text(
                        was := ref_group.get(ref_rows[k])) and (
                        out is None or moved.get(key_text(rec.get(b.key_column))) != out):
                    problems.append(f"{where}: category {was!r} became {ci and ci.value!r} without an approved "
                                    "reclassification")
                elif f.role == "label" and status == "new" and out is None:
                    unresolved.append(f"{where}: new record {rec.get(b.key_column)!r} has no {f.header or f.id}")
            consumed_rows[hits[0]].append((line, rec, status))
        elif status == "ignored":
            if _kt(rec.get(b.key_column), year, start, clash) not in ignore_keys:
                problems.append(f"{where} ignored without an approved ignore rule")
        else:
            unresolved.append(f"{where} ({rec.get(b.key_column)!r}) {status}: {le.note if le else 'not in ledger'}")
    for f, old, item in kept:     # a name formulas look up stays while no other row keeps it (unresolved), not else
        col, status_of = b.label_columns[f.id], {line: getattr(ledger.get((b.table, line)), "status", None)
                                                 for line, _r in recs}
        renamed = {ref_rows[kof[line]]: key_text(rec.get(col)) for line, rec in recs
                   if status_of[line] == "mapped" and kof[line] is not None and kof[line] in ref_rows}
        after = {renamed.get(rr.row, key_text(ref_cells.get((rr.row, f.col)))) for rr in reg.rows
                 if rr.row in renamed or not (reg.absence == "remove" and rr.row not in {
                     ref_rows[x] for x in present if x in ref_rows})} | {
            key_text(rec.get(col)) for line, rec in recs if status_of[line] == "new"}
        if old not in after and _read_by_name(bp, reg, f.col, ref_model):
            unresolved.append(f"{item}: formulas look {old!r} up by name, and no other row keeps it")
        else:
            problems.append(item)
    same = _vs_reference(bp, reg, b, recs, year, rules)
    # the same values: the same records, or values too distinctive to all stay put (not 1s and 0.5s that rarely change)
    if len(same) > 2 and all(ok for _v, ok in same) and b.period not in (None, bp.period.reference) and (
            2 * len({v for v, _ok in same if v}) >= len(same) or not unmatched and set(ref_rows) <= present):
        unresolved.append(f"{b.table}: every value for {reg.sheet} equals the reference workbook's ({len(same)})")
    pol = bp.rules.region_policies.get(reg.id, {})
    order = date_order([v for _l, r in recs for v in r.values()])      # day/month: the table's own, else approved
    order = pol.get("date_order") if order is None else order
    by_row = {}         # (field, line) -> rule, where the field's reference cells differ by row in being percents
    for fid, col in b.field_map.items():
        fmt = {rr.row: _pct_format(ref_fmt.get((rr.row, fields[fid].col))) for rr in reg.rows if fid in fields}
        parts = defaultdict(list)
        for line, rec in recs if len(set(fmt.values())) > 1 else ():
            if kof.get(line) is not None and (r0 := ref_rows.get(kof[line])) in fmt:     # a record of no identity: none
                parts[fmt[r0]].append((line, rec.get(col)))
        for c, part in parts.items():
            rule = column_rules(cur, [v for _l, v in part], getattr(recs, "decimal_comma", False), c,
                                points(fields[fid]), col)
            by_row.update({(fid, line): rule for line, _v in part})
    for row, items in consumed_rows.items():
        if len(items) > 1 and pol.get("duplicates") != "sum":
            problems.append(f"{reg.sheet} row {row}: {len(items)} records land on one row without an approved "
                            "duplicates: sum policy")
            continue
        apart = len(items) > 1 and next((c for c in {c for _l, r, _s in items for c in r} - set(
            b.field_map.values()) if len(
            {key_text(r.get(c)) for _l, r, _s in items}) > 1 and all(_period_like(r.get(c)) for _l, r, _s in items)),
            None)
        if apart:            # records of different periods: an approved sum of duplicates did not mean a roll-up
            unresolved.append(f"{reg.sheet} row {row}: {len(items)} records summed although '{apart}' dates each "
                              "to its own period")
        for fid, col in b.field_map.items():
            f = fields.get(fid)
            if f is None:
                problems.append(f"binding field {fid} not in region {reg.id}")
                continue
            vals = []
            bad = False
            ci = out_model.get(reg.sheet, row, f.col)
            loc = f"{reg.sheet}!{cell_name(row, f.col)}"
            if f.unit == "date":            # the calendar date (and time) the source gives, exactly
                whens = {to_date(rec.get(col), order) for _l, rec, _s in items}
                want = next(iter(whens))[0] if len(whens) == 1 and next(iter(whens))[1] else None
                if want is None and not _blank(ci):
                    problems.append(f"{loc}: holds {ci.value!r} although its source date is "
                                    f"{'null' if whens == {(None, True)} else 'invalid, unclear or conflicting'}")
                elif want is not None and (ci is None or ci.kind != "d" or ci.value != want):
                    problems.append(f"{loc}: output {None if ci is None else ci.value!r} != source date {want}")
                else:
                    stats["values_ok" if want is not None else "blank_unknown"] += len(items) if want else 1
                continue
            for line, rec, _st in items:
                v, ok = to_decimal(rec.get(col), *by_row.get((fid, line), rules[fid]))
                if not ok:
                    bad = True
                    if is_date(rec.get(col)):
                        unresolved.append(f"{loc}: {b.table}:{line} gives a date, {rec.get(col)!r}, for a number")
                vals.append(v)
            if bad or (len(vals) > 1 and any(v is None for v in vals)):
                if not _blank(ci):
                    problems.append(f"{loc}: holds {ci.value!r} although its source value is invalid/incomplete")
                else:
                    stats["blank_unknown"] += 1
                continue
            if all(v is None for v in vals):
                npol = (pol.get("fields", {}).get(fid, {}) or {}).get("null_policy") or f.null_policy
                if npol == "zero":
                    want = Decimal(0)
                elif npol == "default" and f.default is not None:
                    want = Decimal(str(f.default))
                else:
                    if not _blank(ci):
                        problems.append(f"{loc}: source value is null but the cell holds {ci.value!r}")
                    else:
                        stats["blank_unknown"] += 1
                    continue
            else:
                want = sum(vals, Decimal(0))
            got = _dec(ci.value) if ci is not None and ci.kind == "n" else None
            if got is None or got != want:
                problems.append(f"{loc}: output {None if ci is None else ci.value!r} != source {want}")
            else:
                stats["values_ok"] += len(items)
    # an ignored column headed like a field the binding leaves unfed: the output keeps the reference's value there
    fed = {*b.field_map, *b.label_columns, *([reg.group_field] if b.group_column else [])}
    base = b.table.split("@FY")[0]
    for c in {c for t in ("*", base, b.table) for c in bp.rules.ignore_columns.get(t, [])}:
        for f in (f for f in reg.fields if f.role != "key" and f.id not in fed and same_header(f.header, c)):
            for row, items in consumed_rows.items():
                v, ci = items[0][1].get(c), out_model.get(reg.sheet, row, f.col)
                got = None if ci is None else ci.value
                if v is not None and ((_dec(v) != _dec(got)) if _dec(v) is not None and _dec(got) is not None else
                                      key_text(v) != key_text(got)):
                    unresolved.append(f"{reg.sheet}!{cell_name(row, f.col)}: {f.header or f.id} is {v!r} in the "
                                      f"ignored column '{c}' but {got!r} in the output")
    for row in rows:
        k = _out_identity(reg, ident, row, out_model, year, start, clash)
        ref_row = ref_rows.get(k)
        if row not in consumed_rows and ref_row is None:
            problems.append(f"{reg.sheet} row {row} is neither a source record nor a record of the reference")
            continue
        if row not in consumed_rows and reg.absence == "remove" and k not in present:
            problems.append(f"{reg.sheet} row {row}: its record is absent from the source and the approved remove "
                            "policy deletes it, but the row is still there")
            continue
        for f in reg.fields:
            if f.id in unreported and row in consumed_rows:
                _unreported(reg, f, row, out_model, unreported[f.id], problems, stats)
            elif f.role == "input" and (row not in consumed_rows or f.id not in b.field_map):
                _explain_unsourced(reg, f, row, out_model, problems, stats, unresolved,
                                   policy_ok=f.id in b.field_map or f.id in unreported,
                                   carried=None if row in consumed_rows else ref_cells.get((ref_row, f.col)))


def _period_like(v) -> bool:
    """'Jan', 'Jan-26', a date, 'Q1', 'H2 2026', 'FY2026', 2026: a value naming a period."""
    k = key_text(v) or ""
    return k.startswith("month:") or bool(re.fullmatch(r"(?:(?:q[1-4]|h[12]) ?)?(?:(?:fy|cy) ?)?(?:(?:19|20)\d\d)?", k)) and \
        k != ""


# rule R: the functions that compare a range with a name. (criterion argument, searched argument, the part of the
# range compared: its first column, first row or all of it); criteria functions take (range, criterion) pairs
_LOOKS = {"VLOOKUP": (0, 1, "col"), "HLOOKUP": (0, 1, "row"), "MATCH": (0, 1, "all"), "XMATCH": (0, 1, "all"),
          "XLOOKUP": (0, 1, "all"), "LOOKUP": (0, 1, "all"), "SUMIF": (1, 0, "all"), "COUNTIF": (1, 0, "all"),
          "AVERAGEIF": (1, 0, "all")}
_PAIRS = {"SUMIFS": 1, "COUNTIFS": 0, "AVERAGEIFS": 1, "MAXIFS": 1, "MINIFS": 1}     # first criteria range
_DATABASE = {"DSUM": 0, "DCOUNT": 0, "DCOUNTA": 0, "DGET": 0, "DAVERAGE": 0, "DMAX": 0, "DMIN": 0, "DPRODUCT": 0,
             "DSTDEV": 0, "DSTDEVP": 0, "DVAR": 0, "DVARP": 0, "GETPIVOTDATA": 1}
_COMPARE = ("=", "<>")
_TIGHT = {":", "^", "*", "/", "+", "-", "&", "%"}          # operators binding tighter than a comparison
_MAYBE = re.compile(r"[=<>]|\b(?:%s)\(" % "|".join(sorted({*_LOOKS, *_PAIRS, *_DATABASE})), re.I)   # else no read


@functools.lru_cache(maxsize=1 << 14)
def _name_reads(text: str) -> tuple:
    """The by-name reads of a formula's text (A1 references): ((range operand, part, criterion), ...), a criterion
    ('text', s), ('cell', operand) or None (anything else)."""
    if not _MAYBE.search(text[1:] if text.startswith("=") else text):
        return ()
    try:
        items = [t for t in Tokenizer(text if text.startswith("=") else "=" + text).items if t.type != Token.WSPACE]
    except Exception:
        return ()
    rng = lambda t: t is not None and t.type == Token.OPERAND and t.subtype == Token.RANGE     # noqa: E731

    def crit(arg):
        t = arg[0] if len(arg) == 1 else None
        return ("text", t.value[1:-1].replace('""', '"')) if t is not None and t.type == Token.OPERAND and \
            t.subtype == Token.TEXT else ("cell", t.value) if rng(t) else None
    out, stack = [], []           # [name, args, current arg tokens]
    for i, t in enumerate(items):
        if t.type == Token.OP_IN and t.value in _COMPARE:      # 3. a range compared with a name, anywhere
            a, b = items[i - 1] if i else None, items[i + 1] if i + 1 < len(items) else None
            before, after = items[i - 2] if i > 1 else None, items[i + 2] if i + 2 < len(items) else None
            plain_a = a is not None and a.type == Token.OPERAND and not (
                before is not None and (before.type in (Token.OP_IN, Token.OP_PRE) and before.value in _TIGHT))
            plain_b = b is not None and b.type == Token.OPERAND and not (
                after is not None and (after.type in (Token.OP_IN, Token.OP_POST) and after.value in _TIGHT))
            for x, y, px, py in ((a, b, plain_a, plain_b), (b, a, plain_b, plain_a)):
                if rng(x) and px and (":" in x.value or y is not None and y.subtype == Token.TEXT and py):
                    out.append((x.value, "all", crit([y]) if py else None))
        if t.type == Token.FUNC and t.subtype == Token.OPEN:
            if stack:
                stack[-1][2].append(None)          # a nested call: not a plain argument
            stack.append([t.value[:-1].upper().removeprefix("_XLFN.").removeprefix("_XLWS."), [], []])
        elif t.type == Token.SEP and t.subtype == Token.ARG and stack:
            stack[-1][1].append(stack[-1][2])
            stack[-1][2] = []
        elif t.type == Token.FUNC and t.subtype == Token.CLOSE and stack:
            name, args, cur = stack.pop()
            args.append(cur)
            specs = [_LOOKS[name]] if name in _LOOKS else \
                [(k + 1, k, "all") for k in range(_PAIRS[name], len(args) - 1, 2)] if name in _PAIRS else []
            for ci, ri, part in specs:            # 1. criteria ranges, 2. lookup arrays
                if ri < len(args) and len(args[ri]) == 1 and rng(args[ri][0]):
                    out.append((args[ri][0].value, part, crit(args[ci]) if ci < len(args) else None))
            k = _DATABASE.get(name)               # 4. a database range: each column, by names not told
            if k is not None and k < len(args) and len(args[k]) == 1 and rng(args[k][0]):
                out.append((args[k][0].value, "cols", None))
        elif stack:
            stack[-1][2].append(t)
    return tuple(out)


def _name_of(c, sheet, cells) -> tuple:
    """A criterion's names (rule R) and the cell it is: a text literal with no wildcard ('*', '?', '~') and no
    leading '<', '>' or '='; or one cell holding text and no formula. Else names None."""
    if c is None:
        return None, None
    if c[0] == "text":
        return (None if re.search(r"[*?~]", c[1]) or c[1][:1] in "<>=" else frozenset([c[1]])), None
    x = range_box(c[1], sheet)
    if not x or x[1] != x[2] or x[3] != x[4]:
        return None, None
    v = cells(x[0], x[1], x[3]) if cells else None
    return (frozenset([v]) if isinstance(v, str) else None), (x[0], x[1], x[3])


def name_readers(formula, sheet, row, col, tables, cells=None):
    """Rule R: each range ``formula`` (in cell ``row``, ``col`` of ``sheet``) reads by name, as (range_box, names):
    range_box (sheet, r1, c1, r2, c2), Excel Table references read as A1, whole columns and rows to the sheet's
    limits; names, the set of names it compares the range against, or None when any name cannot be told (read as
    every name). The reads: the criteria ranges of SUMIF(S), COUNTIF(S), AVERAGEIF(S), MAXIFS, MINIFS (by their
    criteria); the lookup array of VLOOKUP (its first column), HLOOKUP (its first row), MATCH, XMATCH, XLOOKUP and
    LOOKUP (by the lookup value); a range compared '=' or '<>' with a literal or one cell anywhere (SUMPRODUCT,
    SUM(IF()), FILTER...; one cell against a range of several, the cell is the name); the database of the
    D-functions and GETPIVOTDATA (one box per column of the database, names None). ``tables``: the workbook's Excel
    Tables {name: TableDef}; ``cells``: ``cells(sheet, row, col)``, a constant text cell's value (else None), so a
    one-cell criterion is named."""
    for box, names, _w in _name_reads_at(formula, sheet, row, col, tables, cells):
        yield box, names


def _name_reads_at(formula, sheet, row, col, tables, cells=None):
    """``name_readers``, each with the criterion's cell (sheet, row, col) or None."""
    f = str(formula or "")
    f = (engine_formula(f, sheet, row, tables or {}, col) or f) if "[" in f else f
    for operand, part, c in _name_reads(f):
        x = range_box(operand, sheet)
        if not x:
            continue
        s, r1, r2, c1, c2 = x
        if part == "cols":
            yield from (((s, r1, k, r2, k), None, None) for k in range(c1, c2 + 1))
            continue
        box = (s, r1, c1, r1 if part == "row" else r2, c1 if part == "col" else c2)
        yield (box, *_name_of(c, sheet, cells))


def text_cells(model):
    """``name_readers``' ``cells`` for a workbook model: a constant text cell's value."""
    def cells(sheet, row, col):
        ci = model.get(sheet, row, col)
        return ci.value if ci is not None and ci.kind == "s" else None
    return cells


def _read_by_name(bp, reg, col, model) -> bool:
    """A reference formula outside the region's rows that reads column ``col`` of those rows by name (rule R)."""
    if model is None:
        return False
    defs, cells = model.table_defs(), text_cells(model)
    return any(not (sh.casefold() == reg.sheet.casefold() and reg.first_row <= r <= reg.last_row) and
               any(x[0].casefold() == reg.sheet.casefold() and x[2] <= col <= x[4] and x[1] <= reg.last_row and x[3] >= reg.first_row
                   for x, _n in name_readers(ci.formula, sh, r, c, defs, cells))
               for sh, r, c, ci in model.formula_cells())


def _iso_day(v) -> str | None:
    """A date as 'YYYY-MM-DD': a date value, or text written so ('2026-04-06', '2026-04-06T00:00:00'); else None."""
    if hasattr(v, "year") and hasattr(v, "day"):
        return f"{v.year:04d}-{v.month:02d}-{v.day:02d}"
    m = re.fullmatch(r"(\d{4}-\d{2}-\d{2})(?:[ T]00:00(?::00)?)?", str(v or "").strip())
    return m[1] if m else None


def _name_tokens(text) -> set[str]:
    """The words a name is made of, numbers set aside: months (as 'jan'), quarters ('q1') and words of 2+ letters."""
    t = str(text or "").casefold()
    return {f"q{q}" for q in re.findall(r"(?<![a-z])q([1-4])(?!\d)", t)} | {
        next((m[:3] for m in _MONTHS if len(w) >= 3 and m.startswith(w)), w) for w in re.findall(r"[a-z]+", t)
        if len(w) >= 2}


def _region_words(bp, reg, out_model) -> set[str]:
    """Rule B: the words a region is named by, its sheet's and its title's, the title as the output writes it
    (rolled): a title naming its month or quarter gives the region's month and quarter words, not the sheet name."""
    cell = next((c for c in bp.cells if c.sheet == reg.sheet and c.kind == "s" and c.value == reg.title and
                 c.row < reg.first_row), None) if reg.title else None
    oc = out_model.get(reg.sheet, cell.row, cell.col) if cell else None
    title = oc.value if oc is not None and isinstance(oc.value, str) else reg.title or ""
    words, sheet = _name_tokens(title), _name_tokens(reg.sheet)
    periods = {m[:3] for m in _MONTHS} | {f"q{q}" for q in range(1, 5)}
    return words | (sheet - periods if words & periods or _name_tokens(reg.title) & periods else sheet)


def _other_grain(src, head) -> bool:
    """Rule B: a source column headed for another month or quarter than the output's header of its field, at the
    header's grain (both name one: months compared as months, else as quarters)."""
    a = {t[2:] for t in period_tokens(str(src or "")) if t[3] in "QM"}
    h = {t[2:] for t in period_tokens(str(head or "")) if t[3] in "QM"}
    if not a or not h:
        return False
    g = "M" if any(k == "M" for _y, k, _i in a) and any(k == "M" for _y, k, _i in h) else "Q"

    def at(ps):
        return {(y, i if k == g else (i - 1) // 3 + 1) for y, k, i in ps if k == g or k == "M"}
    return at(a) != at(h)


def _pct_format(fmt) -> bool:
    """A number format showing a percent ('0.0%'; not '"%"' quoted or '\\%' escaped)."""
    return "%" in re.sub(r'"[^"]*"|\\.', "", fmt or "")


def _month(v) -> str | None:
    k = key_text(v) or ""
    return k[-2:] if k.startswith("month:") else None


def _unreported(reg, f, row, out_model, want, problems, stats) -> None:
    """A field the data has no column for (Apr..Dec of a year-to-date source): its cell holds ``want``, what the
    approved null policy gives (zero, the default), counted as explained by that policy, never as source data."""
    ci = out_model.get(reg.sheet, row, f.col)
    if want is not None and ci is not None and ci.kind == "n" and _dec(ci.value) == want:
        stats["policy_cells"] += 1
    else:
        problems.append(f"{reg.sheet}!{cell_name(row, f.col)}: holds {None if ci is None else ci.value!r}, but the "
                        f"data has no column for {f.header or f.id} and the approved null policy gives {want}")


def _explain_unsourced(reg, f, row, out_model, problems, stats, unresolved, policy_ok=False, carried=None) -> None:
    """A region input cell with no source record is an approved zero / carried-forward value (the reference's own
    value of that record, ``carried``), or blank: unknown, left for review. Absence policies apply only where a
    bound source genuinely lacks the record (``policy_ok``)."""
    ci = out_model.get(reg.sheet, row, f.col)
    loc = f"{reg.sheet}!{cell_name(row, f.col)}"
    if _blank(ci):
        stats["blank_unknown"] += 1
        unresolved.append(f"{loc}: no source value and no approved policy fills it; left blank")
        return
    got = _dec(ci.value) if ci is not None and ci.kind == "n" else None
    if not policy_ok:
        problems.append(f"{loc}: holds {ci.value!r} but no bound source column supplies it")
        return
    if reg.absence == "zero" and got == 0:
        stats["policy_cells"] += 1
        return
    if reg.absence == "carryforward" and got is not None and got == _dec(carried):
        stats["policy_cells"] += 1
        return
    problems.append(f"{loc}: holds {ci.value!r}, not the reference's {carried!r} carried forward" if
                    reg.absence == "carryforward" else
                    f"{loc}: holds {ci.value!r} but no source record supplies it (stale prior-period data?)")


__all__ = ["reconcile", "load_inputs"]
