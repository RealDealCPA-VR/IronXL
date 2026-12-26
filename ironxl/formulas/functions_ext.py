"""Extended function library for the built-in engine.

Every function either computes Excel's documented result or raises ``Unverifiable``; there is no
"close enough". Unsupported modes (approximate matching, wildcard XLOOKUP, binary search, 1904 dates,
pre-1900-03-01 serials affected by Excel's leap-year bug, iterative financial functions) are refused.

SUBTOTAL follows Excel exactly:
* function codes 1-11 include manually hidden rows; 101-111 exclude them;
* both exclude rows hidden by a filter - indistinguishable from manual hiding in the file, so codes 1-11 over
  hidden rows on a filtered sheet are refused rather than guessed;
* cells that are themselves SUBTOTAL/AGGREGATE results are ignored (no double counting).
"""
from __future__ import annotations

import datetime as dt
import math
import re
import statistics

from . import tokenizer as T
from .evaluator import (DIV0, NA, NUM, REF, VALUE, Evaluator, ExcelError, Matrix, Unverifiable, _FUNCS, _Err,
                        _arg_num, _cells, _chars, _cmp, _extreme, _f_avg, _f_index, _f_max, _f_min,
                        _f_sum, _is_num, _numbers, _parse_number, _power, _scalar, _sum, _text, _truthy)

_NESTED = {"SUBTOTAL", "AGGREGATE"}       # a cell using either, anywhere in its formula, is not counted


# --- SUBTOTAL ------------------------------------------------------------------------------------
def _subtotal_values(ev: Evaluator, m: Matrix, code: int):
    src = ev.src
    hidden = getattr(src, "row_hidden", None)
    filtered = getattr(src, "has_filter", None)
    out = []
    for i, row in enumerate(m.rows):
        r = m.r1 + i
        is_hidden = bool(hidden(m.sheet, r)) if hidden else None
        if is_hidden is None:
            raise Unverifiable("SUBTOTAL: row visibility unknown to this source")
        if is_hidden:
            if code > 100:
                continue
            if filtered and filtered(m.sheet):
                raise Unverifiable("SUBTOTAL 1-11 over hidden rows on a filtered sheet (manual vs filter)")
        for j, x in enumerate(row):
            c = src.cell(m.sheet, r, m.c1 + j)
            if c.formula is not None and _NESTED & {T.function_name(t.text) for t in T.tokenize(c.formula)
                                                    if t.kind == T.FUNC}:
                continue
            out.append(x)
    return out


def _f_subtotal(ev, args):
    code = int(_arg_num(args, 0))
    base = code % 100 if code > 100 else code
    if not (1 <= base <= 11) or not (code <= 11 or 101 <= code <= 111):
        return VALUE
    vals = []
    for a in args[1:]:
        if not isinstance(a, Matrix):
            raise Unverifiable("SUBTOTAL of a non-reference")
        vals += _subtotal_values(ev, a, code)
    err = next((x for x in vals if isinstance(x, ExcelError)), None)
    if err:
        return err
    nums = [float(x) for x in vals if _is_num(x)]
    if base in (2, 3):
        return float(len(nums) if base == 2 else sum(x is not None for x in vals))
    if base in (7, 8, 10, 11):
        if len(nums) < (2 if base in (7, 10) else 1):
            return DIV0
        fn = {7: statistics.stdev, 8: statistics.pstdev, 10: statistics.variance, 11: statistics.pvariance}[base]
        return fn(nums)
    return {1: _f_avg, 4: _f_max, 5: _f_min, 6: _f_product, 9: _f_sum}[base](ev, nums)


# --- conditional aggregates -------------------------------------------------------------------------
_OPERATORS = ("<>", ">=", "<=", "=", ">", "<")


def _wildcard(p: str):
    if re.search(r"~(?![*?~])", p):
        raise Unverifiable("'~' not followed by a wildcard character in criteria")
    return re.compile(re.sub(r"~([*?~])|([*?])|(.)", lambda m: re.escape(m[1]) if m[1] else
                             (".*" if m[2] == "*" else ".") if m[2] else re.escape(m[3]), p, flags=re.S),
                      re.I | re.S)


def _criteria(crit):
    """A COUNTIF/SUMIF criterion as a predicate on cell values, as Excel applies it (probed against Excel)."""
    if crit is None or isinstance(crit, ExcelError):
        raise Unverifiable("blank or error criteria")
    if isinstance(crit, str) and len(crit) > 255:
        raise Unverifiable("criteria longer than 255 characters (Excel: #VALUE!)")
    op, t = "", crit
    if isinstance(crit, str):
        op = next((o for o in _OPERATORS if crit.startswith(o)), "")
        t = crit[len(op):]
        if t.upper() in ("TRUE", "FALSE"):
            t = t.upper() == "TRUE"
        elif not any(ch in t for ch in "*?") and (x := _parse_number(t)) is not None:
            t = x
    if op in ("", "=", "<>"):
        if t == "" and not isinstance(t, bool):
            test = (lambda v: v is None or v == "") if op == "" else (lambda v: v is None)
        elif isinstance(t, str) and t.upper() in T.ERRORS:
            test = lambda v: isinstance(v, ExcelError) and v.code == t.upper()      # noqa: E731
        elif isinstance(t, str):
            rx = _wildcard(t)
            test = lambda v: isinstance(v, str) and rx.fullmatch(v) is not None     # noqa: E731
        elif isinstance(t, bool):
            test = lambda v: isinstance(v, bool) and v == t     # noqa: E731
        else:
            def test(v):
                if isinstance(v, str) and _parse_number(v) is not None:
                    raise Unverifiable("numeric criteria over numeric text")
                return _is_num(v) and v == t
        return (lambda v: not test(v)) if op == "<>" else test
    if t == "" or isinstance(t, bool):
        raise Unverifiable(f"criteria {crit!r}")
    kind = str if isinstance(t, str) else (int, float)
    return lambda v: isinstance(v, kind) and not isinstance(v, bool) and _cmp(v, t, op)


def _pairs_of(args, start):
    if (len(args) - start) % 2:
        raise Unverifiable("criteria arguments must come in pairs")
    return [(args[i], args[i + 1]) for i in range(start, len(args), 2)]


def _mask(base, pairs):
    """Cells of ``base`` where every (range, criteria) pair holds, and how many never-materialised (blank)
    positions of the shape hold too."""
    ms = [base] + [rng for rng, _ in pairs]
    if not all(isinstance(m, Matrix) for m in ms):
        raise Unverifiable("criteria functions require ranges")
    if len({(m.h, m.w) for m in ms}) != 1:
        raise Unverifiable("criteria range shape mismatch")
    tests = [_criteria(_scalar(c)) for _, c in pairs]
    tuples, blank = _cells(ms)
    vals = [t[0] for t in tuples if all(f(k) for f, k in zip(tests, t[1:]))]
    return vals, (blank if all(f(None) for f in tests) else 0)


def _f_countifs(ev, args):
    vals, blank = _mask(args[0], _pairs_of(args, 0))
    return float(len(vals) + blank)


def _ifs_numbers(args):
    vals, _ = _mask(args[0], _pairs_of(args, 1))
    err = next((v for v in vals if isinstance(v, ExcelError)), None)
    if err:
        raise _Err(err)
    return [float(v) for v in vals if _is_num(v)]


def _f_sumifs(ev, args):
    return _sum(_ifs_numbers(args))


def _f_averageifs(ev, args):
    nums = _ifs_numbers(args)
    return DIV0 if not nums else _sum(nums) / len(nums)


def _single(fn):
    """SUMIF/AVERAGEIF(range, criteria, [values]) as the -IFS form."""
    return lambda ev, args: fn(ev, [args[2] if len(args) > 2 else args[0], args[0], args[1]])


_f_sumif, _f_averageif = _single(_f_sumifs), _single(_f_averageifs)
_f_maxifs, _f_minifs = _extreme(max, _ifs_numbers), _extreme(min, _ifs_numbers)


# --- lookups (exact match only) -----------------------------------------------------------------------
def _target(v):
    t = _scalar(v)
    if isinstance(t, ExcelError):
        raise _Err(t)
    if t is None:
        raise Unverifiable("blank lookup value")
    if isinstance(t, str) and any(ch in t for ch in "*?~"):
        raise Unverifiable("wildcard characters in an exact lookup value")
    return t


def _vector(m) -> tuple[list, int]:
    """A one-row/one-column range: its materialised cells (blanks never match) and its declared length."""
    if not isinstance(m, Matrix):
        raise Unverifiable("lookup over a non-reference")
    if m.h != 1 and m.w != 1:
        raise Unverifiable("lookup array must be one row or one column")
    return list(m.flat()), m.h * m.w


def _find(target, arr, search_mode):
    idx = range(len(arr)) if search_mode == 1 else range(len(arr) - 1, -1, -1)
    return next((i for i in idx if arr[i] is not None and not isinstance(arr[i], ExcelError)
                 and _cmp(arr[i], target, "=")), None)


def _modes(ev, args, i_match, i_search):
    mm, sm = _arg_num(args, i_match, 0.0), _arg_num(args, i_search, 1.0)
    if mm != 0:
        raise Unverifiable(f"lookup match_mode {mm}")
    if sm not in (1, -1):
        raise Unverifiable(f"lookup search_mode {sm}")
    return sm


def _f_xlookup(ev, args):
    target = _target(args[0])
    look, n = _vector(args[1])
    ret = args[2]
    if not isinstance(ret, Matrix):
        raise Unverifiable("XLOOKUP return array is not a reference")
    sm = _modes(ev, args, 4, 5)
    if n == 1:
        raise Unverifiable("XLOOKUP over a single cell")
    vertical = args[1].w == 1
    if (ret.h if vertical else ret.w) != n:        # the return array must run the lookup array's way
        return VALUE
    if (ret.w if vertical else ret.h) != 1:
        raise Unverifiable("XLOOKUP returning a row/column (spilled array)")
    i = _find(target, look, sm)
    if i is None:
        return _scalar(args[3]) if len(args) > 3 and args[3] is not None else NA
    return _f_index(ev, [ret, float(i + 1)] if vertical else [ret, 1.0, float(i + 1)])    # a reference


def _f_xmatch(ev, args):
    target = _target(args[0])
    arr, _ = _vector(args[1])
    i = _find(target, arr, _modes(ev, args, 2, 3))
    return NA if i is None else float(i + 1)


def _approx(target, arr, n, descending=False):
    """Approximate match (MATCH 1/-1, VLOOKUP/HLOOKUP TRUE): the last position whose value is <= target
    (>= when descending). Only over a full vector of one type, the target's, sorted the required way, and
    descending only where that value is not repeated: elsewhere Excel's binary search lands where its probes do."""
    if len(arr) != n or not all(type(v) is type(target) for v in arr) or isinstance(target, bool):
        raise Unverifiable("approximate lookup over blanks, errors or mixed types")
    op = ">=" if descending else "<="
    if not all(_cmp(a, b, op) for a, b in zip(arr, arr[1:])):
        raise Unverifiable("approximate lookup over an unsorted vector")
    i = next((i for i in range(n - 1, -1, -1) if _cmp(arr[i], target, op)), None)
    if descending and i and _cmp(arr[i - 1], arr[i], "="):
        raise Unverifiable("MATCH -1 onto repeated values")
    return i


def _f_match(ev, args):
    target = _target(args[0])
    arr, n = _vector(args[1])
    mt = _arg_num(args, 2, 1.0)
    i = _find(target, arr, 1) if mt == 0 else _approx(target, arr, n, mt < 0)
    return NA if i is None else float(i + 1)


def _table_lookup(vertical: bool):
    def f(ev, args):
        target, m = _target(args[0]), args[1]
        if not isinstance(m, Matrix):
            raise Unverifiable("lookup table is not a reference")
        k = int(_arg_num(args, 2))
        keys = [m.at(i, 0) if vertical else m.at(0, i) for i in range(m.h if vertical else m.w)]
        approx = _truthy(_scalar(args[3])) if len(args) > 3 else True
        if isinstance(approx, ExcelError):
            return approx
        i = _approx(target, keys, len(keys)) if approx else _find(target, keys, 1)
        if i is None:
            return NA
        if k < 1:
            return VALUE
        if k > (m.w if vertical else m.h):
            return REF
        return m.at(i, k - 1) if vertical else m.at(k - 1, i)
    return f


# --- logical -----------------------------------------------------------------------------------------
def _f_ifs(ev, args):
    if len(args) % 2:
        return NA
    for i in range(0, len(args), 2):
        t = _truthy(_scalar(args[i]))
        if isinstance(t, ExcelError):
            return t
        if t:
            return _scalar(args[i + 1])
    return NA


def _f_switch(ev, args):
    expr = _scalar(args[0])
    if isinstance(expr, ExcelError):
        return expr
    if expr is None:
        raise Unverifiable("SWITCH on a blank value")
    rest = args[1:]
    for i in range(0, len(rest) - 1, 2):
        v = _scalar(rest[i])
        if isinstance(v, ExcelError):
            return v
        if _cmp(v, expr, "="):
            return _scalar(rest[i + 1])
    return _scalar(rest[-1]) if len(rest) % 2 else NA      # a blank default cell gives 0, an absent one #N/A


def _is(pred):
    def f(ev, args):
        return pred(_scalar(args[0]))
    return f


# --- dates (1900 system, serials >= 61 only) -------------------------------------------------------------
_EPOCH = dt.date(1899, 12, 30)


def _date1900(ev) -> None:
    if getattr(ev.src, "date1904", False):
        raise Unverifiable("1904 date system")


def _serial_to_date(ev, args, i) -> dt.date:
    _date1900(ev)
    x = _arg_num(args, i)
    if x < 61 or x >= 2958466:
        raise Unverifiable("date serial outside the unambiguous range")
    return _EPOCH + dt.timedelta(days=int(math.floor(x)))


def _date_to_serial(make) -> float:
    """Serial of the date ``make()`` builds; #NUM! beyond year 9999 (or before year 1)."""
    try:
        s = float((make() - _EPOCH).days)
    except (ValueError, OverflowError):
        return NUM
    if s < 61:
        raise Unverifiable("date before 1900-03-01")
    return s


def _add_months(d: dt.date, n: int) -> tuple[int, int]:
    m = d.month - 1 + n
    return d.year + m // 12, m % 12 + 1


def _f_date(ev, args):
    _date1900(ev)
    y, m, d = (int(_arg_num(args, i)) for i in range(3))
    if 0 <= y < 1900:
        y += 1900
    return _date_to_serial(lambda: _excel_date(y, m, d))


def _f_edate(ev, args):
    d = _serial_to_date(ev, args, 0)
    y, m = _add_months(d, int(_arg_num(args, 1)))
    return _date_to_serial(lambda: dt.date(y, m, min(d.day, _month_end(y, m).day)))


def _month_end(y, m) -> dt.date:
    return dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)


def _f_eomonth(ev, args):
    y, m = _add_months(_serial_to_date(ev, args, 0), int(_arg_num(args, 1)))
    return _date_to_serial(lambda: _month_end(y, m))


def _excel_date(y, m, d) -> dt.date:
    """DATE(y, m, d) with Excel's month and day overflow (DATE(2015,2,31) is 3 March)."""
    return dt.date(y + (m - 1) // 12, (m - 1) % 12 + 1, 1) + dt.timedelta(days=d - 1)


def _f_datedif(ev, args):
    unit = _scalar(args[2])
    if isinstance(unit, ExcelError):
        return unit
    return datedif(_serial_to_date(ev, args, 0), _serial_to_date(ev, args, 1), unit)


def datedif(a: dt.date, b: dt.date, unit):
    """DATEDIF, checked against Excel on 665 date pairs, month ends and leap days included (MD's negative
    results too). Shared with the ``formulas`` engine, whose own DATEDIF differs from Excel's."""
    if not isinstance(unit, str):
        raise Unverifiable("DATEDIF unit is not text")
    if a > b:
        return NUM
    u = unit.upper()
    months = (b.year - a.year) * 12 + b.month - a.month - (b.day < a.day)
    if u == "YD":         # days after the last whole year: Excel's count over a leap day follows no rule found
        s_, e_, feb = (a.month, a.day), (b.month, b.day), ((2, 28), (3, 1))
        if s_ <= feb[0] and e_ >= feb[1] or e_ < s_ and (s_ <= feb[0] or e_ >= feb[1]) or (2, 29) in (s_, e_):
            raise Unverifiable("DATEDIF YD across the end of February")
        return float((dt.date(2001 + (e_ < s_), *e_) - dt.date(2001, *s_)).days)
    if u == "MD":
        return float(b.day - a.day if b.day >= a.day else (b - _excel_date(b.year, b.month - 1, a.day)).days)
    r = {"D": (b - a).days, "M": months, "Y": months // 12, "YM": months % 12}.get(u)
    return NUM if r is None else float(r)


# --- financial (closed-form only) ----------------------------------------------------------------------
def _nums(ev, args, defaults=(None, None, None, 0.0, 0.0)):
    v = [_arg_num(args, i, d) for i, d in enumerate(defaults)]
    return v[:-1] + [1 if v[-1] else 0]     # type: any non-zero means "at the start of the period"


def _pmt(rate, nper, pv, fv, typ):
    if rate == 0:
        return -(pv + fv) / nper
    f = (1 + rate) ** nper
    return -(rate * (pv * f + fv)) / ((1 + rate * typ) * (f - 1))


def _fv(rate, nper, pmt, pv, typ):
    if rate == 0:
        return -(pv + pmt * nper)
    f = (1 + rate) ** nper
    return -(pv * f + pmt * (1 + rate * typ) * (f - 1) / rate)


def _f_pmt(ev, args):
    rate, nper, pv, fv, typ = _nums(ev, args)
    return NUM if nper == 0 else _pmt(rate, nper, pv, fv, typ)


def _f_fv(ev, args):
    return _fv(*_nums(ev, args))


def _ipmt(ev, args):
    """(IPMT, PMT) for IPMT/PPMT(rate, per, nper, pv, [fv], [type]): interest is the rate on the balance
    after per-1 payments; a type-1 payment falls before that period's interest accrues."""
    rate, per, nper, pv, fv, typ = _nums(ev, args, (None, None, None, None, 0.0, 0.0))
    if not 1 <= per < nper + 1:       # Excel's bound: a fractional last period is accepted
        raise _Err(NUM)
    pmt = _pmt(rate, nper, pv, fv, typ)
    if typ and per == 1:
        return 0.0, pmt
    return _fv(rate, per - 1, pmt, pv, typ) * rate / (1 + rate * typ), pmt


def _f_ipmt(ev, args):
    return _ipmt(ev, args)[0]


def _f_ppmt(ev, args):
    i, pmt = _ipmt(ev, args)
    return pmt - i


def _f_pv(ev, args):
    rate, nper, pmt, fv, typ = _nums(ev, args)
    if rate == 0:
        return -(fv + pmt * nper)
    f = (1 + rate) ** nper
    return -(fv + pmt * (1 + rate * typ) * (f - 1) / rate) / f


def _f_npv(ev, args):
    rate = _arg_num(args, 0)
    if rate == -1:
        return DIV0
    if any(a is None for a in args):
        raise Unverifiable("NPV with an empty argument")
    vals = _numbers(args[1:])
    if isinstance(vals, ExcelError):
        return vals
    return _sum(v / (1 + rate) ** (i + 1) for i, v in enumerate(vals))


# --- maths / text ------------------------------------------------------------------------------------
def _f_product(ev, args):
    if any(a is None for a in args):
        raise Unverifiable("PRODUCT with an empty argument (Excel skips it)")
    nums = _numbers(args)
    return nums if isinstance(nums, ExcelError) else (math.prod(nums) if nums else 0.0)


def _f_median(ev, args):
    nums = _numbers(args)
    if isinstance(nums, ExcelError):
        return nums
    return NUM if not nums else float(statistics.median(nums))


def _unary(fn, domain=lambda x: True):
    def f(ev, args):
        x = _arg_num(args, 0)
        if not domain(x):
            return NUM
        try:
            return fn(x)
        except OverflowError:
            return NUM
    return f


def _f_mid(ev, args):
    s = _scalar(args[0])
    if isinstance(s, ExcelError):
        return s
    st, n = _arg_num(args, 1), _arg_num(args, 2)
    if st < 1 or n < 0:
        return VALUE
    s = _chars(s)
    return s[int(st) - 1:int(st) - 1 + int(n)]


def _f_substitute(ev, args):
    s, old, new = (_scalar(a) for a in args[:3])
    for v in (s, old, new):
        if isinstance(v, ExcelError):
            return v
    s, old, new = _text(s), _text(old), _text(new)
    if len(args) > 3:
        k = int(_arg_num(args, 3))
        if k < 1:
            return VALUE
        idx = -1
        for _ in range(k):
            idx = s.find(old, idx + 1)
            if idx < 0:
                return s
        return s[:idx] + new + s[idx + len(old):] if old else s
    return s.replace(old, new) if old else s


def _f_exact(ev, args):
    a, b = _scalar(args[0]), _scalar(args[1])
    for v in (a, b):
        if isinstance(v, ExcelError):
            return v
    return _text(a) == _text(b)


def _date_part(attr):
    return lambda ev, args: float(getattr(_serial_to_date(ev, args, 0), attr))


EXT = {
    "SUBTOTAL": _f_subtotal, "COUNTIF": lambda ev, args: _f_countifs(ev, args[:2]), "COUNTIFS": _f_countifs,
    "SUMIF": _f_sumif, "SUMIFS": _f_sumifs, "AVERAGEIF": _f_averageif, "AVERAGEIFS": _f_averageifs,
    "MAXIFS": _f_maxifs, "MINIFS": _f_minifs, "XLOOKUP": _f_xlookup, "XMATCH": _f_xmatch, "MATCH": _f_match,
    "VLOOKUP": _table_lookup(True), "HLOOKUP": _table_lookup(False), "IFS": _f_ifs, "SWITCH": _f_switch,
    "ISBLANK": _is(lambda v: v is None), "ISNUMBER": _is(_is_num), "ISTEXT": _is(lambda v: isinstance(v, str)),
    "ISERROR": _is(lambda v: isinstance(v, ExcelError)), "ISNA": _is(lambda v: v == NA),
    "ISLOGICAL": _is(lambda v: isinstance(v, bool)),
    "DATE": _f_date, "DATEDIF": _f_datedif, "YEAR": _date_part("year"), "MONTH": _date_part("month"), "DAY": _date_part("day"),
    "EDATE": _f_edate, "EOMONTH": _f_eomonth,
    "PMT": _f_pmt, "FV": _f_fv, "PV": _f_pv, "IPMT": _f_ipmt, "PPMT": _f_ppmt, "NPV": _f_npv,
    "PRODUCT": _f_product, "MEDIAN": _f_median,
    "SQRT": _unary(math.sqrt, lambda x: x >= 0), "SIGN": _unary(lambda x: float((x > 0) - (x < 0))),
    "LN": _unary(math.log, lambda x: x > 0), "EXP": _unary(math.exp),
    "LOG10": _unary(math.log10, lambda x: x > 0),
    "POWER": lambda ev, args: _power(_arg_num(args, 0), _arg_num(args, 1)),
    "MID": _f_mid, "SUBSTITUTE": _f_substitute, "EXACT": _f_exact,
}


def install() -> None:
    _FUNCS.update(EXT)
