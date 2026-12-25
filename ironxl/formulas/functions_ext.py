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

from .evaluator import (DIV0, NA, NUM, REF, VALUE, Evaluator, ExcelError, Matrix, Unverifiable, _FUNCS,
                        _cmp, _criteria, _num, _one, _pairs, _text, _truthy)

_NESTED = re.compile(r"^\s*=?\s*(?:_xlfn\.)?(SUBTOTAL|AGGREGATE)\s*\(", re.I)


def _is_number(x) -> bool:
    return isinstance(x, (int, float)) and not isinstance(x, bool)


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
            if c.formula is not None and _NESTED.match(c.formula):
                continue
            out.append(x)
    return out


def _f_subtotal(ev, args):
    code = _num(_one(ev, args[0]))
    if isinstance(code, ExcelError):
        return code
    code = int(code)
    base = code % 100 if code > 100 else code
    if not (1 <= base <= 11) or not (code <= 11 or 101 <= code <= 111):
        return VALUE
    vals = []
    for a in args[1:]:
        if not isinstance(a, Matrix):
            raise Unverifiable("SUBTOTAL of a non-reference")
        vals += _subtotal_values(ev, a, code)
    for x in vals:
        if isinstance(x, ExcelError):
            return x
    nums = [float(x) for x in vals if _is_number(x)]
    if base == 1:
        return DIV0 if not nums else math.fsum(nums) / len(nums)
    if base == 2:
        return float(len(nums))
    if base == 3:
        return float(sum(1 for x in vals if x is not None))
    if base == 4:
        return max(nums) if nums else 0.0
    if base == 5:
        return min(nums) if nums else 0.0
    if base == 6:
        return math.prod(nums) if nums else 0.0
    if base == 9:
        return math.fsum(nums)
    if base in (7, 10):
        if len(nums) < 2:
            return DIV0
        return statistics.stdev(nums) if base == 7 else statistics.variance(nums)
    if not nums:
        return DIV0
    return statistics.pstdev(nums) if base == 8 else statistics.pvariance(nums)


# --- conditional aggregates -------------------------------------------------------------------------
def _mask(ev, base, pairs):
    vals = list(base.flat()) if isinstance(base, Matrix) else [base]
    mask = [True] * len(vals)
    for rng, crit in pairs:
        _, keys = _pairs(base, rng)
        test = _criteria(_one(ev, crit))
        mask = [m and test(k) for m, k in zip(mask, keys)]
    return vals, mask


def _pairs_of(args, start):
    if (len(args) - start) % 2:
        raise Unverifiable("criteria arguments must come in pairs")
    return [(args[i], args[i + 1]) for i in range(start, len(args), 2)]


def _f_countifs(ev, args):
    if not isinstance(args[0], Matrix):
        raise Unverifiable("COUNTIFS requires ranges")
    vals, mask = _mask(ev, args[0], _pairs_of(args, 0))
    return float(sum(mask))


def _ifs_numbers(ev, args, start):
    base = args[0]
    if not isinstance(base, Matrix):
        raise Unverifiable("criteria functions require ranges")
    vals, mask = _mask(ev, base, _pairs_of(args, start))
    return [float(v) for v, m in zip(vals, mask) if m and _is_number(v)]


def _f_averageifs(ev, args):
    nums = _ifs_numbers(ev, args, 1)
    return DIV0 if not nums else math.fsum(nums) / len(nums)


def _f_averageif(ev, args):
    rng, crit = args[0], args[1]
    avg = args[2] if len(args) > 2 else rng
    return _f_averageifs(ev, [avg, rng, crit])


def _f_maxifs(ev, args):
    nums = _ifs_numbers(ev, args, 1)
    return max(nums) if nums else 0.0


def _f_minifs(ev, args):
    nums = _ifs_numbers(ev, args, 1)
    return min(nums) if nums else 0.0


# --- lookups ----------------------------------------------------------------------------------------
def _vector(m) -> list:
    if not isinstance(m, Matrix):
        raise Unverifiable("lookup over a non-reference")
    if len(m.rows) == 1:
        return list(m.rows[0])
    if all(len(r) == 1 for r in m.rows):
        return [r[0] for r in m.rows]
    raise Unverifiable("lookup array must be one row or one column")


def _find(target, arr, search_mode):
    if isinstance(target, str) and any(ch in target for ch in "*?~"):
        raise Unverifiable("wildcard characters in an exact lookup value")
    idx = range(len(arr)) if search_mode == 1 else range(len(arr) - 1, -1, -1)
    for i in idx:
        x = arr[i]
        if x is None:
            continue
        if isinstance(x, ExcelError):
            continue
        if _cmp(x, target, "="):
            return i
    return None


def _modes(ev, args, i_match, i_search):
    mm = int(_num(_one(ev, args[i_match]))) if len(args) > i_match and args[i_match] is not None else 0
    sm = int(_num(_one(ev, args[i_search]))) if len(args) > i_search and args[i_search] is not None else 1
    if mm != 0:
        raise Unverifiable(f"lookup match_mode {mm}")
    if sm not in (1, -1):
        raise Unverifiable(f"lookup search_mode {sm}")
    return sm


def _f_xlookup(ev, args):
    target = _one(ev, args[0])
    if isinstance(target, ExcelError):
        return target
    look = _vector(args[1])
    ret = args[2]
    if not isinstance(ret, Matrix):
        raise Unverifiable("XLOOKUP return array is not a reference")
    sm = _modes(ev, args, 4, 5)
    i = _find(target, look, sm)
    if i is None:
        if len(args) > 3 and args[3] is not None:
            return _one(ev, args[3])
        return NA
    if len(ret.rows) == len(look) and all(len(r) == 1 for r in ret.rows):
        return ret.rows[i][0]
    if len(ret.rows) == 1 and len(ret.rows[0]) == len(look):
        return ret.rows[0][i]
    if len(ret.rows) == len(look) or (len(ret.rows) and len(ret.rows[0]) == len(look)):
        raise Unverifiable("XLOOKUP returning a row/column (spilled array)")
    return VALUE


def _f_xmatch(ev, args):
    target = _one(ev, args[0])
    if isinstance(target, ExcelError):
        return target
    arr = _vector(args[1])
    sm = _modes(ev, args, 2, 3)
    i = _find(target, arr, sm)
    return NA if i is None else float(i + 1)


def _f_hlookup(ev, args):
    target, rng = _one(ev, args[0]), args[1]
    row = int(_num(_one(ev, args[2])))
    exact = len(args) > 3 and _truthy(_one(ev, args[3])) is False
    if not exact:
        raise Unverifiable("approximate HLOOKUP")
    if not isinstance(rng, Matrix) or not rng.rows:
        raise Unverifiable("HLOOKUP of non-range")
    if row < 1:
        return VALUE
    if row > len(rng.rows):
        return REF
    i = _find(target, list(rng.rows[0]), 1)
    return NA if i is None else rng.rows[row - 1][i]


# --- logical -----------------------------------------------------------------------------------------
def _f_ifs(ev, args):
    if len(args) % 2:
        return NA
    for i in range(0, len(args), 2):
        t = _truthy(_one(ev, args[i]))
        if isinstance(t, ExcelError):
            return t
        if t:
            return _one(ev, args[i + 1])
    return NA


def _f_switch(ev, args):
    expr = _one(ev, args[0])
    if isinstance(expr, ExcelError):
        return expr
    rest = args[1:]
    default = rest[-1] if len(rest) % 2 else None
    for i in range(0, len(rest) - (len(rest) % 2), 2):
        if _cmp(_one(ev, rest[i]), expr, "="):
            return _one(ev, rest[i + 1])
    return _one(ev, default) if default is not None else NA


def _is(pred):
    def f(ev, args):
        return pred(_one(ev, args[0]))
    return f


# --- dates (1900 system, serials >= 61 only) -------------------------------------------------------------
_EPOCH = dt.date(1899, 12, 30)


def _date_ok(ev):
    if getattr(ev.src, "date1904", False):
        raise Unverifiable("1904 date system")


def _serial_to_date(ev, v) -> dt.date:
    _date_ok(ev)
    x = _num(v)
    if isinstance(x, ExcelError):
        raise _Err(x)
    if x < 61 or x >= 2958466:
        raise Unverifiable("date serial outside the unambiguous range")
    return _EPOCH + dt.timedelta(days=int(math.floor(x)))


def _date_to_serial(d: dt.date) -> float:
    s = float((d - _EPOCH).days)
    if s < 61:
        raise Unverifiable("date before 1900-03-01")
    return s


class _Err(Exception):
    def __init__(self, e):
        self.e = e


def _guard(fn):
    def f(ev, args):
        try:
            return fn(ev, args)
        except _Err as exc:
            return exc.e
    return f


def _add_months(d: dt.date, n: int) -> tuple[int, int]:
    m = d.month - 1 + n
    return d.year + m // 12, m % 12 + 1


@_guard
def _f_date(ev, args):
    _date_ok(ev)
    y, m, d = (_num(_one(ev, a)) for a in args[:3])
    for v in (y, m, d):
        if isinstance(v, ExcelError):
            return v
    y, m, d = int(y), int(m), int(d)
    if y < 1900:
        if 0 <= y < 1900:
            y += 1900
        else:
            return NUM
    yy, mm = y + (m - 1) // 12, (m - 1) % 12 + 1
    try:
        base = dt.date(yy, mm, 1)
    except ValueError:
        return NUM
    return _date_to_serial(base + dt.timedelta(days=d - 1))


@_guard
def _f_year(ev, args):
    return float(_serial_to_date(ev, _one(ev, args[0])).year)


@_guard
def _f_month(ev, args):
    return float(_serial_to_date(ev, _one(ev, args[0])).month)


@_guard
def _f_day(ev, args):
    return float(_serial_to_date(ev, _one(ev, args[0])).day)


@_guard
def _f_edate(ev, args):
    d = _serial_to_date(ev, _one(ev, args[0]))
    n = _num(_one(ev, args[1]))
    if isinstance(n, ExcelError):
        return n
    y, m = _add_months(d, int(n))
    last = (dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)).day
    return _date_to_serial(dt.date(y, m, min(d.day, last)))


@_guard
def _f_eomonth(ev, args):
    d = _serial_to_date(ev, _one(ev, args[0]))
    n = _num(_one(ev, args[1]))
    if isinstance(n, ExcelError):
        return n
    y, m = _add_months(d, int(n))
    return _date_to_serial(dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1))


# --- financial (closed-form only) ----------------------------------------------------------------------
def _nums(ev, args, n, defaults=()):
    out = []
    for i in range(n):
        if i < len(args) and args[i] is not None:
            v = _num(_one(ev, args[i]))
        elif i - (n - len(defaults)) >= 0:
            v = defaults[i - (n - len(defaults))]
        else:
            raise Unverifiable("missing required argument")
        if isinstance(v, ExcelError):
            raise _Err(v)
        out.append(v)
    return out


@_guard
def _f_pmt(ev, args):
    rate, nper, pv, fv, typ = _nums(ev, args, 5, (0.0, 0.0))
    if nper == 0:
        return NUM
    if rate == 0:
        return -(pv + fv) / nper
    f = (1 + rate) ** nper
    return -(rate * (pv * f + fv)) / ((1 + rate * (1 if typ else 0)) * (f - 1))


@_guard
def _f_fv(ev, args):
    rate, nper, pmt, pv, typ = _nums(ev, args, 5, (0.0, 0.0))
    if rate == 0:
        return -(pv + pmt * nper)
    f = (1 + rate) ** nper
    return -(pv * f + pmt * (1 + rate * (1 if typ else 0)) * (f - 1) / rate)


@_guard
def _f_pv(ev, args):
    rate, nper, pmt, fv, typ = _nums(ev, args, 5, (0.0, 0.0))
    if rate == 0:
        return -(fv + pmt * nper)
    f = (1 + rate) ** nper
    return -(fv + pmt * (1 + rate * (1 if typ else 0)) * (f - 1) / rate) / f


def _f_npv(ev, args):
    rate = _num(_one(ev, args[0]))
    if isinstance(rate, ExcelError):
        return rate
    if rate == -1:
        return DIV0
    vals = Evaluator._numbers(args[1:])
    if isinstance(vals, ExcelError):
        return vals
    return math.fsum(v / (1 + rate) ** (i + 1) for i, v in enumerate(vals))


# --- maths / text ------------------------------------------------------------------------------------
def _f_product(ev, args):
    nums = Evaluator._numbers(args)
    return nums if isinstance(nums, ExcelError) else (math.prod(nums) if nums else 0.0)


def _f_median(ev, args):
    nums = Evaluator._numbers(args)
    if isinstance(nums, ExcelError):
        return nums
    return NUM if not nums else float(statistics.median(nums))


def _unary(fn, domain=lambda x: True):
    def f(ev, args):
        x = _num(_one(ev, args[0]))
        if isinstance(x, ExcelError):
            return x
        return fn(x) if domain(x) else NUM
    return f


def _f_power(ev, args):
    a, b = _num(_one(ev, args[0])), _num(_one(ev, args[1]))
    for v in (a, b):
        if isinstance(v, ExcelError):
            return v
    if a == 0 and b < 0:
        return DIV0
    if a < 0 and b != int(b):
        return NUM
    return float(a ** b)


def _f_mid(ev, args):
    s = _one(ev, args[0])
    if isinstance(s, ExcelError):
        return s
    st, n = _num(_one(ev, args[1])), _num(_one(ev, args[2]))
    for v in (st, n):
        if isinstance(v, ExcelError):
            return v
    if st < 1 or n < 0:
        return VALUE
    s = _text(s)
    return s[int(st) - 1:int(st) - 1 + int(n)]


def _f_substitute(ev, args):
    s, old, new = (_one(ev, a) for a in args[:3])
    for v in (s, old, new):
        if isinstance(v, ExcelError):
            return v
    s, old, new = _text(s), _text(old), _text(new)
    if len(args) > 3:
        k = int(_num(_one(ev, args[3])))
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
    a, b = _one(ev, args[0]), _one(ev, args[1])
    for v in (a, b):
        if isinstance(v, ExcelError):
            return v
    return _text(a) == _text(b)


EXT = {
    "SUBTOTAL": _f_subtotal, "COUNTIFS": _f_countifs, "AVERAGEIF": _f_averageif, "AVERAGEIFS": _f_averageifs,
    "MAXIFS": _f_maxifs, "MINIFS": _f_minifs, "XLOOKUP": _f_xlookup, "XMATCH": _f_xmatch, "HLOOKUP": _f_hlookup,
    "IFS": _f_ifs, "SWITCH": _f_switch,
    "ISBLANK": _is(lambda v: v is None), "ISNUMBER": _is(_is_number), "ISTEXT": _is(lambda v: isinstance(v, str)),
    "ISERROR": _is(lambda v: isinstance(v, ExcelError)), "ISNA": _is(lambda v: v == NA),
    "ISLOGICAL": _is(lambda v: isinstance(v, bool)),
    "DATE": _f_date, "YEAR": _f_year, "MONTH": _f_month, "DAY": _f_day, "EDATE": _f_edate, "EOMONTH": _f_eomonth,
    "PMT": _f_pmt, "FV": _f_fv, "PV": _f_pv, "NPV": _f_npv,
    "PRODUCT": _f_product, "MEDIAN": _f_median,
    "SQRT": _unary(math.sqrt, lambda x: x >= 0), "SIGN": _unary(lambda x: float((x > 0) - (x < 0))),
    "LN": _unary(math.log, lambda x: x > 0), "EXP": _unary(math.exp, lambda x: x < 709),
    "LOG10": _unary(math.log10, lambda x: x > 0), "POWER": _f_power,
    "MID": _f_mid, "SUBSTITUTE": _f_substitute, "EXACT": _f_exact,
}


def install() -> None:
    _FUNCS.update(EXT)
    for k in EXT:
        _FUNCS["_XLFN." + k] = EXT[k]
