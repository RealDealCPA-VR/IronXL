"""Built-in calculation oracle for a certified subset of Excel functions.

This is *not* an attempt to re-implement Excel. It evaluates the functions listed in
``SUPPORTED_FUNCTIONS`` with Excel semantics (blank -> 0 in arithmetic, text ignored by SUM over
ranges, error propagation, case-insensitive comparison). Anything else raises
:class:`Unverifiable`, and the cell is reported as *unverifiable*, never as verified.
"""
from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Callable, Protocol

from . import parser as P
from .references import Ref, parse_ref

ENGINE_NAME = "ironxl-builtin"
ENGINE_VERSION = "1.0"


class Unverifiable(Exception):
    """Evaluation needs a function/feature outside the certified subset."""


class CircularReference(Exception):
    pass


@dataclass(frozen=True)
class ExcelError:
    code: str

    def __str__(self) -> str:
        return self.code


DIV0 = ExcelError("#DIV/0!")
VALUE = ExcelError("#VALUE!")
NA = ExcelError("#N/A")
REF = ExcelError("#REF!")
NAME = ExcelError("#NAME?")
NUM = ExcelError("#NUM!")


@dataclass
class Matrix:
    rows: list[list]
    sheet: str | None = None
    r1: int = 0
    c1: int = 0

    def flat(self):
        for row in self.rows:
            yield from row


@dataclass
class Cell:
    value: object = None          # float | str | bool | ExcelError | None
    formula: str | None = None


class CellSource(Protocol):
    def cell(self, sheet: str, row: int, col: int) -> Cell: ...
    def sheet_names(self) -> list[str]: ...
    def defined_name(self, name: str, sheet: str | None) -> str | None: ...
    def used_bounds(self, sheet: str) -> tuple[int, int]: ...


VOLATILE = {"NOW", "TODAY", "RAND", "RANDBETWEEN", "OFFSET", "INDIRECT", "INFO", "CELL"}


def _num(v):
    """Coerce a scalar to number for arithmetic (Excel rules)."""
    if isinstance(v, ExcelError):
        return v
    if v is None:
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip()
        if s == "":
            return VALUE
        try:
            return float(s.replace(",", ""))
        except ValueError:
            return VALUE
    return VALUE


def _text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        if v == int(v) and abs(v) < 1e15:
            return str(int(v))
        return repr(v)
    return str(v)


def _truthy(v):
    if isinstance(v, ExcelError):
        return v
    if isinstance(v, bool):
        return v
    if v is None:
        return False
    if isinstance(v, (int, float)):
        return v != 0
    if isinstance(v, str):
        if v.upper() == "TRUE":
            return True
        if v.upper() == "FALSE":
            return False
        return VALUE
    return VALUE


def _cmp(a, b, op: str):
    # Excel ordering: numbers < text < booleans; text compare is case-insensitive.
    def rank(x):
        if x is None:
            return 0
        if isinstance(x, bool):
            return 3
        if isinstance(x, (int, float)):
            return 1
        return 2
    if a is None and isinstance(b, str):
        a = ""
    if b is None and isinstance(a, str):
        b = ""
    if a is None and isinstance(b, (int, float)) and not isinstance(b, bool):
        a = 0.0
    if b is None and isinstance(a, (int, float)) and not isinstance(a, bool):
        b = 0.0
    if a is None and isinstance(b, bool):
        a = False
    if b is None and isinstance(a, bool):
        b = False
    ra, rb = rank(a), rank(b)
    if ra != rb:
        ka, kb = ra, rb
    elif isinstance(a, str):
        ka, kb = a.lower(), b.lower()
    else:
        ka, kb = a, b
    return {"=": ka == kb, "<>": ka != kb, "<": ka < kb, ">": ka > kb, "<=": ka <= kb, ">=": ka >= kb}[op]


def _criteria(crit) -> Callable[[object], bool]:
    """SUMIF/COUNTIF criteria: '>5', '<>x', 'abc', 5, wildcards * ?."""
    import fnmatch
    if isinstance(crit, (int, float)) and not isinstance(crit, bool):
        return lambda v: isinstance(v, (int, float)) and not isinstance(v, bool) and float(v) == float(crit)
    s = _text(crit)
    op = "="
    for cand in ("<>", ">=", "<=", "=", ">", "<"):
        if s.startswith(cand):
            op, s = cand, s[len(cand):]
            break
    try:
        target = float(s)
        numeric = True
    except ValueError:
        numeric = False
    if numeric:
        def f(v):
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                return _cmp(float(v), target, op)
            return op == "<>"
        return f
    if op in ("=", "<>") and any(ch in s for ch in "*?"):
        pat = s.lower()
        def g(v):
            m = fnmatch.fnmatchcase(_text(v).lower(), pat)
            return m if op == "=" else not m
        return g
    if op == "=" and s == "":
        return lambda v: v is None or v == ""
    return lambda v: isinstance(v, str) and _cmp(v, s, op) if op in ("=", "<>") else (
        isinstance(v, str) and _cmp(v, s, op))


def _round_half_away(x: float, digits: int) -> float:
    m = 10 ** digits
    return math.copysign(math.floor(abs(x) * m + 0.5 + 1e-9) / m, x)


class Evaluator:
    def __init__(self, source: CellSource):
        self.src = source
        self.cache: dict[tuple[str, int, int], object] = {}
        self._stack: set[tuple[str, int, int]] = set()
        self.functions_used: set[str] = set()

    # -- public ------------------------------------------------------------------------------
    def value(self, sheet: str, row: int, col: int):
        key = (sheet, row, col)
        if key in self.cache:
            return self.cache[key]
        c = self.src.cell(sheet, row, col)
        if c.formula is None:
            v = c.value
            if isinstance(v, int) and not isinstance(v, bool):
                v = float(v)
            return v
        if key in self._stack:
            raise CircularReference(f"{sheet}!R{row}C{col}")
        self._stack.add(key)
        try:
            v = self.evaluate(c.formula, sheet)
        finally:
            self._stack.discard(key)
        if isinstance(v, Matrix):
            v = v.rows[0][0] if v.rows and v.rows[0] else None
        if v is None:
            v = 0.0     # a formula pointing at a blank cell displays 0
        self.cache[key] = v
        return v

    def evaluate(self, formula: str, sheet: str):
        try:
            node = P.parse(formula)
        except P.ParseError as exc:     # syntax outside the parser (LAMBDA calls, etc.): never guessed
            raise Unverifiable(f"formula syntax not supported: {exc}") from exc
        return self._eval(node, sheet)

    # -- internals ---------------------------------------------------------------------------
    def _ref_value(self, ref: Ref, sheet: str):
        if ref.is_error:
            return REF
        if ref.is_external:
            raise Unverifiable("external workbook reference")
        if ref.is_3d:
            raise Unverifiable("3-D reference")
        sh = ref.resolved_sheet(sheet)
        if sh not in self.src.sheet_names():
            return REF
        if ref.end is None:
            return self.value(sh, ref.start.row, ref.start.col)
        r1, c1, r2, c2 = ref.bounds()
        mr, mc = self.src.used_bounds(sh)
        r2, c2 = min(r2, max(mr, r1)), min(c2, max(mc, c1))
        if (r2 - r1 + 1) * (c2 - c1 + 1) > 2_000_000:
            raise Unverifiable("range too large for oracle")
        rows = [[self.value(sh, r, c) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]
        return Matrix(rows, sh, r1, c1)

    def _scalar(self, v):
        if isinstance(v, Matrix):
            if len(v.rows) == 1 and len(v.rows[0]) == 1:
                return v.rows[0][0]
            raise Unverifiable("implicit intersection / array result")
        return v

    def _eval(self, n: P.Node, sheet: str):
        if isinstance(n, P.Num):
            return n.value
        if isinstance(n, P.Str):
            return n.value
        if isinstance(n, P.Bool):
            return n.value
        if isinstance(n, P.Err):
            return ExcelError(n.code)
        if isinstance(n, P.Missing):
            return None
        if isinstance(n, P.RefNode):
            return self._ref_value(n.ref, sheet)
        if isinstance(n, P.Name):
            target = self.src.defined_name(n.name, sheet)
            if target is None:
                return NAME
            ref = parse_ref(target.lstrip("="))
            if ref is not None:
                return self._ref_value(ref, sheet)
            return self.evaluate(target.lstrip("="), sheet)
        if isinstance(n, P.Unary):
            v = _num(self._scalar(self._eval(n.operand, sheet)))
            if isinstance(v, ExcelError):
                return v
            return -v if n.op == "-" else v
        if isinstance(n, P.Percent):
            v = _num(self._scalar(self._eval(n.operand, sheet)))
            return v if isinstance(v, ExcelError) else v / 100.0
        if isinstance(n, P.Binary):
            return self._binary(n, sheet)
        if isinstance(n, P.Func):
            return self._func(n, sheet)
        raise Unverifiable(f"unsupported construct {type(n).__name__}")

    def _binary(self, n: P.Binary, sheet: str):
        if n.op in (":", " "):
            raise Unverifiable("range operator on computed operands")
        a = self._scalar(self._eval(n.left, sheet))
        b = self._scalar(self._eval(n.right, sheet))
        if isinstance(a, ExcelError):
            return a
        if isinstance(b, ExcelError):
            return b
        if n.op == "&":
            return _text(a) + _text(b)
        if n.op in ("=", "<>", "<", ">", "<=", ">="):
            return _cmp(a, b, n.op)
        x, y = _num(a), _num(b)
        if isinstance(x, ExcelError):
            return x
        if isinstance(y, ExcelError):
            return y
        if n.op == "+":
            return x + y
        if n.op == "-":
            return x - y
        if n.op == "*":
            return x * y
        if n.op == "/":
            return DIV0 if y == 0 else x / y
        if n.op == "^":
            try:
                return float(x ** y)
            except (OverflowError, ZeroDivisionError, ValueError):
                return NUM
        raise Unverifiable(f"operator {n.op}")

    # functions -----------------------------------------------------------------------------
    def _args_values(self, args, sheet):
        return [self._eval(a, sheet) for a in args]

    @staticmethod
    def _numbers(vals, *, direct_text_counts=True):
        """Collect numbers per Excel aggregate rules. Returns list or ExcelError."""
        out = []
        for v in vals:
            if isinstance(v, Matrix):
                for x in v.flat():
                    if isinstance(x, ExcelError):
                        return x
                    if isinstance(x, (int, float)) and not isinstance(x, bool):
                        out.append(float(x))
            else:
                if isinstance(v, ExcelError):
                    return v
                if v is None:
                    continue
                x = _num(v)
                if isinstance(x, ExcelError):
                    return x
                out.append(x)
        return out

    def _func(self, n: P.Func, sheet: str):
        name = n.name
        self.functions_used.add(name)
        if name in VOLATILE:
            raise Unverifiable(f"volatile function {name}")
        if name == "IF":
            cond = _truthy(self._scalar(self._eval(n.args[0], sheet)))
            if isinstance(cond, ExcelError):
                return cond
            if cond:
                return self._eval(n.args[1], sheet) if len(n.args) > 1 else True
            return self._eval(n.args[2], sheet) if len(n.args) > 2 else False
        if name == "IFERROR":
            v = self._scalar(self._eval(n.args[0], sheet))
            return self._eval(n.args[1], sheet) if isinstance(v, ExcelError) else v
        if name == "IFNA":
            v = self._scalar(self._eval(n.args[0], sheet))
            return self._eval(n.args[1], sheet) if v == NA else v
        fn = _FUNCS.get(name)
        if fn is None:
            raise Unverifiable(f"function {name} is outside the certified subset")
        return fn(self, self._args_values(n.args, sheet))


def _f_sum(ev, args):
    nums = Evaluator._numbers(args)
    return nums if isinstance(nums, ExcelError) else math.fsum(nums)


def _f_avg(ev, args):
    nums = Evaluator._numbers(args)
    if isinstance(nums, ExcelError):
        return nums
    return DIV0 if not nums else math.fsum(nums) / len(nums)


def _f_min(ev, args):
    nums = Evaluator._numbers(args)
    return nums if isinstance(nums, ExcelError) else (min(nums) if nums else 0.0)


def _f_max(ev, args):
    nums = Evaluator._numbers(args)
    return nums if isinstance(nums, ExcelError) else (max(nums) if nums else 0.0)


def _f_count(ev, args):
    c = 0
    for v in args:
        items = v.flat() if isinstance(v, Matrix) else [v]
        for x in items:
            if isinstance(x, (int, float)) and not isinstance(x, bool):
                c += 1
    return float(c)


def _f_counta(ev, args):
    c = 0
    for v in args:
        items = v.flat() if isinstance(v, Matrix) else [v]
        for x in items:
            if x is not None and (x != "" or not isinstance(v, Matrix)):
                c += 1
    return float(c)


def _one(ev, v):
    return ev._scalar(v)


def _f_abs(ev, args):
    x = _num(_one(ev, args[0]))
    return x if isinstance(x, ExcelError) else abs(x)


def _rounder(mode):
    def f(ev, args):
        x = _num(_one(ev, args[0]))
        d = _num(_one(ev, args[1])) if len(args) > 1 else 0.0
        if isinstance(x, ExcelError):
            return x
        if isinstance(d, ExcelError):
            return d
        d = int(d)
        m = 10 ** d
        if mode == "round":
            return _round_half_away(x, d)
        if mode == "up":
            return math.copysign(math.ceil(abs(x) * m - 1e-9) / m, x)
        return math.copysign(math.floor(abs(x) * m + 1e-9) / m, x)
    return f


def _f_int(ev, args):
    x = _num(_one(ev, args[0]))
    return x if isinstance(x, ExcelError) else float(math.floor(x))


def _f_mod(ev, args):
    x, y = _num(_one(ev, args[0])), _num(_one(ev, args[1]))
    for v in (x, y):
        if isinstance(v, ExcelError):
            return v
    return DIV0 if y == 0 else x - y * math.floor(x / y)


def _logic(kind):
    def f(ev, args):
        vals = []
        for v in args:
            items = v.flat() if isinstance(v, Matrix) else [v]
            for x in items:
                if x is None or (isinstance(x, str) and isinstance(v, Matrix)):
                    continue
                t = _truthy(x)
                if isinstance(t, ExcelError):
                    return t
                vals.append(t)
        if not vals:
            return VALUE
        return all(vals) if kind == "and" else any(vals)
    return f


def _f_not(ev, args):
    t = _truthy(_one(ev, args[0]))
    return t if isinstance(t, ExcelError) else (not t)


def _pairs(rng, crit_rng):
    if not isinstance(rng, Matrix) or not isinstance(crit_rng, Matrix):
        raise Unverifiable("criteria functions require ranges")
    a = list(rng.flat())
    b = list(crit_rng.flat())
    if len(a) != len(b):
        raise Unverifiable("criteria range shape mismatch")
    return a, b


def _f_sumif(ev, args):
    crit_rng, crit = args[0], _one(ev, args[1])
    sum_rng = args[2] if len(args) > 2 else crit_rng
    vals, keys = _pairs(sum_rng, crit_rng)
    test = _criteria(crit)
    return math.fsum(float(v) for v, k in zip(vals, keys)
                     if test(k) and isinstance(v, (int, float)) and not isinstance(v, bool))


def _f_sumifs(ev, args):
    sum_rng = args[0]
    vals = list(sum_rng.flat()) if isinstance(sum_rng, Matrix) else [sum_rng]
    mask = [True] * len(vals)
    for i in range(1, len(args) - 1, 2):
        _, keys = _pairs(sum_rng, args[i])
        test = _criteria(_one(ev, args[i + 1]))
        mask = [m and test(k) for m, k in zip(mask, keys)]
    return math.fsum(float(v) for v, m in zip(vals, mask)
                     if m and isinstance(v, (int, float)) and not isinstance(v, bool))


def _f_countif(ev, args):
    rng = args[0]
    if not isinstance(rng, Matrix):
        raise Unverifiable("COUNTIF requires a range")
    test = _criteria(_one(ev, args[1]))
    return float(sum(1 for k in rng.flat() if test(k)))


def _f_sumproduct(ev, args):
    arrays = []
    for a in args:
        if not isinstance(a, Matrix):
            raise Unverifiable("SUMPRODUCT of non-range")
        arrays.append([float(x) if isinstance(x, (int, float)) and not isinstance(x, bool) else 0.0
                       for x in a.flat()])
    if len({len(a) for a in arrays}) != 1:
        return VALUE
    return math.fsum(math.prod(t) for t in zip(*arrays))


def _f_subtotal(ev, args):
    code = _num(_one(ev, args[0]))
    if isinstance(code, ExcelError):
        return code
    code = int(code) % 100
    fn = {1: _f_avg, 2: _f_count, 3: _f_counta, 4: _f_max, 5: _f_min, 9: _f_sum}.get(code)
    if fn is None:
        raise Unverifiable(f"SUBTOTAL function code {code}")
    return fn(ev, args[1:])


def _f_concat(ev, args):
    out = []
    for v in args:
        items = v.flat() if isinstance(v, Matrix) else [v]
        for x in items:
            if isinstance(x, ExcelError):
                return x
            out.append(_text(x))
    return "".join(out)


def _str1(fn):
    def f(ev, args):
        v = _one(ev, args[0])
        if isinstance(v, ExcelError):
            return v
        return fn(_text(v), *[_one(ev, a) for a in args[1:]])
    return f


def _f_index(ev, args):
    rng = args[0]
    if not isinstance(rng, Matrix):
        raise Unverifiable("INDEX of non-range")
    r = int(_num(_one(ev, args[1]))) if len(args) > 1 and args[1] is not None else 1
    c = int(_num(_one(ev, args[2]))) if len(args) > 2 and args[2] is not None else 1
    if len(rng.rows) == 1 and len(args) == 2:
        r, c = 1, r
    if r < 1 or c < 1 or r > len(rng.rows) or c > len(rng.rows[0]):
        return REF
    return rng.rows[r - 1][c - 1]


def _f_match(ev, args):
    target = _one(ev, args[0])
    rng = args[1]
    mtype = int(_num(_one(ev, args[2]))) if len(args) > 2 else 1
    if mtype != 0:
        raise Unverifiable("approximate MATCH")
    if not isinstance(rng, Matrix):
        raise Unverifiable("MATCH of non-range")
    for i, x in enumerate(rng.flat(), start=1):
        if x is not None and _cmp(x, target, "="):
            return float(i)
    return NA


def _f_vlookup(ev, args):
    target, rng = _one(ev, args[0]), args[1]
    col = int(_num(_one(ev, args[2])))
    exact = len(args) > 3 and _truthy(_one(ev, args[3])) is False
    if not exact:
        raise Unverifiable("approximate VLOOKUP")
    if not isinstance(rng, Matrix):
        raise Unverifiable("VLOOKUP of non-range")
    for row in rng.rows:
        if row and row[0] is not None and _cmp(row[0], target, "="):
            return row[col - 1] if col <= len(row) else REF
    return NA


_FUNCS: dict[str, Callable] = {
    "SUM": _f_sum, "AVERAGE": _f_avg, "MIN": _f_min, "MAX": _f_max, "COUNT": _f_count,
    "COUNTA": _f_counta, "ABS": _f_abs, "ROUND": _rounder("round"), "ROUNDUP": _rounder("up"),
    "ROUNDDOWN": _rounder("down"), "INT": _f_int, "MOD": _f_mod, "AND": _logic("and"),
    "OR": _logic("or"), "NOT": _f_not, "SUMIF": _f_sumif, "SUMIFS": _f_sumifs, "COUNTIF": _f_countif,
    "SUMPRODUCT": _f_sumproduct, "SUBTOTAL": _f_subtotal, "CONCATENATE": _f_concat, "CONCAT": _f_concat,
    "LEN": _str1(lambda s: float(len(s))), "UPPER": _str1(str.upper), "LOWER": _str1(str.lower),
    "TRIM": _str1(lambda s: " ".join(s.split())),
    "LEFT": _str1(lambda s, k=1.0: s[:int(_num(k))]),
    "RIGHT": _str1(lambda s, k=1.0: s[-int(_num(k)):] if int(_num(k)) else ""),
    "INDEX": _f_index, "MATCH": _f_match, "VLOOKUP": _f_vlookup,
}

from . import functions_ext as _ext  # noqa: E402  (registers the extended library)

_ext.install()
SUPPORTED_FUNCTIONS = sorted({k for k in _FUNCS if not k.startswith("_XLFN.")} | {"IF", "IFERROR", "IFNA"})


def values_equal(a, b, *, abs_tol: float = 1e-6, rel_tol: float = 1e-9) -> bool:
    if isinstance(a, (int, float)) and not isinstance(a, bool) and isinstance(b, (int, float)) \
            and not isinstance(b, bool):
        return math.isclose(float(a), float(b), rel_tol=rel_tol, abs_tol=abs_tol)
    if isinstance(a, ExcelError) or isinstance(b, ExcelError):
        return str(a) == str(b)
    if a in (None, "") and b in (None, ""):
        return True
    return a == b
