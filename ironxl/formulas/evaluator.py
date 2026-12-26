"""Built-in calculation oracle for a certified subset of Excel functions.

This is *not* an attempt to re-implement Excel. It evaluates the functions listed in
``SUPPORTED_FUNCTIONS`` with Excel semantics (blank -> 0 in arithmetic, text ignored by SUM over
ranges, error propagation, case-insensitive comparison). Anything else raises
:class:`Unverifiable`, and the cell is reported as *unverifiable*, never as verified.
"""
from __future__ import annotations

import math
import operator
import re
from dataclasses import dataclass
from decimal import ROUND_DOWN, ROUND_HALF_UP, ROUND_UP, Decimal, localcontext
from typing import Callable, Protocol

from . import parser as P
from .engine_form import engine_formula
from . import tokenizer as T
from .graph import VOLATILE_FUNCS, relative_refs
from .references import Ref, ambiguous_sheet_names, parse_ref, sheet_key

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
NUM = ExcelError("#NUM!")


class _Err(Exception):
    """Raised by argument helpers: the error becomes the function's result."""
    def __init__(self, e):
        self.e = e


@dataclass
class Matrix:
    """A range of ``h`` x ``w`` cells. ``rows`` holds only the part inside the sheet's used area (at least the
    top-left cell); every other cell of the shape is blank and never materialised."""
    rows: list[list]
    sheet: str | None = None
    r1: int = 0
    c1: int = 0
    h: int = 0
    w: int = 0

    def at(self, i: int, j: int):
        return self.rows[i][j] if i < len(self.rows) and j < len(self.rows[i]) else None

    def flat(self):
        for row in self.rows:
            yield from row


def _cells(ms: list[Matrix]) -> tuple[list[tuple], int]:
    """Corresponding cells of same-shape ranges over the part any of them holds, and how many (all-blank)
    positions of the shape remain."""
    h, w = max(len(m.rows) for m in ms), max(len(m.rows[0]) for m in ms)
    return [tuple(m.at(i, j) for m in ms) for i in range(h) for j in range(w)], ms[0].h * ms[0].w - h * w


@dataclass
class Cell:
    value: object = None          # float | str | bool | ExcelError | None
    formula: str | None = None


class CellSource(Protocol):
    def cell(self, sheet: str, row: int, col: int) -> Cell: ...
    def sheet_names(self) -> list[str]: ...
    def defined_name(self, name: str, sheet: str | None) -> str | None: ...
    def used_bounds(self, sheet: str) -> tuple[int, int]: ...


def _is_num(x) -> bool:
    return isinstance(x, (int, float)) and not isinstance(x, bool)


_NUMBER = re.compile(r"[+-]?([0-9]+(\.[0-9]*)?|\.[0-9]+)([eE][+-]?[0-9]+)?")
_DATE_WORDS = re.compile(r"(?i)jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|june?|july?|aug(ust)?|"
                         r"sep(t(ember)?)?|oct(ober)?|nov(ember)?|dec(ember)?|[ap]m?|e")


def _parse_number(s: str):
    """Text as a number where every locale agrees; None for text that is plainly not a number. Text Excel may
    read as a date, time, currency, percentage or grouped number (locale-dependent) is Unverifiable."""
    if _NUMBER.fullmatch(s.strip(" ")) and math.isfinite(x := float(s)):
        return x
    if any(ch.isdigit() for ch in s) and not re.search(r"[^\W\d_]", _DATE_WORDS.sub("", s)):
        raise Unverifiable(f"text {s!r} may be a date or formatted number in Excel")
    return None


def _num(v):
    """Coerce a scalar to number for arithmetic (Excel rules)."""
    if isinstance(v, ExcelError):
        return v
    if v is None:
        return 0.0
    if isinstance(v, (bool, int, float)):
        return float(v)
    x = _parse_number(v) if isinstance(v, str) else None
    return VALUE if x is None else x


def _text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        s = "%.15g" % v
        if "e" in s:
            raise Unverifiable(f"text of {s}: Excel's long-number formatting")
        return "0" if s == "-0" else s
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


_OPS = {"=": operator.eq, "<>": operator.ne, "<": operator.lt, ">": operator.gt, "<=": operator.le,
        ">=": operator.ge}
_PLAIN = re.compile(r"[a-z0-9 ]*")


def _cmp(a, b, op: str) -> bool:
    """Excel comparison of two non-error scalars: a blank takes the other side's empty value; numbers < text <
    booleans; text is case-insensitive. Refused where Excel's rules are not reproduced exactly: text ordering
    beyond letters/digits/spaces (Excel's collation) and numbers equal to 15 significant digits but not bitwise."""
    def key(x, other):
        if x is None:
            x = "" if isinstance(other, str) else False if isinstance(other, bool) else 0.0
        if isinstance(x, bool):
            return 2, x
        if isinstance(x, str):
            return 1, x.lower()
        return 0, x
    ka, kb = key(a, b), key(b, a)
    if ka[0] == kb[0] == 1 and op not in ("=", "<>") and not _PLAIN.fullmatch(ka[1] + kb[1]):
        raise Unverifiable("text ordering follows Excel's collation")
    if ka[0] == kb[0] == 0 and ka[1] != kb[1] and math.isclose(ka[1], kb[1], rel_tol=1e-14):
        raise Unverifiable("numbers equal to 15 significant digits: Excel's comparison tolerance")
    return _OPS[op](ka, kb)


def _neg(v):
    v = _num(v)
    return v if isinstance(v, ExcelError) else -v


def _binop(op: str, a, b):
    """``a op b`` for two scalars, as Excel computes it."""
    if isinstance(a, ExcelError):
        return a
    if isinstance(b, ExcelError):
        return b
    if op == "&":
        return _long(_text(a) + _text(b))
    if op in _OPS:
        return _cmp(a, b, op)
    x, y = _num(a), _num(b)
    if isinstance(x, ExcelError):
        return x
    if isinstance(y, ExcelError):
        return y
    if op == "^":
        return _power(x, y)
    if op == "/" and y == 0:
        return DIV0
    r = _sum((x, y if op == "+" else -y)) if op in "+-" else x * y if op == "*" else x / y
    return r if math.isfinite(r) else NUM


def _power(x: float, y: float):
    if x == 0:
        return NUM if y == 0 else DIV0 if y < 0 else 0.0
    if x < 0 and y != int(y):
        raise Unverifiable("fractional power of a negative number")    # Excel computes odd roots
    try:
        return x ** y
    except OverflowError:
        return NUM


def _scalar(v):
    if isinstance(v, Matrix):
        if (v.h, v.w) == (1, 1):
            return v.at(0, 0)
        raise Unverifiable("implicit intersection / array result")
    return v


def _arg_num(args, i: int, default=None) -> float:
    """Argument ``i`` as a number (``default`` when absent; an empty argument is 0); an error becomes the
    function's result."""
    if i >= len(args):
        if default is None:
            raise Unverifiable("missing argument")
        return default
    x = _num(_scalar(args[i]))
    if isinstance(x, ExcelError):
        raise _Err(x)
    return x


class Evaluator:
    def __init__(self, source: CellSource):
        self.src = source
        self.cache: dict[tuple[str, int, int], object] = {}
        self._stack: set[tuple[str, int, int]] = set()
        names = source.sheet_names()
        self._sheets = {sheet_key(s): s for s in names}     # Excel matches sheet names caselessly
        self._ambiguous = ambiguous_sheet_names(names)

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
        f, tables = c.formula, getattr(self.src, "table_defs", None)
        if tables and "[" in f:         # structured references, as the workbook's own tables define them
            f = engine_formula(f, sheet, row, tables(), col) or f
        try:
            v = _scalar(self.evaluate(f, sheet))    # a multi-cell result needs implicit intersection
        except RecursionError:
            raise Unverifiable("formula chain too deep for the built-in engine") from None
        finally:
            self._stack.discard(key)
        if v is None:
            v = 0.0     # a formula pointing at a blank cell displays 0
        self.cache[key] = v
        return v

    def evaluate(self, formula: str, sheet: str):
        try:
            node = P.parse(formula)
        except (P.ParseError, T.TokenizeError) as exc:  # syntax outside the parser (LAMBDA calls, etc.): never guessed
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
        if self._ambiguous:
            raise Unverifiable("sheet names that match only under full case folding (e.g. Straße, Strasse)")
        sh = self._sheets.get(sheet_key(ref.resolved_sheet(sheet)))
        if sh is None:
            return REF
        r1, c1, r2, c2 = ref.bounds()
        mr, mc = self.src.used_bounds(sh)
        ur, uc = min(r2, max(mr, r1)), min(c2, max(mc, c1))
        if (ur - r1 + 1) * (uc - c1 + 1) > 2_000_000:
            raise Unverifiable("range too large for oracle")
        rows = [[self.value(sh, r, c) for c in range(c1, uc + 1)] for r in range(r1, ur + 1)]
        return Matrix(rows, sh, r1, c1, r2 - r1 + 1, c2 - c1 + 1)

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
            if target is None:      # a table name, or a name Excel may know otherwise: never a guessed #NAME?
                raise Unverifiable(f"name {n.name} is not a defined name")
            if relative_refs(target):
                raise Unverifiable(f"name {n.name} has relative references (they depend on the using cell)")
            ref = parse_ref(target.lstrip("="))
            if ref is not None:
                return self._ref_value(ref, sheet)
            return self.evaluate(target.lstrip("="), sheet)
        if isinstance(n, P.Unary):  # Excel returns +x unchanged (+"x" is "x")
            v = _scalar(self._eval(n.operand, sheet))
            return v if n.op == "+" else _neg(v)
        if isinstance(n, P.Percent):
            v = _num(_scalar(self._eval(n.operand, sheet)))
            return v if isinstance(v, ExcelError) else v / 100.0
        if isinstance(n, P.Binary):
            return self._binary(n, sheet)
        if isinstance(n, P.Func):
            return self._func(n, sheet)
        raise Unverifiable(f"unsupported construct {type(n).__name__}")

    def _binary(self, n: P.Binary, sheet: str):
        if n.op in (":", " "):
            raise Unverifiable("range operator on computed operands")
        return _binop(n.op, _scalar(self._eval(n.left, sheet)), _scalar(self._eval(n.right, sheet)))

    def _array(self, n: P.Node, sheet: str):
        """A SUMPRODUCT argument in Excel's array context: the sign, arithmetic, comparison and ``&`` operators
        apply cell by cell over same-shape ranges (a single cell or value applies to every cell); everything else
        evaluates as usual."""
        if isinstance(n, P.Unary) and n.op == "+":
            return self._array(n.operand, sheet)
        if not (isinstance(n, P.Unary) or isinstance(n, P.Binary) and n.op not in (":", " ")):
            return self._eval(n, sheet)
        ops = [self._array(x, sheet) for x in ((n.operand,) if isinstance(n, P.Unary) else (n.left, n.right))]
        fn = _neg if isinstance(n, P.Unary) else lambda a, b: _binop(n.op, a, b)
        shapes = {(m.h, m.w) for m in ops if isinstance(m, Matrix)} - {(1, 1)}
        if len(shapes) > 1:
            raise Unverifiable("array operands of different shapes")
        if not shapes:
            return fn(*map(_scalar, ops))
        (h, w), = shapes
        if h * w > 1_000_000:
            raise Unverifiable("array too large for oracle")
        def el(v, i, j):
            return v.at(i, j) if isinstance(v, Matrix) and (v.h, v.w) == (h, w) else _scalar(v)
        return Matrix([[fn(*(el(v, i, j) for v in ops)) for j in range(w)] for i in range(h)], None, 0, 0, h, w)

    # functions -----------------------------------------------------------------------------
    def _func(self, n: P.Func, sheet: str):
        name = n.name
        if name in VOLATILE_FUNCS:
            raise Unverifiable(f"volatile function {name}")
        if name in ("IF", "IFERROR", "IFNA") and not 2 <= len(n.args) <= (3 if name == "IF" else 2):
            raise Unverifiable(f"{name} with {len(n.args)} arguments")
        if name == "IF":
            cond = _truthy(_scalar(self._eval(n.args[0], sheet)))
            if isinstance(cond, ExcelError):
                return cond
            if cond:
                return self._eval(n.args[1], sheet)
            return self._eval(n.args[2], sheet) if len(n.args) > 2 else False
        if name == "IFERROR":
            v = _scalar(self._eval(n.args[0], sheet))
            return self._eval(n.args[1], sheet) if isinstance(v, ExcelError) else v
        if name == "IFNA":
            v = _scalar(self._eval(n.args[0], sheet))
            return self._eval(n.args[1], sheet) if v == NA else v
        fn = _FUNCS.get(name)
        if fn is None:
            if name.startswith("_BARE."):
                raise Unverifiable(f"{name[6:]} without Excel's _xlfn. prefix (Excel shows #NAME?)")
            raise Unverifiable(f"function {name} is outside the certified subset")
        args = [(self._array if name == "SUMPRODUCT" else self._eval)(a, sheet) for a in n.args]
        try:
            v = fn(self, args)
        except _Err as exc:
            return exc.e
        except (ArithmeticError, ValueError, TypeError, IndexError) as exc:    # refused, never guessed
            raise Unverifiable(f"{name}: {exc}") from exc
        return NUM if isinstance(v, complex) or isinstance(v, float) and not math.isfinite(v) else _long(v)


def _sum(nums, total: float = 0.0) -> float:
    """Add left to right, as Excel does. A step that cancels to within 2^-50 of its operands is refused: Excel
    snaps such results to 0 or not depending on where the operation sits in the formula."""
    for x in nums:
        r = total + x
        if r and abs(r) <= 2 ** -50 * max(abs(total), abs(x)):
            raise Unverifiable("a sum that cancels to rounding noise (Excel may store 0)")
        total = r
    return total


def _units(s: str) -> int:
    """Length as Excel counts it: UTF-16 code units."""
    return len(s.encode("utf-16-le")) // 2


def _long(v):
    if isinstance(v, str) and _units(v) > 32767:
        raise Unverifiable("text longer than 32,767 characters")
    return v


def _numbers(vals):
    """Collect numbers per Excel aggregate rules (an empty argument is 0). Returns list or ExcelError."""
    out = []
    for v in vals:
        if isinstance(v, Matrix):
            for x in v.flat():
                if isinstance(x, ExcelError):
                    return x
                if _is_num(x):
                    out.append(float(x))
        else:
            x = _num(v)
            if isinstance(x, ExcelError):
                return x
            out.append(x)
    return out


def _f_sum(ev, args):
    nums = _numbers(args)
    return nums if isinstance(nums, ExcelError) else _sum(nums)


def _f_avg(ev, args):
    nums = _numbers(args)
    if isinstance(nums, ExcelError):
        return nums
    return DIV0 if not nums else _sum(nums) / len(nums)


def _extreme(fn, numbers=_numbers):      # MIN/MAX, and MINIFS/MAXIFS with their numbers: 0 if none
    def f(ev, args):
        nums = numbers(args)
        return nums if isinstance(nums, ExcelError) else (fn(nums) if nums else 0.0)
    return f


_f_min, _f_max = _extreme(min), _extreme(max)


def _f_count(ev, args):
    # references count numbers only; a value typed as an argument also counts as a boolean or numeric text
    return float(sum(sum(map(_is_num, v.flat())) if isinstance(v, Matrix) else
                     v is None or isinstance(v, (bool, int, float)) or isinstance(v, str) and
                     _parse_number(v) is not None for v in args))


def _f_counta(ev, args):
    return float(sum(sum(x is not None for x in v.flat()) if isinstance(v, Matrix) else 1 for v in args))


def _f_abs(ev, args):
    return abs(_arg_num(args, 0))


def _rounder(mode):
    def f(ev, args):
        x, d = _arg_num(args, 0), int(_arg_num(args, 1, 0.0))
        with localcontext() as ctx:     # Excel rounds its 15-significant-digit value, exactly
            ctx.prec = 1000
            q = Decimal("%.15g" % x).quantize(Decimal(1).scaleb(-max(min(d, 400), -400)), mode)
        return float(q) + 0.0
    return f


def _f_int(ev, args):
    return float(math.floor(_arg_num(args, 0)))


def _f_mod(ev, args):
    x, y = _arg_num(args, 0), _arg_num(args, 1)
    if y == 0:
        return DIV0
    if abs(x / y) >= 2 ** 40:       # Excel: #NUM! from some quotient between 2^40 and 2^52
        raise Unverifiable("MOD with a very large quotient")
    return x - y * math.floor(x / y)


def _logic(kind):
    def f(ev, args):
        vals = []
        for v in args:
            items = v.flat() if isinstance(v, Matrix) else [v]
            for x in items:
                if isinstance(v, Matrix) and (x is None or isinstance(x, str)):    # an empty argument is FALSE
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
    t = _truthy(_scalar(args[0]))
    return t if isinstance(t, ExcelError) else (not t)


def _f_sumproduct(ev, args):
    if not all(isinstance(a, Matrix) for a in args):
        raise Unverifiable("SUMPRODUCT of non-range")
    if len({(a.h, a.w) for a in args}) != 1:
        return VALUE
    terms = []
    for t in _cells(args)[0]:
        err = next((x for x in t if isinstance(x, ExcelError)), None)
        if err:
            return err
        terms.append(math.prod(float(x) if _is_num(x) else 0.0 for x in t))
    return _sum(terms)


def _concat(flatten: bool):
    def f(ev, args):
        out = []
        for v in args:
            for x in (v.flat() if flatten and isinstance(v, Matrix) else [_scalar(v)]):
                if isinstance(x, ExcelError):
                    return x
                out.append(_text(x))
        return "".join(out)
    return f


def _chars(v) -> str:
    """Text whose length Excel counts as Python does (Excel counts UTF-16 units)."""
    s = _text(v)
    if _units(s) != len(s):
        raise Unverifiable("text with characters beyond U+FFFF (Excel counts them as two)")
    return s


def _str1(fn, text=_text):
    def f(ev, args):
        v = _scalar(args[0])
        if isinstance(v, ExcelError):
            return v
        return fn(text(v))
    return f


def _case(fn):
    def f(s):
        if len(fn(s)) != len(s) or "\u03a3" in s:      # and Greek capital sigma (Excel's final-sigma rule differs)
            raise Unverifiable("case mapping changes the text's length (Excel keeps such characters)")
        return fn(s)
    return _str1(f)


def _left_right(right: bool):
    def f(ev, args):
        s = _scalar(args[0])
        if isinstance(s, ExcelError):
            return s
        k = _arg_num(args, 1, 1.0)
        if k < 0:
            return VALUE
        s, k = _chars(s), int(k)
        return s[max(len(s) - k, 0):] if right else s[:k]
    return f


def _f_index(ev, args):
    m = args[0]
    if not isinstance(m, Matrix):
        raise Unverifiable("INDEX of non-range")
    r, c = int(_arg_num(args, 1, 0.0)), int(_arg_num(args, 2, 0.0))
    if len(args) == 2 and m.h == 1:      # one index into a single row picks the column
        r, c = 0, r
    r, c = r or int(m.h == 1), c or int(m.w == 1)     # 0 (whole row/column) of a single row/column: that cell
    if r == 0 or c == 0:
        raise Unverifiable("INDEX of a whole row/column")
    if r < 0 or c < 0:
        return VALUE
    if r > m.h or c > m.w:
        return REF
    return Matrix([[m.at(r - 1, c - 1)]], m.sheet, m.r1 + r - 1, m.c1 + c - 1, 1, 1)     # a reference, as in Excel


_FUNCS: dict[str, Callable] = {
    "SUM": _f_sum, "AVERAGE": _f_avg, "MIN": _f_min, "MAX": _f_max, "COUNT": _f_count,
    "COUNTA": _f_counta, "ABS": _f_abs, "ROUND": _rounder(ROUND_HALF_UP), "ROUNDUP": _rounder(ROUND_UP),
    "ROUNDDOWN": _rounder(ROUND_DOWN), "INT": _f_int, "MOD": _f_mod, "AND": _logic("and"),
    "OR": _logic("or"), "NOT": _f_not, "SUMPRODUCT": _f_sumproduct, "CONCATENATE": _concat(False),
    "CONCAT": _concat(True), "LEN": _str1(lambda s: float(len(s)), _chars), "UPPER": _case(str.upper),
    "LOWER": _case(str.lower), "TRIM": _str1(lambda s: re.sub(" +", " ", s.strip(" "))),
    "LEFT": _left_right(False), "RIGHT": _left_right(True), "INDEX": _f_index,
}

from . import functions_ext as _ext  # noqa: E402  (registers the extended library)

_ext.install()
SUPPORTED_FUNCTIONS = sorted(set(_FUNCS) | {"IF", "IFERROR", "IFNA"})


def values_equal(a, b, *, abs_tol: float = 1e-6, rel_tol: float = 1e-9) -> bool:
    if isinstance(a, bool) != isinstance(b, bool):
        return False
    if isinstance(a, (int, float)) and not isinstance(a, bool) and isinstance(b, (int, float)) \
            and not isinstance(b, bool):
        return math.isclose(float(a), float(b), rel_tol=rel_tol, abs_tol=abs_tol)
    if isinstance(a, ExcelError) or isinstance(b, ExcelError):
        return str(a) == str(b)
    if a in (None, "") and b in (None, ""):
        return True
    return a == b
