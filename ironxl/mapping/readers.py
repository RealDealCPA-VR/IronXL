"""Rule R: the ranges a formula reads *by name*, and the names it compares them against.

``name_readers(formula, sheet, row, col, tables, cells=None)`` yields ``(range_box, names)`` for every range the
formula reads by name; ``range_box`` is ``(sheet, r1, c1, r2, c2)`` (Excel Table references turned into A1 by the
workbook's own table definitions, ``tables``), ``names`` the set of names it compares the range against, or None when
any of them cannot be told (callers then take it as reading every name). A range is read by name by:

1. SUMIF, SUMIFS, COUNTIF, COUNTIFS, AVERAGEIF, AVERAGEIFS, MAXIFS, MINIFS: each criteria range, by its criterion;
2. VLOOKUP (the table's first column), HLOOKUP (its first row), MATCH, XMATCH, XLOOKUP, LOOKUP (the lookup array or
   vector): by the lookup value;
3. a comparison ``=`` or ``<>`` between a range and a literal or a single cell, anywhere in the formula (SUMPRODUCT,
   SUM(IF()), FILTER, ``--(range="x")``): by the other side;
4. DSUM, DCOUNT, DCOUNTA, DGET, DAVERAGE, DMAX, DMIN, DPRODUCT, DSTDEV, DSTDEVP, DVAR, DVARP, GETPIVOTDATA: every
   column of their database range, names None.

A name is a text literal with no wildcard (``*``, ``?``, ``~``) and no leading ``<``, ``>`` or ``=``, or a single cell
holding text and no formula: ``cells(sheet, row, col)`` gives that text (None for anything else; without ``cells``
a cell is no name). ``row``/``col`` are the formula's own cell (``[@Col]`` references its row).
"""
from __future__ import annotations

import re

from ..formulas import tokenizer as T
from ..formulas.engine_form import structured_to_a1
from ..formulas.references import parse_ref

MAX_ROW, MAX_COL = 1048576, 16384
_IF1 = {"SUMIF", "COUNTIF", "AVERAGEIF"}
_IFS = {"SUMIFS": 1, "AVERAGEIFS": 1, "MAXIFS": 1, "MINIFS": 1, "COUNTIFS": 0}      # first criteria range
_LOOKUPS = {"VLOOKUP", "HLOOKUP", "MATCH", "XMATCH", "XLOOKUP", "LOOKUP"}
_DB = {"DSUM", "DCOUNT", "DCOUNTA", "DGET", "DAVERAGE", "DMAX", "DMIN", "DPRODUCT", "DSTDEV", "DSTDEVP", "DVAR",
       "DVARP"}
_OUTER = (T.OPEN, T.FUNC, T.EQ)                  # what may stand before a compared operand


def name_readers(formula, sheet, row, col, tables, cells=None):
    try:
        toks = [t for t in T.tokenize(str(formula or "")) if t.kind != T.WS]
    except T.TokenizeError:
        return

    def box(arg):                   # one operand naming cells: its (sheet, r1, c1, r2, c2)
        if len(arg) != 1 or arg[0].kind != T.OPERAND:
            return None
        text = arg[0].text
        if arg[0].sub == "structured" or text.startswith("["):
            text = structured_to_a1(text, tables or {}, sheet, row)
        elif arg[0].sub != "ref":
            return None
        ref = parse_ref(text) if text else None
        if ref is None or ref.is_error or ref.book or ref.sheet2:
            return None
        a, b = ref.start, ref.end or ref.start
        return ref.resolved_sheet(sheet), a.row or 1, a.col or 1, b.row or MAX_ROW, b.col or MAX_COL

    def name(arg):                  # the name an argument or a compared side is, or None
        if len(arg) == 1 and arg[0].kind == T.TEXT:
            v = arg[0].text[1:-1].replace('""', '"')
            return None if re.search(r"[*?~]", v) or v.lstrip()[:1] in ("<", ">", "=") else v
        bx = box(arg)
        if bx and bx[1] == bx[3] and bx[2] == bx[4] and cells is not None:
            v = cells(bx[0], bx[1], bx[2])
            return v if isinstance(v, str) else None
        return None

    def args_of(i):                 # the arguments of the function opened at token i, each a token list
        out, cur, depth = [], [], 0
        for t in toks[i + 1:]:
            if depth == 0 and (t.kind == T.CLOSE or t.kind == T.SEP and t.sub == "arg"):
                out.append(cur)
                if t.kind == T.CLOSE:
                    return out
                cur = []
                continue
            depth += (t.kind in (T.FUNC, T.OPEN)) - (t.kind == T.CLOSE)
            cur.append(t)
        return out

    for i, t in enumerate(toks):
        if t.kind == T.FUNC:
            fn = re.sub(r"^_XL(?:FN|WS)\.", "", t.text[:-1].upper())
            args = args_of(i)
            if fn in _IF1 or fn in _IFS:
                first = 0 if fn in _IF1 else _IFS[fn]
                pairs = [(0, 1)] if fn in _IF1 else [(k, k + 1) for k in range(first, len(args) - 1, 2)]
                for rk, ck in pairs:
                    if ck < len(args) and (bx := box(args[rk])):
                        nm = name(args[ck])
                        yield bx, None if nm is None else {nm}
            elif fn in _LOOKUPS and len(args) >= 2 and (bx := box(args[1])):
                bx = (bx[0], bx[1], bx[2], bx[3], bx[2]) if fn == "VLOOKUP" else \
                    (bx[0], bx[1], bx[2], bx[1], bx[4]) if fn == "HLOOKUP" else bx
                nm = name(args[0])
                yield bx, None if nm is None else {nm}
            elif (fn in _DB and args or fn == "GETPIVOTDATA" and len(args) >= 2) and \
                    (bx := box(args[0] if fn in _DB else args[1])):
                for c in range(bx[2], min(bx[4], bx[2] + 255) + 1):
                    yield (bx[0], bx[1], c, bx[3], c), None
        elif t.kind == T.INFIX and t.text in ("=", "<>") and 0 < i < len(toks) - 1:
            left, right = toks[i - 1], toks[i + 1]
            lone_l = i < 2 or toks[i - 2].kind in _OUTER or toks[i - 2].kind == T.SEP and toks[i - 2].sub == "arg"
            lone_r = i + 2 >= len(toks) or toks[i + 2].kind in (T.CLOSE, T.SEP) or \
                toks[i + 2].kind == T.INFIX and toks[i + 2].text in ("=", "<>")
            for side, lone, other, other_lone in ((left, lone_l, right, lone_r), (right, lone_r, left, lone_l)):
                ob = box([other])
                if lone and (bx := box([side])) and not (bx[1:3] == bx[3:] and ob and ob[1:3] != ob[3:]):
                    nm = name([other]) if other_lone else None       # (a cell compared with a range is its name)
                    yield bx, None if nm is None else {nm}
