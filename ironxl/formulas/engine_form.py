"""Formula text as the independent ``formulas`` engine must read it to compute what Excel computes.

* Structured references (``Orders[Qty]``, ``Orders[[#This Row],[Qty]]``, ``[@Qty]``, ``Orders[#All]``,
  ``Orders[[Qty]:[Price]]``) become the A1 ranges the workbook's own table definitions give them: the engine
  cannot parse them.
* A run of two or more unary minus signs is nested (``--x`` as ``-(-(x))``): the engine cancels ``--`` and so
  keeps a boolean a boolean, where Excel makes it a number (SUMPRODUCT(--(A<B)) counts).

Anything not rewritten exactly gives None: the formula then stays as it is, and the engine refuses it.
"""
from __future__ import annotations

import re
from dataclasses import dataclass

from . import tokenizer as T
from .references import idx_to_col, split_cell


@dataclass(frozen=True)
class TableDef:
    name: str
    sheet: str
    r1: int
    c1: int
    r2: int
    c2: int
    header: int          # header rows (0 or 1)
    totals: int          # totals rows (0 or 1)
    columns: tuple[str, ...]


def table_from_xml(sheet: str, root) -> TableDef:
    """The definition in a table part (the root of xl/tables/tableN.xml) of a table on ``sheet``."""
    a, _, b = (root.get("ref") or "").replace("$", "").partition(":")
    (r1, c1), (r2, c2) = split_cell(a), split_cell(b or a)
    return TableDef(root.get("displayName") or root.get("name"), sheet, r1, c1, r2, c2,
                    int(root.get("headerRowCount", "1")), int(root.get("totalsRowCount", "0")),
                    tuple(c.get("name") for c in root.iter("{*}tableColumn")))


def double_negation(formula: str) -> bool:
    """Whether ``formula`` has a run of two or more unary minus signs, which the engine reads wrongly unless
    rewritten (a formula that does not tokenize counts: it cannot be shown not to)."""
    try:
        toks = T.tokenize(formula)
    except T.TokenizeError:
        return True
    run = 0
    for t in toks:
        if t.kind == T.PREFIX:
            run += t.text == "-"
            if run >= 2:
                return True
        elif t.kind != T.WS:
            run = 0
    return False


_ITEM = re.compile(r"\[((?:[^\[\]']|'.)*)\]")


def _items(spec: str) -> list[str] | None:
    """``[a],[b]:[c]`` -> ["a", ",", "b", ":", "c"] (escapes resolved); a bare spec is one item."""
    if not spec.startswith("["):
        return [re.sub(r"'(.)", r"\1", spec)]
    out, i = [], 0
    while i < len(spec):
        m = _ITEM.match(spec, i)
        if not m:
            return None
        out.append(re.sub(r"'(.)", r"\1", m.group(1)).strip())
        i = m.end()
        while i < len(spec) and spec[i] == " ":
            i += 1
        if i < len(spec):
            if spec[i] not in ",:":
                return None
            out.append(spec[i])
            i += 1
    return out


def structured_to_a1(text: str, tables: dict[str, TableDef], sheet: str, row: int | None,
                     col: int | None = None) -> str | None:
    """The A1 range a structured reference denotes, or None when it cannot be told exactly."""
    name, _, spec = text.partition("[")
    if not spec.endswith("]") or "!" in name:
        return None
    spec = spec[:-1]
    if not name:                                   # [@Col]: the one table holding the formula's own cell
        own = [t for t in tables.values() if t.sheet == sheet and row and col and t.r1 <= row <= t.r2
               and t.c1 <= col <= t.c2]
        t = own[0] if len(own) == 1 else None
    else:
        t = tables.get(name.upper())
    items = _items(spec.strip()) if spec.strip() else []
    if t is None or items is None:
        return None
    if items and items[0].startswith("@"):         # [@Col], [@[Col]], [@]
        rest = items[0][1:].strip()
        items = ["#This Row"] + ([",", re.sub(r"^\[(.*)\]$", r"\1", rest)] if rest else []) + items[1:]
    specials = [x.upper() for x in items[::2] if x.startswith("#")]
    cols = [x for x in items[::2] if not x.startswith("#")]
    seps = items[1::2]
    d1, d2 = t.r1 + t.header, t.r2 - t.totals
    rows = {(): (d1, d2), ("#DATA",): (d1, d2), ("#ALL",): (t.r1, t.r2), ("#HEADERS",): (t.r1, t.r1),
            ("#TOTALS",): (t.r2, t.r2), ("#HEADERS", "#DATA"): (t.r1, d2), ("#DATA", "#TOTALS"): (d1, t.r2),
            ("#THIS ROW",): (row, row)}.get(tuple(specials))
    if rows is None or "#HEADERS" in specials and not t.header or "#TOTALS" in specials and not t.totals \
            or "#THIS ROW" in specials and not (t.sheet == sheet and row and d1 <= row <= d2) or rows[0] > rows[1]:
        return None
    upper = [c.upper() for c in t.columns]
    try:
        idx = [upper.index(c.upper()) for c in cols]
    except ValueError:
        return None
    if len(cols) > 2 or len(cols) == 2 and seps[-1] != ":" or any(s != "," for s in seps[:len(specials)]):
        return None
    c1, c2 = (t.c1 + min(idx), t.c1 + max(idx)) if idx else (t.c1, t.c2)
    a, b = f"${idx_to_col(c1)}${rows[0]}", f"${idx_to_col(c2)}${rows[1]}"
    return "'" + t.sheet.replace("'", "''") + "'!" + (a if a == b else f"{a}:{b}")


def engine_formula(formula: str, sheet: str, row: int | None, tables: dict[str, TableDef],
                   col: int | None = None) -> str | None:
    """``formula`` rewritten for the engine (see the module docstring); None when it cannot be done exactly.
    ``row`` and ``col`` are the formula's own cell (None where a structured "this row" has no single row: a shared
    formula); an unqualified ``[@Col]`` needs both."""
    try:
        toks = T.tokenize(formula)
    except T.TokenizeError:
        return None
    out: list[str] = []
    i = 0
    while i < len(toks):
        t = toks[i]
        if t.kind == T.OPERAND and (t.sub == "structured" or t.text.startswith("[@")):
            a1 = structured_to_a1(t.text, tables, sheet, row, col)
            if a1 is None:
                return None
            out.append(a1)
        elif t.kind == T.PREFIX:
            j = i
            while j < len(toks) and toks[j].kind in (T.PREFIX, T.WS):
                j += 1
            run = [x.text for x in toks[i:j] if x.kind == T.PREFIX]
            if run.count("-") < 2:
                out.extend(x.text for x in toks[i:j])
                i = j
                continue
            end = _operand_end(toks, j)
            if end is None:
                return None
            inner = engine_formula("".join(x.text for x in toks[j:end]), sheet, row, tables, col)
            if inner is None:
                return None
            out.append("-(" * run.count("-") + inner + ")" * run.count("-"))
            i = end
            continue
        else:
            out.append(t.text)
        i += 1
    return "".join(out)


def _operand_end(toks, j: int) -> int | None:
    """Index past the primary operand starting at ``j`` (a value, a reference, a call or a parenthesis)."""
    end = None
    if j < len(toks) and toks[j].kind in (T.FUNC, T.OPEN):
        depth = 0
        for k in range(j, len(toks)):
            depth += toks[k].kind in (T.FUNC, T.OPEN)
            depth -= toks[k].kind == T.CLOSE
            if depth == 0:
                end = k + 1
                break
    elif j < len(toks) and toks[j].kind in (T.OPERAND, T.NUMBER, T.TEXT, T.BOOL, T.ERROR, T.ARRAY):
        end = j + 1
    nxt = next((t for t in toks[end:] if t.kind != T.WS), None) if end else None
    if nxt is not None and (nxt.kind == T.INFIX and nxt.text == ":" or nxt.kind in (T.OPERAND, T.FUNC, T.OPEN)):
        return None                                # a range or intersection operator binds tighter: not handled
    return end
