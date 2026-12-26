"""Independent reference translation for the verifier (N-version check).

The writer rewrites references with IronXL's own tokenizer/parser (``ironxl.formulas``). The verifier must
not share that code path, or one bug would produce matching-but-wrong results on both sides. This module
re-implements the documented semantics from scratch on top of a *different* tokenizer (openpyxl's):

* structural row insert/delete (Excel semantics: refs at/after the edit move; straddling ranges grow or
  shrink; references to deleted cells become ``#REF!``),
* region-membership extension (a range covering a whole region - from its first row or the header row just
  above it to its last row - grows when rows are appended directly below it; the one deliberate departure
  from Excel, declared in the plan),
* copy/fill translation (only relative parts move),
* sqref / defined-name / chart-series / table-ref text.

Formulas are never re-rendered from tokens: operand spans are located in the original text and only those
spans are replaced, so whitespace and string literals are preserved byte-for-byte.
"""
from __future__ import annotations

import re
from bisect import bisect_right
from dataclasses import dataclass

from openpyxl.formula.tokenizer import Token, Tokenizer


_CELL = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")
_COLS = re.compile(r"^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})$")
_ROWS = re.compile(r"^(\$?)(\d+):(\$?)(\d+)$")


class ShadowUnsupported(Exception):
    """A construct the independent translator does not certify (the check becomes 'review', never 'pass')."""


@dataclass(frozen=True)
class Edit:
    sheet: str
    at: int
    count: int                     # >0 insert, <0 delete
    extensions: tuple = ()         # dicts: sheet, first, last, col_lo, col_hi, count


def _col_num(s: str) -> int:
    n = 0
    for ch in s.upper():
        n = n * 26 + ord(ch) - 64
    return n


def _col_txt(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def split_sheet(text: str) -> tuple[str | None, str, bool]:
    """('Sheet', body, external?) for an operand like 'My Sheet'!A1, Sheet1!A1:B2, [1]Sheet!A1 or A1."""
    if "!" not in text:
        return None, text, False
    if text.startswith("'"):
        i, out = 1, []
        while i < len(text):
            if text[i] == "'":
                if i + 1 < len(text) and text[i + 1] == "'":
                    out.append("'")
                    i += 2
                    continue
                break
            out.append(text[i])
            i += 1
        name, rest = "".join(out), text[i + 1:]
        if not rest.startswith("!"):
            raise ShadowUnsupported(f"cannot parse sheet prefix in {text!r}")
        body = rest[1:]
    else:
        name, _, body = text.partition("!")
    external = name.startswith("[")
    if ":" in name and not external:
        raise ShadowUnsupported(f"3-D reference {text!r}")
    return name, body, external


MAX_ROW = 1048576


def _shift(v: int, e: Edit) -> int | None:
    """A row through one edit; None: deleted, or pushed off the sheet."""
    if e.count > 0:
        v = v + e.count if v >= e.at else v
        return v if v <= MAX_ROW else None
    n = -e.count
    if v < e.at:
        return v
    if v < e.at + n:
        return None
    return v - n


def _key(sheet: str) -> str:
    """Sheet names compare as Excel compares them: caselessly, by simple case mapping ("Straße" is not "Strasse")."""
    return sheet.lower()


def _shift_span(lo: int, hi: int, e: Edit, c_lo: int, c_hi: int, home: int | None = None,
                end_abs: bool = False, start_abs: bool = False) -> tuple[int, int] | None:
    """A row span through one edit (Excel: a whole column stays whole, an end stops at the sheet's last row, a
    start pushed past it is lost); None: deleted. ``home``: the formula's row, when it is on the edited sheet."""
    if (lo, hi) == (1, MAX_ROW):
        return lo, hi
    if e.count > 0:
        nlo = lo + e.count if lo >= e.at else lo
        nhi = hi + e.count if hi >= e.at else hi
        for x in e.extensions:     # rows appended to a region: a range holding the whole region grows with it
            if not (_key(x["sheet"]) == _key(e.sheet) and e.at == x["last"] + 1 and hi == x["last"] and
                    c_hi >= x["col_lo"] and c_lo <= x["col_hi"]):
                continue
            inside = home is not None and x["first"] <= home <= x["last"]
            if inside and end_abs and lo == home and not start_abs:
                nhi += x["count"]     # from its own row to the region's absolute end (a remaining balance)
                continue
            if lo == hi or inside and not end_abs:
                continue      # one row (a closing balance); a formula of the region reading up to its own row
            if lo > x["first"]:
                raise ShadowUnsupported(f"rows {lo}-{hi} end with region rows {x['first']}-{x['last']}, "
                                        "which grow: part of a region or a section")
            nhi += x["count"]
        return None if nlo > MAX_ROW else (nlo, min(nhi, MAX_ROW))
    n = -e.count
    d1, d2 = e.at, e.at + n - 1
    if lo >= d1 and hi <= d2:
        return None
    nlo = lo if lo < d1 else (d1 if lo <= d2 else lo - n)
    nhi = hi if hi < d1 else (d1 - 1 if hi <= d2 else hi - n)
    return nlo, nhi


class RowMap:
    """The plan's row edits composed into one monotone piecewise map per sheet (reference row -> output row), so
    a row maps in O(log edits) instead of through every edit. Built edit by edit; ``inverse`` answers for the
    edits applied so far. Exactly the composition of ``_shift``; a range uses it only where that composition is
    provably what the edit-by-edit rule gives (both ends survive, no region extension can apply)."""

    def __init__(self, edits=()):
        self._segs: dict[str, list[list]] = {}         # sheet key -> [[ref first, ref last, offset | None]]
        self._starts: dict[str, list[int]] = {}
        self.triggers: dict[str, set[int]] = {}        # reference rows a region extension may grow a range at
        for e in edits:
            self.apply(e)

    def apply(self, e: Edit) -> None:
        k = _key(e.sheet)
        segs, out = self._segs.get(k) or [[1, MAX_ROW, 0]], []
        if e.count > 0:
            for x in e.extensions:
                if _key(x["sheet"]) == k and e.at == x["last"] + 1:
                    r = self.inverse(e.sheet, x["last"])
                    if r is not None:
                        self.triggers.setdefault(k, set()).add(r)
            at, c = e.at, e.count
            for a, b, off in segs:
                if off is None or b + off < at:
                    out.append([a, b, off])
                elif a + off >= at:
                    out.append([a, b, off + c])
                else:
                    out += [[a, at - off - 1, off], [at - off, b, off + c]]
            clamped = []
            for a, b, off in out:                    # pushed off the sheet: gone, as ``_shift`` has it
                if off is None or b + off <= MAX_ROW:
                    clamped.append([a, b, off])
                elif a + off > MAX_ROW:
                    clamped.append([a, b, None])
                else:
                    clamped += [[a, MAX_ROW - off, off], [MAX_ROW - off + 1, b, None]]
            out = clamped
        else:
            d1, d2, n = e.at, e.at - e.count - 1, -e.count
            for a, b, off in segs:
                if off is None or b + off < d1:
                    out.append([a, b, off])
                elif a + off > d2:
                    out.append([a, b, off - n])
                else:
                    if a + off < d1:
                        out.append([a, d1 - off - 1, off])
                    out.append([max(a, d1 - off), min(b, d2 - off), None])
                    if b + off > d2:
                        out.append([d2 - off + 1, b, off - n])
        self._segs[k], self._starts[k] = out, [x[0] for x in out]

    def edited(self, sheet: str) -> bool:
        return _key(sheet) in self._segs

    def map(self, sheet: str, row: int) -> int | None:
        k = _key(sheet)
        starts = self._starts.get(k)
        if starts is None:
            return row
        a, b, off = self._segs[k][bisect_right(starts, row) - 1]
        return None if off is None else row + off

    def inverse(self, sheet: str, row: int) -> int | None:
        """The reference row at output row ``row`` under the edits applied so far (None: a row they inserted)."""
        for a, b, off in self._segs.get(_key(sheet)) or [[1, MAX_ROW, 0]]:
            if off is not None and a + off <= row <= b + off:
                return row - off
        return None

    def span(self, sheet: str, lo: int, hi: int) -> tuple[int, int] | None | bool:
        """The output span of reference rows lo..hi, or False where only the edit-by-edit rule can say."""
        k = _key(sheet)
        if k not in self._segs or (lo, hi) == (1, MAX_ROW):
            return lo, hi
        if hi in self.triggers.get(k, ()):
            return False
        a, b = self.map(sheet, lo), self.map(sheet, hi)
        return False if a is None or b is None else (a, b)


class Edits(list):
    """The plan's edits in order, with their composed ``RowMap`` (built once, on first use)."""

    @property
    def rowmap(self) -> RowMap:
        rm = self.__dict__.get("_rm")
        if rm is None:
            rm = self.__dict__["_rm"] = RowMap(self)
        return rm


def _fast_body(body: str, sheet: str, rm: RowMap) -> str | None:
    """``body`` through all the edits at once; None where the edit-by-edit rule is needed."""
    if not rm.edited(sheet):
        return body
    m = _CELL.match(body)
    if m:
        r = rm.map(sheet, int(m.group(4)))
        return "#REF!" if r is None else f"{m.group(1)}{m.group(2)}{m.group(3)}{r}"
    if _COLS.match(body):
        return body
    m = _ROWS.match(body)
    if m:
        a, b = int(m.group(2)), int(m.group(4))
        sp = rm.span(sheet, min(a, b), max(a, b))
        if not sp:
            return None
        return f"{m.group(1)}{sp[0]}:{m.group(3)}{sp[1]}"
    a, sep, b = body.partition(":")
    ma, mb = _CELL.match(a), _CELL.match(b)
    if not (sep and ma and mb):
        return None
    ra, rb = int(ma.group(4)), int(mb.group(4))
    sp = rm.span(sheet, min(ra, rb), max(ra, rb))
    if not sp:
        return None
    na, nb = (sp[0], sp[1]) if ra <= rb else (sp[1], sp[0])
    return f"{ma.group(1)}{ma.group(2)}{ma.group(3)}{na}:{mb.group(1)}{mb.group(2)}{mb.group(3)}{nb}"


def shift_body(body: str, e: Edit, home: int | None = None) -> str:
    """Translate the sheet-less part of a reference (A1, $A$1:B9, A:C, 3:5) under one row edit."""
    m = _CELL.match(body)
    if m:
        r = _shift(int(m.group(4)), e)
        return "#REF!" if r is None else f"{m.group(1)}{m.group(2)}{m.group(3)}{r}"
    if _COLS.match(body):
        return body
    m = _ROWS.match(body)
    if m:
        a, b = int(m.group(2)), int(m.group(4))
        sp = _shift_span(min(a, b), max(a, b), e, 1, 16384, home, bool(m.group(3) if b >= a else m.group(1)),
                         bool(m.group(1) if b >= a else m.group(3)))
        if sp is None:
            return "#REF!"
        return f"{m.group(1)}{sp[0]}:{m.group(3)}{sp[1]}"
    if ":" in body:
        a, _, b = body.partition(":")
        ma, mb = _CELL.match(a), _CELL.match(b)
        if not (ma and mb):
            raise ShadowUnsupported(f"reference form {body!r}")
        ra, rb = int(ma.group(4)), int(mb.group(4))
        ca, cb = _col_num(ma.group(2)), _col_num(mb.group(2))
        sp = _shift_span(min(ra, rb), max(ra, rb), e, min(ca, cb), max(ca, cb), home,
                         bool(mb.group(3) if rb >= ra else ma.group(3)), bool(ma.group(3) if rb >= ra else mb.group(3)))
        if sp is None:
            return "#REF!"
        na, nb = (sp[0], sp[1]) if ra <= rb else (sp[1], sp[0])
        return f"{ma.group(1)}{ma.group(2)}{ma.group(3)}{na}:{mb.group(1)}{mb.group(2)}{mb.group(3)}{nb}"
    return body           # #REF!, names, structured refs: not positional


def _is_positional(body: str) -> bool:
    return bool(_CELL.match(body) or _COLS.match(body) or _ROWS.match(body) or
                (":" in body and all(_CELL.match(x) for x in body.split(":", 1))))


def shift_ref_text(text: str, home_sheet: str | None, e: Edit, home_row: int | None = None) -> str:
    """Translate one reference operand (with optional sheet prefix) written in a cell on ``home_row``."""
    sheet, body, external = split_sheet(text)
    if external:
        return text
    if _key(sheet if sheet is not None else home_sheet or "") != _key(e.sheet) or not _is_positional(body):
        return text
    home = home_row if _key(home_sheet or "") == _key(e.sheet) else None
    return text[: len(text) - len(body)] + shift_body(body, e, home)


def _operand_spans(formula: str) -> list[tuple[int, int, str]]:
    """(start, end, text) of every RANGE operand, located in the original string."""
    try:
        tok = Tokenizer(formula)
    except Exception as exc:     # openpyxl raises TokenizerError
        raise ShadowUnsupported(f"tokenizer: {exc}") from exc
    spans, pos = [], 1 if formula.startswith("=") else 0
    for t in tok.items:
        if t.type == Token.WSPACE:
            continue
        i = formula.find(t.value, pos)
        if i < 0:
            raise ShadowUnsupported(f"cannot locate token {t.value!r}")
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            spans.append((i, i + len(t.value), t.value))
        pos = i + len(t.value)
    return spans


def translate_structural(formula: str, home_sheet: str, edits: list[Edit], home_row: int | None = None) -> str:
    """Apply ordered row edits to a formula (text in, text out; '=' prefix optional and preserved) written in a
    cell on ``home_row`` of ``home_sheet`` (None: not in a cell, e.g. a name or a chart series)."""
    text = formula if formula.startswith("=") else "=" + formula
    homes = None                       # the formula's row as each edit finds it (only the edit-by-edit rule needs it)
    rm = edits.rowmap if isinstance(edits, Edits) else None
    out, last = [], 0
    for a, b, val in _operand_spans(text) if edits else ():      # tokenised once: each operand through every edit
        new = None
        if rm is not None:
            sheet, body, external = split_sheet(val)
            if external or not _is_positional(body):
                new = val
            else:
                nb = _fast_body(body, sheet if sheet is not None else home_sheet, rm)
                new = None if nb is None else val[: len(val) - len(body)] + nb
        if new is None:
            if homes is None:
                homes, hr = [], home_row
                for e in edits:
                    homes.append(hr)
                    if hr is not None and _key(home_sheet) == _key(e.sheet):
                        hr = _shift(hr, e)
            for e, hr in zip(edits, homes):
                val = shift_ref_text(val, home_sheet, e, hr)
            new = val
        out += [text[last:a], new]
        last = b
    text = "".join(out) + text[last:]
    return text if formula.startswith("=") else text[1:]


def relative_form(formula: str, row: int) -> str:
    """The formula as written on ``row``, its relative rows as offsets (R1C1-like): rows of one pattern match."""
    text = formula if formula.startswith("=") else "=" + formula

    def piece(p):
        m, n = _CELL.match(p), re.match(r"^(\$?)(\d+)$", p)
        if m:
            return f"{m.group(1)}{m.group(2).upper()}" + (f"${m.group(4)}" if m.group(3) else f"R[{int(m.group(4)) - row}]")
        return (p if n.group(1) else f"R[{int(n.group(2)) - row}]") if n else p
    out, last = [], 0
    for a, b, val in _operand_spans(text):
        sheet, body, _x = split_sheet(val)
        out += [text[last:a], val[: len(val) - len(body)] + ":".join(piece(p) for p in body.split(":"))]
        last = b
    return "".join(out) + text[last:]


def row_span(operand: str, home_sheet: str | None) -> tuple[str, int, int, int, int] | None:
    """(sheet, first row, last row, first col, last col) of a cell-range operand; None for anything else."""
    try:
        sheet, body, external = split_sheet(operand)
    except ShadowUnsupported:          # a 3-D reference: not one sheet's rows
        return None
    ms = [_CELL.match(p) for p in body.split(":")]
    if external or not all(ms) or (sheet or home_sheet) is None:
        return None
    rows, cols = [int(m.group(4)) for m in ms], [_col_num(m.group(2)) for m in ms]
    return sheet or home_sheet, min(rows), max(rows), min(cols), max(cols)


def range_box(operand: str, home_sheet: str | None) -> tuple[str, int, int, int, int] | None:
    """(sheet, first row, last row, first col, last col) of a cell, range, whole-column or whole-row operand."""
    try:
        sheet, body, external = split_sheet(operand)
    except ShadowUnsupported:
        return None
    if external or (sheet or home_sheet) is None:
        return None
    m, r = _COLS.match(body), _ROWS.match(body)
    if m:
        a, b = _col_num(m.group(2)), _col_num(m.group(4))
        return sheet or home_sheet, 1, MAX_ROW, min(a, b), max(a, b)
    if r:
        a, b = int(r.group(2)), int(r.group(4))
        return sheet or home_sheet, min(a, b), max(a, b), 1, 16384
    return row_span(operand, home_sheet)


# lookup functions: (criterion argument, searched argument, what is searched: the range's "first" column, its "one"
# column, or its first "row")
_LOOKUPS = {"VLOOKUP": (0, 1, "first"), "HLOOKUP": (0, 1, "row"), "MATCH": (0, 1, "one"), "XLOOKUP": (0, 1, "one"), "LOOKUP": (0, 1, "one"),
            "SUMIF": (1, 0, "one"), "COUNTIF": (1, 0, "one"), "AVERAGEIF": (1, 0, "one")}
_LOOKUPS_N = {"SUMIFS": 1, "AVERAGEIFS": 1, "MAXIFS": 1, "MINIFS": 1, "COUNTIFS": 0}   # first criteria range


def lookups(formula: str) -> list[tuple[tuple, str, str]]:
    """Every (criterion, searched range operand, rule) a lookup in ``formula`` uses. A criterion is ('text', s),
    ('number', s) or ('cell', operand); an argument that is anything else is left out."""
    text = formula if formula.startswith("=") else "=" + formula
    try:
        items = [t for t in Tokenizer(text).items if t.type != Token.WSPACE]
    except Exception:
        return []
    out, stack = [], []           # [name, args, current arg tokens]
    for t in items:
        if t.type == Token.FUNC and t.subtype == Token.OPEN:
            if stack:
                stack[-1][2].append(None)          # a nested call: not a plain argument
            stack.append([t.value[:-1].upper().removeprefix("_XLFN."), [], []])
        elif t.type == Token.SEP and t.subtype == Token.ARG and stack:
            stack[-1][1].append(stack[-1][2])
            stack[-1][2] = []
        elif t.type == Token.FUNC and t.subtype == Token.CLOSE and stack:
            name, args, cur = stack.pop()
            args.append(cur)
            specs = [_LOOKUPS[name]] if name in _LOOKUPS else \
                [(k + 1, k, "one") for k in range(_LOOKUPS_N[name], len(args) - 1, 2)] if name in _LOOKUPS_N else []
            for ci, ri, rule in specs:
                if ci < len(args) and ri < len(args) and len(args[ci]) == 1 and len(args[ri]) == 1 and \
                        args[ci][0] is not None and args[ri][0] is not None and \
                        args[ri][0].type == Token.OPERAND and args[ri][0].subtype == Token.RANGE:
                    c = args[ci][0]
                    crit = ("text", c.value[1:-1].replace('""', '"')) if c.subtype == Token.TEXT else \
                        ("number", c.value) if c.subtype == Token.NUMBER else \
                        ("cell", c.value) if c.subtype == Token.RANGE else None
                    if crit:
                        out.append((crit, args[ri][0].value, rule))
        elif stack:
            stack[-1][2].append(t)
    return out


def translate_copy(formula: str, drow: int, dcol: int = 0) -> str:
    """Fill/copy translation: only relative row/column parts move."""
    text = formula if formula.startswith("=") else "=" + formula
    out, last = [], 0
    for a, b, val in _operand_spans(text):
        out.append(text[last:a])
        sheet, body, external = split_sheet(val)
        prefix = val[: len(val) - len(body)]
        if external or not _is_positional(body):
            out.append(val)
        else:
            parts = []
            for piece in body.split(":"):
                m = _CELL.match(piece)
                if m:
                    col = m.group(2) if m.group(1) else _col_txt(_col_num(m.group(2)) + dcol)
                    row = m.group(4) if m.group(3) else str(int(m.group(4)) + drow)
                    if int(row) < 1 or _col_num(col) < 1:
                        parts = None
                        break
                    parts.append(f"{m.group(1)}{col}{m.group(3)}{row}")
                else:
                    mr = re.match(r"^(\$?)(\d+)$", piece)
                    mc = re.match(r"^(\$?)([A-Za-z]{1,3})$", piece)
                    if mr:
                        parts.append(piece if mr.group(1) else str(int(mr.group(2)) + drow))
                    elif mc:
                        parts.append(piece if mc.group(1) else _col_txt(_col_num(mc.group(2)) + dcol))
                    else:
                        raise ShadowUnsupported(f"copy of {val!r}")
            out.append(prefix + ("#REF!" if parts is None else ":".join(parts)))
        last = b
    out.append(text[last:])
    res = "".join(out)
    return res if formula.startswith("=") else res[1:]


_LINK = re.compile(r"^=([+-]*)(?:([A-Za-z_][A-Za-z0-9_.]*)!)?\$?([A-Za-z]{1,3})\$?(\d+)$")


def single_link(formula: str, home_sheet: str) -> tuple[str, int, int, int] | None:
    """If the formula is ``=[+-]Sheet!Cell`` return (sheet, row, col, sign)."""
    text = formula if formula.startswith("=") else "=" + formula
    m = _LINK.match(text)
    if m:                              # the common plain form, without the tokenizer
        return m.group(2) or home_sheet, int(m.group(4)), _col_num(m.group(3)), -1 if m.group(1).count("-") % 2 else 1
    try:
        items = [t for t in Tokenizer(text).items if t.type != Token.WSPACE]
    except Exception:
        return None
    sign = 1
    while items and items[0].type == Token.OP_PRE:
        if items[0].value == "-":
            sign = -sign
        items = items[1:]
    if len(items) != 1 or items[0].type != Token.OPERAND or items[0].subtype != Token.RANGE:
        return None
    sheet, body, external = split_sheet(items[0].value)
    m = _CELL.match(body)
    if external or not m:
        return None
    return (sheet if sheet is not None else home_sheet), int(m.group(4)), _col_num(m.group(2)), sign


def translate_sqref(sqref: str, sheet: str, edits: list[Edit]) -> str:
    """Space-separated ranges on ``sheet`` (CF/DV/merge/autofilter); deleted pieces drop out."""
    parts = []
    rm = edits.rowmap if isinstance(edits, Edits) else None
    for piece in sqref.split():
        cur = _fast_body(piece, sheet, rm) if rm is not None else None
        if cur is not None:
            if cur != "#REF!":
                parts.append(cur)
            continue
        cur = piece
        for e in edits:
            if e.sheet != sheet or cur == "#REF!":
                continue
            cur = shift_body(cur, e)
        if cur != "#REF!":
            parts.append(cur)
    return " ".join(parts)


__all__ = ["Edit", "Edits", "RowMap", "ShadowUnsupported", "lookups", "range_box", "translate_structural", "translate_copy", "translate_sqref", "relative_form",
           "row_span",
           "shift_ref_text", "single_link", "split_sheet"]
