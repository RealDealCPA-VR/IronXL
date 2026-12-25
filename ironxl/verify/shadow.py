"""Independent reference translation for the verifier (N-version check).

The writer rewrites references with IronXL's own tokenizer/parser (``ironxl.formulas``). The verifier must
not share that code path, or one bug would produce matching-but-wrong results on both sides. This module
re-implements the documented semantics from scratch on top of a *different* tokenizer (openpyxl's):

* structural row insert/delete (Excel semantics: refs at/after the edit move; straddling ranges grow or
  shrink; references to deleted cells become ``#REF!``),
* region-membership extension (a range covering exactly a region grows when rows are appended directly
  below it - the one deliberate departure from Excel, declared in the plan),
* copy/fill translation (only relative parts move),
* sqref / defined-name / chart-series / table-ref text.

Formulas are never re-rendered from tokens: operand spans are located in the original text and only those
spans are replaced, so whitespace and string literals are preserved byte-for-byte.
"""
from __future__ import annotations

import re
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


def _shift(v: int, e: Edit) -> int | None:
    if e.count > 0:
        return v + e.count if v >= e.at else v
    n = -e.count
    if v < e.at:
        return v
    if v < e.at + n:
        return None
    return v - n


def _shift_span(lo: int, hi: int, e: Edit, c_lo: int, c_hi: int) -> tuple[int, int] | None:
    if e.count > 0:
        nlo = lo + e.count if lo >= e.at else lo
        nhi = hi + e.count if hi >= e.at else hi
        for x in e.extensions:
            if x["sheet"] == e.sheet and e.at == x["last"] + 1 and hi == x["last"] and lo != hi and \
                    x["first"] - 1 <= lo <= x["last"] and c_hi >= x["col_lo"] and c_lo <= x["col_hi"]:
                nhi += x["count"]
        return nlo, nhi
    n = -e.count
    d1, d2 = e.at, e.at + n - 1
    if lo >= d1 and hi <= d2:
        return None
    nlo = lo if lo < d1 else (d1 if lo <= d2 else lo - n)
    nhi = hi if hi < d1 else (d1 - 1 if hi <= d2 else hi - n)
    return nlo, nhi


def shift_body(body: str, e: Edit) -> str:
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
        sp = _shift_span(min(a, b), max(a, b), e, 1, 16384)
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
        sp = _shift_span(min(ra, rb), max(ra, rb), e, min(ca, cb), max(ca, cb))
        if sp is None:
            return "#REF!"
        na, nb = (sp[0], sp[1]) if ra <= rb else (sp[1], sp[0])
        return f"{ma.group(1)}{ma.group(2)}{ma.group(3)}{na}:{mb.group(1)}{mb.group(2)}{mb.group(3)}{nb}"
    return body           # #REF!, names, structured refs: not positional


def _is_positional(body: str) -> bool:
    return bool(_CELL.match(body) or _COLS.match(body) or _ROWS.match(body) or
                (":" in body and all(_CELL.match(x) for x in body.split(":", 1))))


def shift_ref_text(text: str, home_sheet: str | None, e: Edit) -> str:
    """Translate one reference operand (with optional sheet prefix)."""
    sheet, body, external = split_sheet(text)
    if external:
        return text
    if (sheet if sheet is not None else home_sheet) != e.sheet or not _is_positional(body):
        return text
    new = shift_body(body, e)
    if new == body:
        return text
    prefix = text[: len(text) - len(body)]
    if new == "#REF!":
        return prefix + "#REF!"
    return prefix + new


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


def translate_structural(formula: str, home_sheet: str, edits: list[Edit]) -> str:
    """Apply ordered row edits to a formula (text in, text out; '=' prefix optional and preserved)."""
    text = formula if formula.startswith("=") else "=" + formula
    for e in edits:
        spans = _operand_spans(text)
        out, last = [], 0
        for a, b, val in spans:
            out.append(text[last:a])
            out.append(shift_ref_text(val, home_sheet, e))
            last = b
        out.append(text[last:])
        text = "".join(out)
    return text if formula.startswith("=") else text[1:]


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


def single_link(formula: str, home_sheet: str) -> tuple[str, int, int, int] | None:
    """If the formula is ``=[+-]Sheet!Cell`` return (sheet, row, col, sign)."""
    text = formula if formula.startswith("=") else "=" + formula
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
    for piece in sqref.split():
        cur = piece
        for e in edits:
            if e.sheet != sheet or cur == "#REF!":
                continue
            cur = shift_body(cur, e)
        if cur != "#REF!":
            parts.append(cur)
    return " ".join(parts)


__all__ = ["Edit", "ShadowUnsupported", "translate_structural", "translate_copy", "translate_sqref",
           "shift_ref_text", "single_link", "split_sheet"]
