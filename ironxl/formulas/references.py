"""A1 reference model: parsing, formatting, R1C1 canonicalisation.

A reference operand such as ``'My Sheet'!$B$2:B10`` is parsed into a :class:`Ref` with an optional
sheet (or 3-D sheet span / external book) and one or two :class:`Coord` endpoints. Whole-row
(``3:5``) and whole-column (``A:C``) references are modelled with ``None`` on the missing axis.
"""
from __future__ import annotations

import re
from functools import lru_cache
from dataclasses import dataclass, field, replace

MAX_ROW = 1_048_576
MAX_COL = 16_384

_CELL_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$")
_ROW_RE = re.compile(r"^(\$?)(\d{1,7})$")
_COLONLY_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})$")
_SIMPLE_SHEET = re.compile(r"^[A-Za-z_\u00C0-\uFFFF][A-Za-z0-9_.\u00C0-\uFFFF]*$")


def col_to_idx(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def idx_to_col(idx: int) -> str:
    s = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


def cell_name(row: int, col: int) -> str:
    return f"{idx_to_col(col)}{row}"


def split_cell(a1: str) -> tuple[int, int]:
    m = _CELL_RE.match(a1)
    if not m:
        raise ValueError(f"not a cell address: {a1}")
    return int(m.group(4)), col_to_idx(m.group(2))


@dataclass(frozen=True)
class Coord:
    row: int | None
    col: int | None
    row_abs: bool = False
    col_abs: bool = False

    def text(self) -> str:
        out = ""
        if self.col is not None:
            out += ("$" if self.col_abs else "") + idx_to_col(self.col)
        if self.row is not None:
            out += ("$" if self.row_abs else "") + str(self.row)
        return out


@dataclass(frozen=True)
class Ref:
    sheet: str | None          # None: same sheet as the formula
    start: Coord
    end: Coord | None = None   # None: single cell (or single whole row/col written once? never)
    sheet2: str | None = None  # 3-D reference end sheet
    book: str | None = None    # external workbook index/name, e.g. "1"
    is_error: bool = False     # Sheet1!#REF!
    prefix_text: str | None = field(default=None, compare=False)  # original "'Sheet'!" spelling

    @property
    def is_range(self) -> bool:
        return self.end is not None

    @property
    def is_3d(self) -> bool:
        return self.sheet2 is not None

    @property
    def is_external(self) -> bool:
        return self.book is not None

    @property
    def relative(self) -> bool:
        return any(c is not None and (c.row is not None and not c.row_abs or c.col is not None and not c.col_abs)
                   for c in (self.start, self.end))

    def bounds(self) -> tuple[int, int, int, int]:
        """(r1, c1, r2, c2) with whole-row/col expanded to sheet limits."""
        s, e = self.start, self.end or self.start
        r1 = s.row if s.row is not None else 1
        r2 = e.row if e.row is not None else MAX_ROW
        c1 = s.col if s.col is not None else 1
        c2 = e.col if e.col is not None else MAX_COL
        return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)

    def resolved_sheet(self, home: str) -> str:
        return self.sheet if self.sheet is not None else home

    def text(self) -> str:
        if self.is_error:
            return self._prefix() + "#REF!"
        body = self.start.text()
        if self.end is not None:
            body += ":" + self.end.text()
        return self._prefix() + body

    def _prefix(self) -> str:
        if self.prefix_text is not None:
            return self.prefix_text
        if self.sheet is None and self.book is None:
            return ""
        name = self.sheet or ""
        if self.sheet2:
            name = f"{name}:{self.sheet2}"
        book = f"[{self.book}]" if self.book is not None else ""
        full = book + name
        if self.sheet is not None and (needs_quote(self.sheet) or (self.sheet2 and needs_quote(self.sheet2))
                                       or self.book is not None and needs_quote(full)):
            return "'" + full.replace("'", "''") + "'!"
        return full + "!"


def sheet_key(name: str) -> str:
    """Key for comparing sheet names: Excel matches them caselessly, by simple case mapping ("Straße" is not
    "Strasse")."""
    return name.lower()


def ambiguous_sheet_names(names) -> bool:
    """True when two sheet names differ under ``sheet_key`` but match under full case folding: which one a
    reference means is not certain, so callers refuse."""
    names = set(names)
    return len({sheet_key(n) for n in names}) != len({n.casefold() for n in names})


def needs_quote(sheet: str) -> bool:
    if not _SIMPLE_SHEET.match(sheet):
        return True
    # names that look like cell refs or R1C1 refs must be quoted
    if _CELL_RE.match(sheet) or re.match(r"^[Rr]\d*[Cc]\d*$", sheet) or re.match(r"^[Rr]\d*$|^[Cc]\d*$", sheet):
        return True
    return sheet.upper() in {"TRUE", "FALSE"}


def _parse_coord(txt: str) -> Coord | None:
    m = _CELL_RE.match(txt)
    if m:
        row = int(m.group(4))
        col = col_to_idx(m.group(2))
        if row < 1 or row > MAX_ROW or col > MAX_COL:
            return None
        return Coord(row, col, bool(m.group(3)), bool(m.group(1)))
    return None


def _split_prefix(text: str) -> tuple[str | None, str | None, str | None, str]:
    """Split ``[book]Sheet1:Sheet3!rest`` into (book, sheet, sheet2, rest)."""
    if "!" not in text:
        return None, None, None, text
    if text.startswith("'"):
        i, buf = 1, []
        while i < len(text):
            ch = text[i]
            if ch == "'":
                if i + 1 < len(text) and text[i + 1] == "'":
                    buf.append("'")
                    i += 2
                    continue
                break
            buf.append(ch)
            i += 1
        prefix = "".join(buf)
        rest = text[i + 1:]
        if not rest.startswith("!"):
            raise ValueError(f"bad quoted reference: {text}")
        rest = rest[1:]
    else:
        idx = text.find("!")
        prefix, rest = text[:idx], text[idx + 1:]
    book = None
    if prefix.startswith("["):
        j = prefix.find("]")
        if j < 0:
            raise ValueError(f"bad external reference: {text}")
        book, prefix = prefix[1:j], prefix[j + 1:]
    sheet2 = None
    if ":" in prefix:
        prefix, sheet2 = prefix.split(":", 1)
    return book, (prefix if prefix != "" else None), sheet2, rest


@lru_cache(maxsize=1 << 16)
def parse_ref(text: str) -> Ref | None:
    """Parse an operand into a Ref. Returns None when it is not a reference (e.g. a defined name).
    Refs are immutable, so results are memoised (the same reference text is parsed by several phases)."""
    try:
        book, sheet, sheet2, body = _split_prefix(text)
    except ValueError:
        return None
    prefix = text[:len(text) - len(body)] if "!" in text else None
    return _parse_body(book, sheet, sheet2, body, prefix)


def _parse_body(book, sheet, sheet2, body, prefix=None) -> "Ref | None":
    if body.upper() == "#REF!":
        return Ref(sheet, Coord(None, None), None, sheet2, book, is_error=True, prefix_text=prefix)
    if ":" in body:
        a, b = body.split(":", 1)
        ca, cb = _parse_coord(a), _parse_coord(b)
        if ca and cb:
            return Ref(sheet, ca, cb, sheet2, book, prefix_text=prefix)
        ra, rb = _ROW_RE.match(a), _ROW_RE.match(b)
        if ra and rb:
            return Ref(sheet, Coord(int(ra.group(2)), None, bool(ra.group(1))),
                       Coord(int(rb.group(2)), None, bool(rb.group(1))), sheet2, book, prefix_text=prefix)
        ka, kb = _COLONLY_RE.match(a), _COLONLY_RE.match(b)
        if ka and kb:
            return Ref(sheet, Coord(None, col_to_idx(ka.group(2)), False, bool(ka.group(1))),
                       Coord(None, col_to_idx(kb.group(2)), False, bool(kb.group(1))), sheet2, book,
                       prefix_text=prefix)
        return None
    c = _parse_coord(body)
    if c:
        return Ref(sheet, c, None, sheet2, book, prefix_text=prefix)
    return None


def parse_sqref(sqref: str) -> list[Ref]:
    out = []
    for part in sqref.split():
        r = parse_ref(part)
        if r is not None:
            out.append(r)
    return out


def format_sqref(refs: list[Ref]) -> str:
    return " ".join(r.text() for r in refs)


def shift_coord(c: Coord, drow: int, dcol: int, *, relative_only: bool) -> Coord:
    row, col = c.row, c.col
    if row is not None and (not relative_only or not c.row_abs):
        row += drow
    if col is not None and (not relative_only or not c.col_abs):
        col += dcol
    return replace(c, row=row, col=col)


def to_r1c1(ref: Ref, home_row: int, home_col: int) -> str:
    """Canonical relative form used to compare repeated formulas (sheet prefix kept)."""
    def one(c: Coord) -> str:
        out = ""
        if c.row is not None:
            out += f"R{c.row}" if c.row_abs else f"R[{c.row - home_row}]"
        if c.col is not None:
            out += f"C{c.col}" if c.col_abs else f"C[{c.col - home_col}]"
        return out
    if ref.is_error:
        return ref._prefix() + "#REF!"
    body = one(ref.start) + (":" + one(ref.end) if ref.end is not None else "")
    return ref._prefix() + body
