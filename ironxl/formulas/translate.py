"""Reference translation with Excel-consistent semantics.

Two different operations, deliberately kept apart (PRD FR-03):

* **Structural edits** (insert/delete rows or columns): every reference *into the edited sheet*
  that lies at/after the edit point moves, absolute or not. Ranges that straddle an insertion grow;
  ranges that lose rows shrink; references to deleted cells become ``#REF!`` (reported, never hidden).
* **Copy/fill** of a formula to another cell: only the *relative* parts move.

Region-membership extension is a third, explicit operation: when rows are appended directly after
a region's last row, Excel would *not* grow ``SUM(C2:C10)``; IronXL grows it only for ranges the
blueprint says cover that region (``Extension``).
"""
from __future__ import annotations

from dataclasses import dataclass, field, replace

from ..errors import UnsupportedOperationError
from . import tokenizer as T
from .references import MAX_COL, MAX_ROW, Coord, Ref, format_sqref, parse_ref, parse_sqref, sheet_key, shift_coord


@dataclass(frozen=True)
class StructuralEdit:
    sheet: str
    axis: str            # "row" | "col"
    at: int              # first index affected (1-based)
    count: int           # >0 insert, <0 delete
    extensions: tuple["Extension", ...] = ()


@dataclass(frozen=True)
class Extension:
    """A region (rows ``first``..``last``, columns ``col_lo``..``col_hi``) growing by ``count`` rows inserted at
    ``last`` + 1. A multi-row range in its columns ending at ``last`` grows with it if it starts at or above
    ``first``; one starting inside it is refused. In a formula on the region's own rows, a relative end on the
    formula's row stays (a running balance), another relative end is refused and an absolute end grows. A chain of
    single cells running into the inserted row (B8+B9 before row 10) is refused (``translate_formula_structural``)."""
    sheet: str
    first: int
    last: int
    col_lo: int
    col_hi: int
    count: int


@dataclass
class TranslateResult:
    text: str
    ref_errors: int = 0              # references that became #REF!
    unsupported: list[str] = field(default_factory=list)   # e.g. 3-D refs crossing the edit
    extended: int = 0


def _shift_index(v: int | None, at: int, count: int) -> tuple[int | None, bool]:
    """Return (new index, deleted?) for one axis index under insert/delete."""
    if v is None:
        return None, False
    if count > 0:
        return (v + count if v >= at else v), False
    n = -count
    if v < at:
        return v, False
    if v <= at + n - 1:
        return None, True
    return v - n, False


def translate_ref_structural(ref: Ref, home_sheet: str, edit: StructuralEdit,
                             home_row: int | None = None) -> tuple[Ref, int, int]:
    """Return (new_ref, ref_error_count, extended_count). ``home_row`` is the row of the formula's cell (None: not
    a cell formula, e.g. a name or chart series); rows inside a growing region are the same before and after."""
    if ref.is_external or ref.is_error:
        return ref, 0, 0
    if sheet_key(ref.resolved_sheet(home_sheet)) != sheet_key(edit.sheet):    # Excel matches sheets caselessly
        return ref, 0, 0
    attr, limit = ("row", MAX_ROW) if edit.axis == "row" else ("col", MAX_COL)
    s, e = ref.start, ref.end
    sv = getattr(s, attr)
    if e is None:
        if sv is None:
            return ref, 0, 0
        nv, deleted = _shift_index(sv, edit.at, edit.count)
        if deleted or nv > limit:      # a cell pushed off the sheet is lost
            return replace(ref, is_error=True), 1, 0
        return replace(ref, start=replace(s, **{attr: nv})), 0, 0
    ev = getattr(e, attr)
    lo, hi = min(sv or 1, ev or limit), max(sv or 1, ev or limit)
    if (lo, hi) == (1, limit):        # a whole column (A:A or A1:A1048576) under a row edit, or vice versa
        return ref, 0, 0
    swapped = sv > ev
    if edit.count > 0:
        nlo = lo + edit.count if lo >= edit.at else lo
        nhi = hi + edit.count if hi >= edit.at else hi
    else:
        n = -edit.count
        dlo, dhi = edit.at, edit.at + n - 1
        if lo >= dlo and hi <= dhi:
            return replace(ref, is_error=True), 1, 0
        nlo = lo if lo < dlo else (dlo if lo <= dhi else lo - n)
        nhi = hi if hi < dlo else (dlo - 1 if hi <= dhi else hi - n)
    extended = 0
    if edit.count > 0 and edit.axis == "row":
        for ext in edit.extensions:
            if sheet_key(ext.sheet) != sheet_key(edit.sheet):
                continue
            c_lo = min(s.col or 1, e.col or 1)
            c_hi = max(s.col or 16384, e.col or 16384)
            # a multi-row range ending at the region's last row grows with it if it contains the whole region
            # (a single cell there, B13 or B13:B13, stays as Excel leaves it). Inside the region's rows, an absolute
            # end grows ($B$6 in a share of the total; SUM(B6:$B$6) in C6, a remaining balance from its own row)
            # and a relative end on its own row stays (SUM($B$4:B6) in C6, a running balance, as its copies do)
            if not (hi == ext.last and c_hi >= ext.col_lo and c_lo <= ext.col_hi and edit.at == ext.last + 1):
                continue
            start, end = (e, s) if swapped else (s, e)
            inside = home_row is not None and ext.first <= home_row <= ext.last and \
                sheet_key(home_sheet) == sheet_key(ext.sheet)
            remaining = inside and end.row_abs and lo == home_row and not start.row_abs
            if lo == hi and not remaining:
                continue
            if inside and not end.row_abs:
                if hi == home_row:
                    continue
                raise UnsupportedOperationError(f"{ref.text()} in row {home_row} ends at the last row of a region "
                                                "that grows with a relative row: whether it should grow is unknown")
            if lo > ext.first and not remaining:
                raise UnsupportedOperationError(f"{ref.text()} ends at the last row of a region that grows "
                                                "but starts inside it: whether it should grow is unknown")
            nhi += ext.count
            extended += 1
    if nlo > limit:
        return replace(ref, is_error=True), 1, 0
    nhi = min(nhi, limit)       # a range's end stops at the sheet's edge
    if swapped:
        nlo, nhi = nhi, nlo
    return replace(ref, start=replace(s, **{attr: nlo}), end=replace(e, **{attr: nhi})), 0, extended


def translate_formula_structural(formula: str, home_sheet: str, edit: StructuralEdit,
                                 home_row: int | None = None) -> TranslateResult:
    toks = T.tokenize(formula)
    res = TranslateResult(formula)
    out, cells = [], set()
    for t in toks:
        if t.kind == T.OPERAND and t.sub == "ref":
            ref = parse_ref(t.text)
            if ref.is_3d:
                if _3d_touches(ref, edit):
                    res.unsupported.append(f"3-D reference {t.text} spans edited sheet {edit.sheet}")
                out.append(t.text)
                continue
            if not (ref.is_range or ref.is_external or ref.is_error) and \
                    sheet_key(ref.resolved_sheet(home_sheet)) == sheet_key(edit.sheet):
                cells.add((ref.start.col, ref.start.row))
            new, errs, ext = translate_ref_structural(ref, home_sheet, edit, home_row)
            res.ref_errors += errs
            res.extended += ext
            out.append(new.text() if new != ref else t.text)
        else:
            out.append(t.text)
    res.text = "".join(out)
    if edit.axis == "row" and edit.count > 0:
        # a chain of single cells (B4+B5+...+B9, SUM(B4,...,B9)) running into the insert, or across it: Excel
        # leaves the new row out, which a total of the rows never means. (B9-B8 on row 9 is a per-row formula.)
        a = edit.at
        for c, r in cells:
            if r == a - 1 and ((c, a) in cells or (c, a - 2) in cells and home_row != a - 1):
                res.unsupported.append(f"single cells of rows {a - 1} and {a if (c, a) in cells else a - 2} "
                                       f"read in a chain: whether the inserted row {a} belongs in it is unknown")
                break
    return res


def _3d_touches(ref: Ref, edit: StructuralEdit) -> bool:
    # Without sheet order we cannot prove the span excludes the edited sheet: treat as touching
    # unless both endpoints are the same, different sheet.
    return not (ref.sheet == ref.sheet2 and sheet_key(ref.sheet) != sheet_key(edit.sheet))


def translate_formula_copy(formula: str, drow: int, dcol: int) -> str:
    """Fill/copy semantics: relative components move, absolute ones stay."""
    out = []
    for t in T.tokenize(formula):
        if t.kind == T.OPERAND and t.sub == "ref":
            ref = parse_ref(t.text)
            if ref.is_external or ref.is_error:
                out.append(t.text)
                continue
            s = shift_coord(ref.start, drow, dcol, relative_only=True)
            e = shift_coord(ref.end, drow, dcol, relative_only=True) if ref.end else None
            new = replace(ref, start=s, end=e)
            if not all(_on_sheet(c) for c in (s, e) if c is not None):
                new = replace(ref, is_error=True)       # moved off the sheet: Excel writes #REF!
            out.append(new.text() if new != ref else t.text)
        else:
            out.append(t.text)
    return "".join(out)


def _on_sheet(c: Coord) -> bool:
    return (c.row is None or 1 <= c.row <= MAX_ROW) and (c.col is None or 1 <= c.col <= MAX_COL)


def translate_sqref(sqref: str, home_sheet: str, edit: StructuralEdit) -> str:
    """Translate a space-separated sqref (conditional formats, validations). Deleted parts drop."""
    moved = (translate_ref_structural(r, home_sheet, edit) for r in parse_sqref(sqref))
    return format_sqref([new for new, errs, _ in moved if not errs])


def rewrite_single_ref_row(formula: str, new_row: int) -> str:
    """For link formulas (``=Sheet!C5``/``=-Sheet!C5``) retarget the only reference to ``new_row``."""
    toks = T.tokenize(formula)
    refs = [i for i, t in enumerate(toks) if t.kind == T.OPERAND and t.sub == "ref"]
    if len(refs) != 1:
        raise ValueError("not a single-reference link formula")
    t = toks[refs[0]]
    ref = parse_ref(t.text)
    if ref.is_range:
        raise ValueError("link formula references a range")
    toks[refs[0]] = T.Token(T.OPERAND, replace(ref, start=replace(ref.start, row=new_row)).text(), "ref")
    return T.render(toks)


def references_in(formula: str) -> list[Ref]:
    try:
        return [parse_ref(t.text) for t in T.tokenize(formula) if t.kind == T.OPERAND and t.sub == "ref"]
    except T.TokenizeError:
        return []


def names_in(formula: str) -> list[str]:
    try:
        return [t.text for t in T.tokenize(formula) if t.kind == T.OPERAND and t.sub == "name"
                and t.text[:6].lower() != "_xlpm."]      # LET/LAMBDA parameters are local, not names
    except T.TokenizeError:
        return []
