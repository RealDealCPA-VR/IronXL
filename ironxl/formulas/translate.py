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

from . import tokenizer as T
from .references import Coord, Ref, parse_ref, shift_coord


@dataclass(frozen=True)
class StructuralEdit:
    sheet: str
    axis: str            # "row" | "col"
    at: int              # first index affected (1-based)
    count: int           # >0 insert, <0 delete
    extensions: tuple["Extension", ...] = ()


@dataclass(frozen=True)
class Extension:
    """Grow ranges ending at ``last`` (and starting within [first-1, last]) by ``count``."""
    sheet: str
    first: int
    last: int
    col_lo: int
    col_hi: int
    count: int


@dataclass
class TranslateResult:
    text: str
    changed: bool = False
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


def translate_ref_structural(ref: Ref, home_sheet: str, edit: StructuralEdit) -> tuple[Ref, int, int]:
    """Return (new_ref, ref_error_count, extended_count)."""
    if ref.is_external or ref.is_error:
        return ref, 0, 0
    if ref.resolved_sheet(home_sheet) != edit.sheet:
        return ref, 0, 0
    attr = "row" if edit.axis == "row" else "col"
    s, e = ref.start, ref.end
    sv = getattr(s, attr)
    if e is None:
        if sv is None:
            return ref, 0, 0
        nv, deleted = _shift_index(sv, edit.at, edit.count)
        if deleted:
            return replace(ref, is_error=True), 1, 0
        return replace(ref, start=replace(s, **{attr: nv})), 0, 0
    ev = getattr(e, attr)
    if sv is None or ev is None:      # whole column under a row edit (or vice versa): unaffected
        return ref, 0, 0
    lo, hi = min(sv, ev), max(sv, ev)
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
            if ext.sheet != edit.sheet:
                continue
            c_lo = min(s.col or 1, e.col or 1)
            c_hi = max(s.col or 16384, e.col or 16384)
            # pre-edit range ended exactly at the region's last row
            if hi == ext.last and ext.first - 1 <= lo <= ext.last and lo != hi and \
                    c_hi >= ext.col_lo and c_lo <= ext.col_hi and edit.at == ext.last + 1:
                nhi += ext.count
                extended += 1
    if swapped:
        nlo, nhi = nhi, nlo
    return replace(ref, start=replace(s, **{attr: nlo}), end=replace(e, **{attr: nhi})), 0, extended


def translate_formula_structural(formula: str, home_sheet: str, edit: StructuralEdit) -> TranslateResult:
    toks = T.tokenize(formula)
    res = TranslateResult(formula)
    out = []
    for t in toks:
        if t.kind == T.OPERAND and t.sub == "ref":
            ref = parse_ref(t.text)
            if ref.is_3d:
                if _3d_touches(ref, edit):
                    res.unsupported.append(f"3-D reference {t.text} spans edited sheet {edit.sheet}")
                out.append(t.text)
                continue
            new, errs, ext = translate_ref_structural(ref, home_sheet, edit)
            res.ref_errors += errs
            res.extended += ext
            txt = new.text() if new != ref else t.text
            if txt != t.text:
                res.changed = True
            out.append(txt)
        else:
            out.append(t.text)
    res.text = "".join(out)
    return res


def _3d_touches(ref: Ref, edit: StructuralEdit) -> bool:
    # Without sheet order we cannot prove the span excludes the edited sheet: treat as touching
    # unless both endpoints are the same, different sheet.
    return not (ref.sheet == ref.sheet2 and ref.sheet != edit.sheet)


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
            out.append(new.text() if new != ref else t.text)
        else:
            out.append(t.text)
    return "".join(out)


def translate_sqref(sqref: str, home_sheet: str, edit: StructuralEdit) -> tuple[str, int, int]:
    """Translate a space-separated sqref (conditional formats, validations). Deleted parts drop."""
    from .references import parse_sqref, format_sqref
    refs = parse_sqref(sqref)
    out, dropped, ext_total = [], 0, 0
    for r in refs:
        new, errs, ext = translate_ref_structural(r, home_sheet, edit)
        ext_total += ext
        if errs:
            dropped += 1
            continue
        out.append(new)
    return format_sqref(out), dropped, ext_total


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
