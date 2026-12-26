"""Copy-on-write OOXML patch writer.

Only the parts an edit actually touches are re-serialised (with lxml, which preserves namespace
prefixes and ``mc:Ignorable`` declarations); every other part is copied byte-for-byte. Structural
edits update, together and in one pass, every object that can address the moved cells:

  sheet cells & row attributes, formulas on every sheet (incl. array ranges), defined names,
  merged cells, conditional formats (sqref + rule formulas), data validations (sqref + formulas),
  hyperlinks, auto-filters, sort states, page breaks, ignored errors, table ranges, chart series
  references, drawing anchors, legacy note anchors (comments + VML).

Anything that cannot be remapped with certified semantics raises UnsupportedOperationError
*before* the output is finalised.
"""
from __future__ import annotations

import bisect
import datetime as dt
import functools
import io
import re
import zipfile
from dataclasses import dataclass, field, replace
from itertools import accumulate

from lxml import etree

from ..adapters.package import NS, SafePackage, serialize_xml
from ..errors import UnsupportedOperationError
from ..inventory.cells import array_bounds
from ..formulas import tokenizer as T
from ..formulas.engine_form import table_from_xml
from ..formulas.evaluator import (Cell, CircularReference, Evaluator, ExcelError, Unverifiable)
from ..formulas.graph import UNREPEATABLE_FUNCS, DependencyGraph, analyse_formula
from ..formulas.references import (MAX_COL, MAX_ROW, ambiguous_sheet_names, cell_name, idx_to_col, parse_ref,
                                   sheet_key, split_cell)
from ..formulas.translate import (Extension, StructuralEdit, _3d_touches, _shift_index,
                                  translate_formula_copy, translate_formula_structural, translate_ref_structural,
                                  translate_sqref)

M = NS["main"]
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_REL_COMMENTS = "/comments"
_REL_VML = "/vmlDrawing"
_REL_DRAWING = "/drawing"
_REL_TABLE = "/table"
_CX = "http://schemas.microsoft.com/office/drawing/2014/chartex"
_XM = "http://schemas.microsoft.com/office/excel/2006/main"


def q(tag: str) -> str:
    return f"{{{M}}}{tag}"


def _refuse_unparsed(fn):
    """Formula text IronXL cannot parse is refused (never remapped or written blind)."""
    @functools.wraps(fn)
    def wrapper(*a, **kw):
        try:
            return fn(*a, **kw)
        except T.TokenizeError as exc:
            raise UnsupportedOperationError(f"formula text that cannot be parsed: {exc}") from exc
    return wrapper


@dataclass
class PatchLog:
    formulas_changed: int = 0
    formulas_extended: int = 0
    ref_errors_introduced: int = 0
    rows_inserted: int = 0
    rows_deleted: int = 0
    cells_written: int = 0
    parts_modified: set = field(default_factory=set)
    parts_removed: set = field(default_factory=set)
    notes: list = field(default_factory=list)
    stale_caches: list = field(default_factory=list)
    calc: dict = field(default_factory=dict)
    changed_cells: set = field(default_factory=set)   # (sheet,row,col) in final coordinates

    def to_dict(self) -> dict:
        return {"formulas_changed": self.formulas_changed, "formulas_extended": self.formulas_extended,
                "ref_errors_introduced": self.ref_errors_introduced, "rows_inserted": self.rows_inserted,
                "rows_deleted": self.rows_deleted, "cells_written": self.cells_written,
                "parts_modified": sorted(self.parts_modified), "parts_removed": sorted(self.parts_removed),
                "notes": self.notes, "stale_caches": self.stale_caches, "calc": self.calc}


class Patcher:
    def __init__(self, raw: bytes, *, name: str = "reference"):
        self.pkg = SafePackage(raw, name=name)
        self.trees: dict[str, etree._Element] = {}
        self.log = PatchLog()
        self.uncomputed: list = []
        self.sheets = {s["name"]: s for s in self.pkg.sheet_parts()}
        if ambiguous_sheet_names(self.sheets):
            raise UnsupportedOperationError("sheet names that only full case folding tells apart (Strasse, Straße)")
        self.wb_part = self.pkg.workbook_part()
        self.sst = self._load_sst()
        self._deshared: set[str] = set()        # sheets whose shared formulas are expanded
        self._formula_cells_changed: set[tuple[str, int, int]] = set()
        self._moved_from: dict[str, int] = {}   # sheet -> first row whose cells a row edit moved (or removed)
        self._arrays: dict[str, list] = {}      # sheet -> its array formulas' <f> elements (until invalidated)

    # -- part access ----------------------------------------------------------------------
    def tree(self, part: str) -> etree._Element:
        if part not in self.trees:
            self.trees[part] = self.pkg.xml(part)
        return self.trees[part]

    def touch(self, part: str) -> None:
        self.log.parts_modified.add(part)

    def _load_sst(self) -> list[str]:
        out = []
        for r in self.pkg.rels(self.wb_part):
            if r["type"].endswith("/sharedStrings") and r["part"] and self.pkg.has(r["part"]):
                out += [_rich_text(si) for si in self.pkg.xml(r["part"]).findall(q("si"))]
        return out

    def worksheet_names(self) -> list[str]:
        return [n for n, s in self.sheets.items() if s["kind"] == "worksheet" and s["part"]]

    def sheet_root(self, sheet: str) -> etree._Element:
        info = self.sheets.get(sheet)
        if info is None or info["kind"] != "worksheet":
            raise UnsupportedOperationError(f"sheet {sheet!r} is not an editable worksheet")
        fresh = info["part"] not in self.trees
        root = self.tree(info["part"])
        if fresh and root.xpath("boolean(m:sheetData/m:row[not(@r)] | m:sheetData/m:row/m:c[not(@r)])",
                                namespaces={"m": M}):
            raise UnsupportedOperationError(f"sheet {sheet!r} has rows or cells without a cell reference")
        return root

    def sheet_rel_parts(self, sheet: str, suffix: str) -> list[str]:
        part = self.sheets[sheet]["part"]
        return [r["part"] for r in self.pkg.rels(part) if r["type"].endswith(suffix) and r["part"]]

    # -- cells ------------------------------------------------------------------------------
    @staticmethod
    def _sheet_data(root) -> etree._Element:
        sd = root.find(q("sheetData"))
        if sd is None:
            raise UnsupportedOperationError("worksheet has no sheetData")
        return sd

    def _row_index(self, root) -> tuple[dict, list]:
        key = id(root)
        cache = self.__dict__.setdefault("_rowcache", {})
        if key not in cache:
            sd = self._sheet_data(root)
            rows = sd.findall(q("row"))
            cache[key] = ({int(x.get("r")): x for x in rows}, sorted(int(x.get("r")) for x in rows))
        return cache[key]

    def _invalidate_rows(self) -> None:
        self.__dict__["_rowcache"] = {}
        self._arrays = {}

    def _row(self, root, r: int, create: bool = True):
        idx, order = self._row_index(root)
        if r in idx:
            return idx[r]
        if not create:
            return None
        sd = self._sheet_data(root)
        new = etree.Element(q("row"))
        new.set("r", str(r))
        pos = bisect.bisect_left(order, r)
        if pos == 0:
            sd.insert(0, new)
        else:
            idx[order[pos - 1]].addnext(new)
        idx[r] = new
        order.insert(pos, r)
        return new

    @staticmethod
    def _cell(row_el, r: int, c: int, create: bool = True):
        ref = cell_name(r, c)
        prev = None
        for cel in row_el.findall(q("c")):
            cr, cc = split_cell(cel.get("r"))
            if cc == c:
                return cel
            if cc > c:
                break
            prev = cel
        if not create:
            return None
        new = etree.Element(q("c"))
        new.set("r", ref)
        if prev is None:
            row_el.insert(0, new)
        else:
            prev.addnext(new)
        return new

    def cell_at(self, root, r: int, c: int):
        """The <c> element at (r, c) of a sheet's root, or None."""
        row = self._row(root, r, create=False)
        return None if row is None else self._cell(row, r, c, create=False)

    def _style_of(self, root, r: int, c: int) -> str | None:
        row = self._row(root, r, create=False)
        if row is None:
            return None
        cel = self._cell(row, r, c, create=False)
        if cel is not None and cel.get("s"):
            return cel.get("s")
        return row.get("s") if row.get("customFormat") in ("1", "true") else None

    @staticmethod
    def _clear_content(cel) -> None:
        for child in list(cel):
            if etree.QName(child).localname in ("f", "v", "is"):
                cel.remove(child)
        for a in ("t", "cm", "vm"):
            if a in cel.attrib:
                del cel.attrib[a]

    @_refuse_unparsed
    def set_value(self, sheet: str, r: int, c: int, value, vtype: str, style_from: tuple[int, int] | None = None):
        cel = self._target(sheet, r, c, style_from)
        self._clear_content(cel)
        if vtype == "blank" or value is None:
            pass
        elif vtype == "number":
            v = etree.SubElement(cel, q("v"))
            v.text = _num_text(value)
        elif vtype == "bool":
            cel.set("t", "b")
            etree.SubElement(cel, q("v")).text = "1" if value else "0"
        elif vtype == "date":           # 'YYYY-MM-DD' (or with 'THH:MM:SS'): a serial in the cell's own format
            etree.SubElement(cel, q("v")).text = self._serial(value)
        elif vtype == "text":
            _inline_text(cel, str(value))
        else:
            raise UnsupportedOperationError(f"unknown value type {vtype}")
        self.touch(self.sheets[sheet]["part"])
        self.log.cells_written += 1
        self.log.changed_cells.add((sheet, r, c))

    def _serial(self, value: str) -> str:
        """An ISO date (and time) as this workbook's date serial (its 1900 or 1904 date system)."""
        when = dt.datetime.fromisoformat(value)
        pr = self.tree(self.wb_part).find(q("workbookPr"))
        base = dt.datetime(1904, 1, 1) if pr is not None and pr.get("date1904") in ("1", "true") else \
            dt.datetime(1899, 12, 30)
        if when < dt.datetime(1900, 3, 1) or when.tzinfo is not None:      # Excel's 1900 leap year; no time zones
            raise UnsupportedOperationError(f"date {value!r} cannot be written exactly")
        d = when - base
        return str(d.days) if not d.seconds and not d.microseconds else repr(d.days + d.seconds / 86400 +
                                                                              d.microseconds / 864e8)

    @_refuse_unparsed
    def set_formula(self, sheet: str, r: int, c: int, formula: str, style_from: tuple[int, int] | None = None):
        T.tokenize(_xml_safe(formula))  # validate: raises on malformed formula text
        cel = self._target(sheet, r, c, style_from)
        self._clear_content(cel)
        f = etree.SubElement(cel, q("f"))
        f.text = formula
        self.touch(self.sheets[sheet]["part"])
        self.log.cells_written += 1
        self.log.changed_cells.add((sheet, r, c))
        self._formula_cells_changed.add((sheet, r, c))

    def _target(self, sheet: str, r: int, c: int, style_from: tuple[int, int] | None):
        """The cell an edit replaces (its shared-formula group is expanded first). Replacing an array formula's
        anchor takes its stored results with it; a cell elsewhere in an array's range, or the anchor of a fixed
        multi-cell array, is refused (Excel refuses to change part of an array; a value blocks a spill)."""
        root = self.sheet_root(sheet)
        if sheet not in self._arrays:
            self._arrays[sheet] = [f for f in root.iter(q("f")) if f.get("t") == "array"]
        for f in self._arrays[sheet]:
            ar, ac = split_cell(f.getparent().get("r"))
            r1, c1, r2, c2 = array_bounds(f.get("ref"), ar, ac)
            if r1 <= r <= r2 and c1 <= c <= c2:
                if (r, c) != (ar, ac) or (f.getparent().get("cm") is None and (r1, c1) != (r2, c2)):
                    raise UnsupportedOperationError(f"{sheet}!{cell_name(r, c)}: changing part of the array "
                                                    f"formula {f.get('ref')}")
                self._clear_range(sheet, r1, c1, r2, c2, keep=(r, c))      # its stored results go with it
                self._invalidate_rows()
                break
        cel = self._cell(self._row(root, r), r, c)
        if cel.find(q("f")) is not None and cel.find(q("f")).get("t") == "shared":
            self.deshare_all(sheet)            # a replaced master would orphan its group
        if style_from and not cel.get("s"):
            s = self._style_of(root, *style_from)
            if s:
                cel.set("s", s)
        return cel

    # -- shared formulas ---------------------------------------------------------------------
    @_refuse_unparsed
    def deshare_all(self, only: str | None = None) -> None:
        """Expand shared formulas into equivalent individual ones, on every sheet or on sheet ``only``."""
        for sheet in [only] if only else self.worksheet_names():
            if sheet in self._deshared:
                continue
            self._deshared.add(sheet)
            root = self.sheet_root(sheet)
            masters: dict[str, tuple[str, int, int]] = {}
            children = []
            for f in root.iter(q("f")):
                if f.get("t") != "shared":
                    continue
                cel = f.getparent()
                r, c = split_cell(cel.get("r"))
                if f.text:
                    masters[f.get("si")] = (f.text, r, c)
                children.append((f, r, c))
            if not children:
                continue
            for f, r, c in children:
                si = f.get("si")
                if si not in masters:
                    raise UnsupportedOperationError(f"{sheet}: shared formula group {si} has no master")
                f.text = _copied(masters[si], r, c)
                for a in ("t", "si", "ref"):
                    if a in f.attrib:
                        del f.attrib[a]
            self.touch(self.sheets[sheet]["part"])
            self.log.notes.append(f"{sheet}: {len(children)} shared formulas expanded to equivalent individual formulas")

    # -- structural edits ---------------------------------------------------------------------
    @_refuse_unparsed
    def insert_rows(self, sheet: str, at: int, count: int, exemplar_row: int | None,
                    extensions: list[Extension] | None = None) -> None:
        if count <= 0:
            return
        edit = StructuralEdit(sheet, "row", at, count, tuple(extensions or ()))
        self._structural([edit], lambda r: _shift_index(r, at, count), exemplar_row)
        self.log.rows_inserted += count

    def delete_rows(self, sheet: str, at: int, count: int) -> None:
        self.delete_row_runs(sheet, [(at, count)])

    @_refuse_unparsed
    def delete_row_runs(self, sheet: str, runs: list[tuple[int, int]]) -> None:
        """delete_rows for each (at, count) in turn. Deletions each below the one before are applied together:
        rows and cell formulas, the bulk of the work, are then moved once."""
        edits = [StructuralEdit(sheet, "row", at, -count) for at, count in runs if count > 0]
        while edits:
            n = 1
            while n < len(edits) and edits[n].at - edits[n].count - 1 < edits[n - 1].at:
                n += 1
            self._structural(edits[:n], _Deletions(edits[:n]), None)
            self.log.rows_deleted += sum(-e.count for e in edits[:n])
            edits = edits[n:]

    def _structural(self, edits: list[StructuralEdit], move, exemplar_row: int | None) -> None:
        """Apply ``edits`` in turn (one insert, or deletions each below the one before); ``move`` maps a row number
        through all of them as ``_shift_index`` does."""
        self._invalidate_rows()
        self.deshare_all()
        sheet = edits[0].sheet
        root = self.sheet_root(sheet)
        for edit in edits:
            self._guard_pivots(edit)
            lo, hi = edit.at, edit.at - edit.count - 1           # rows deleted (none when inserting)
            for f in root.iter(q("f")):    # Excel refuses to split an array or delete part of it
                if f.get("t") == "array" and f.get("ref"):        # (an array without a ref is its anchor alone)
                    r1, _, r2, _ = array_bounds(f.get("ref"), 0, 0)
                    if r1 < edit.at <= r2 if edit.count > 0 else lo <= r2 and r1 <= hi and not lo <= r1 <= r2 <= hi:
                        raise UnsupportedOperationError(f"{sheet}: the row edit would split array formula "
                                                        f"{f.get('ref')}")
                    # an array's range moves with its rows but never grows with a region: Excel resizes none
                    moved = translate_ref_structural(parse_ref(f.get("ref")), sheet, replace(edit, extensions=()))[0]
                    f.set("ref", moved.text())
            self._shift_sheet_objects(root, edit, exemplar_row)
            for sh in self.worksheet_names():
                self._translate_sheet_formulas(sh, edit)
            self._translate_defined_names(edit)
            self._translate_tables(edit)
            self._translate_charts(edit)
            self._shift_drawings(edit)
            self._shift_comments(edit)
        for cells in (self._formula_cells_changed, self.log.changed_cells):    # kept in final coordinates
            mine = {x for x in cells if sheet_key(x[0]) == sheet_key(sheet)}
            cells -= mine
            cells |= {(s, nr, c) for s, r, c in mine for nr, deleted in [move(r)] if not deleted}
        self._shift_sheet_rows(root, edits[0], move, exemplar_row)
        translate = functools.partial(self._deleted_in_formula, rows=move)
        if edits[0].count > 0:
            def translate(text, home, row, where, e=edits[0]):     # rows below the insert have already moved
                home_row = (row - e.count if row >= e.at else row) if sheet_key(home) == sheet_key(sheet) else None
                return self._translate_formula_text(text, home, e, where, home_row)
        for sh in self.worksheet_names():
            self._translate_cell_formulas(sh, sheet, translate)
        self._moved_from[sheet] = min([self._moved_from.get(sheet, MAX_ROW)] + [e.at for e in edits])
        self.touch(self.sheets[sheet]["part"])
        self._invalidate_rows()

    def _shift_sheet_rows(self, root, edit: StructuralEdit, move, exemplar_row: int | None) -> None:
        sd = self._sheet_data(root)
        rows = sd.findall(q("row"))
        by_r = {int(row.get("r")): row for row in rows}
        exemplar = by_r.get(exemplar_row)
        skip = {"r"} if exemplar is not None and _in_collapsed_group(by_r, exemplar_row) else {"r", "hidden", "collapsed"}
        for row in rows:
            r = int(row.get("r"))
            nr, deleted = move(r)
            if deleted:
                sd.remove(row)
                continue
            if nr != r:
                row.set("r", str(nr))
                for cel in row.findall(q("c")):
                    _, c = split_cell(cel.get("r"))
                    cel.set("r", cell_name(nr, c))
        if edit.count > 0:
            anchor = None
            for row in sd.findall(q("row")):
                if int(row.get("r")) < edit.at:
                    anchor = row
                else:
                    break
            for i in range(edit.count):
                nr = edit.at + i
                new = etree.Element(q("row"))
                if exemplar is not None:
                    for k, v in exemplar.attrib.items():
                        if k not in skip:
                            new.set(k, v)
                new.set("r", str(nr))
                if exemplar is not None:
                    for cel in exemplar.findall(q("c")):
                        _, c = split_cell(cel.get("r"))
                        nc = etree.SubElement(new, q("c"))
                        nc.set("r", cell_name(nr, c))
                        if cel.get("s"):
                            nc.set("s", cel.get("s"))
                if anchor is None:
                    sd.insert(0, new)
                else:
                    anchor.addnext(new)
                anchor = new

    def _shift_sheet_objects(self, root, edit: StructuralEdit, exemplar_row: int | None) -> None:
        sheet = edit.sheet
        # merged cells
        mcs = root.find(q("mergeCells"))
        if mcs is not None:
            new_merges = []
            for mc in list(mcs.findall(q("mergeCell"))):
                ref = parse_ref(mc.get("ref"))
                if ref is None:
                    continue
                if exemplar_row is not None and edit.count > 0 and ref.is_range:
                    r1, c1, r2, c2 = ref.bounds()
                    if r1 == r2 == exemplar_row:
                        for i in range(edit.count):
                            nr = edit.at + i
                            new_merges.append(f"{cell_name(nr, c1)}:{cell_name(nr, c2)}")
                new, errs, _ = translate_ref_structural(ref, sheet, edit)
                if errs or new.bounds()[:2] == new.bounds()[2:]:     # deleted, or shrunk to a single cell
                    mcs.remove(mc)
                else:
                    mc.set("ref", new.text())
            for m in new_merges:
                el = etree.SubElement(mcs, q("mergeCell"))
                el.set("ref", m)
            mcs.set("count", str(len(mcs.findall(q("mergeCell")))))
            if not len(mcs):
                root.remove(mcs)               # an empty mergeCells is not valid
        hls = root.find(q("hyperlinks"))
        if hls is not None:
            for hl in list(hls.findall(q("hyperlink"))):
                new = translate_sqref(hl.get("ref", ""), sheet, edit)
                if not new:
                    raise UnsupportedOperationError(f"{sheet}: deleting rows would drop hyperlink {hl.get('ref')}")
                hl.set("ref", new)
        for el in list(root.iter(q("autoFilter"), q("sortState"), q("sortCondition"), q("ignoredError"),
                                 q("selection"), q("protectedRange"))):
            for attr in ("ref", "sqref", "activeCell"):
                if el.get(attr) and el.getparent() is not None:
                    new = translate_sqref(el.get(attr), sheet, edit)
                    if new:
                        el.set(attr, new)
                    elif el.tag in (q("ignoredError"), q("selection")):   # Excel forgets these with their cells
                        el.getparent().remove(el)
                    else:
                        raise UnsupportedOperationError(f"{sheet}: deleting rows would remove the whole "
                                                        f"{etree.QName(el).localname} {el.get(attr)}")
        ie = root.find(q("ignoredErrors"))
        if ie is not None and not len(ie):
            root.remove(ie)                      # an empty ignoredErrors is not valid
        rb = root.find(q("rowBreaks"))
        if rb is not None:
            for brk in list(rb.findall(q("brk"))):
                nr, deleted = _shift_index(int(brk.get("id")), edit.at, edit.count)
                if deleted:
                    rb.remove(brk)
                else:
                    brk.set("id", str(nr))
            n = len(rb.findall(q("brk")))
            rb.set("count", str(n))
            rb.set("manualBreakCount", str(sum(1 for b in rb.findall(q("brk")) if b.get("man") in ("1", "true"))))
        # extension lists hold x14 rules we cannot remap
        ext = root.find(q("extLst"))
        if ext is not None and any(etree.QName(e).localname in ("conditionalFormattings", "dataValidations",
                                                               "sparklineGroups") for e in ext.iter()):
            raise UnsupportedOperationError(f"{sheet}: extension-list rules (x14 formats/validations/sparklines) "
                                            "cannot be remapped under structural edits")

    def _translate_formula_text(self, text: str, home: str | None, edit: StructuralEdit, where: str,
                                home_row: int | None = None) -> str:
        res = translate_formula_structural(text, home or "\x00", edit, home_row)
        if res.unsupported:
            raise UnsupportedOperationError(f"{where}: {'; '.join(res.unsupported)}")
        self._log_ref_errors(where, res.ref_errors)
        self.log.formulas_extended += res.extended
        return res.text

    def _translate_cell_formulas(self, sheet: str, edited: str, translate) -> None:
        touched = False
        for f in self.sheet_root(sheet).iter(q("f")):
            cel = f.getparent()
            if f.get("t") == "dataTable":
                if sheet == edited:
                    raise UnsupportedOperationError(f"{sheet}: what-if data table cannot be remapped")
                continue
            if f.text:
                r, c = split_cell(cel.get("r"))
                new = translate(f.text, sheet, r, where=f"{sheet}!{cel.get('r')}")
                if new != f.text:
                    f.text = new
                    touched = True
                    self.log.formulas_changed += 1
                    self._formula_cells_changed.add((sheet, r, c))
        if touched:
            self.touch(self.sheets[sheet]["part"])

    def _deleted_in_formula(self, text: str, home: str, row: int, *, rows: "_Deletions", where: str) -> str:
        """``text`` after the deletions of ``rows``, each reference moved once: what translate_formula_structural
        gives applied edit by edit."""
        out, errors, spans = [], 0, []
        for t in T.tokenize(text):
            txt = t.text
            if t.kind == T.OPERAND and t.sub == "ref":
                ref = parse_ref(t.text)
                if ref.is_3d:
                    if _3d_touches(ref, rows.edits[0]):
                        spans.append(f"3-D reference {t.text} spans edited sheet {rows.sheet}")
                elif not (ref.is_external or ref.is_error) and sheet_key(ref.resolved_sheet(home)) == rows.key:
                    new = rows.ref(ref)
                    errors += new.is_error
                    txt = new.text() if new != ref else txt
            out.append(txt)
        if spans:
            raise UnsupportedOperationError(f"{where}: {'; '.join(spans)}")
        self._log_ref_errors(where, errors)
        return "".join(out)

    def _log_ref_errors(self, where: str, n: int) -> None:
        if n:
            self.log.ref_errors_introduced += n
            self.log.notes.append(f"{where}: {n} reference(s) became #REF!")

    def _translate_sheet_formulas(self, sheet: str, edit: StructuralEdit) -> None:
        root = self.sheet_root(sheet)
        touched = False
        for hl in root.iter(q("hyperlink")):          # internal link targets ("A10", "Data!A10", a name)
            loc = hl.get("location")
            if not loc:
                continue
            try:
                res = translate_formula_structural(loc, sheet, edit)
            except Exception:
                res = None
            if res is None or res.unsupported or res.ref_errors:
                raise UnsupportedOperationError(f"{sheet}: hyperlink target {loc} cannot be remapped")
            if res.text != loc:
                hl.set("location", res.text)
                touched = True
        for el in root.iter(f"{{{_XM}}}f"):      # x14 rules, sparklines (extLst): refused if the edit reaches them
            if (el.text or "") != self._translate_formula_text(el.text or "", sheet, edit, f"{sheet} extension rule"):
                raise UnsupportedOperationError(f"{sheet}: extension-list rule {el.text} cannot be remapped")
        # conditional formats and data validations: a rule's formula is written as at the first cell of its range
        for rule in list(root.iter(q("conditionalFormatting"), q("dataValidation"))):
            sqref = rule.get("sqref")
            if not sqref:
                raise UnsupportedOperationError(f"{sheet}: a conditional format or validation has no range")
            if sheet == edit.sheet:
                new = translate_sqref(sqref, sheet, edit)
                if not new:                      # the rule goes with its cells
                    rule.getparent().remove(rule)
                    touched = True
                    continue
                rule.set("sqref", new)
            first, new_first = (parse_ref(x.split()[0]) for x in (sqref, rule.get("sqref")))
            moved, errs, _ = translate_ref_structural(first, sheet, edit) if sheet == edit.sheet else (first, 0, 0)
            base, new_base = first.bounds()[0], new_first.bounds()[0]
            if (errs or moved.bounds() != new_first.bounds()) and any(
                    el.text for el in rule.iter(q("formula"), q("formula1"), q("formula2"))):
                # its first range went (or changed shape): the formula's anchor may move to another column
                raise UnsupportedOperationError(f"{sheet}: the rule on {sqref} loses the cell its formula is "
                                                "written for")
            for el in rule.iter(q("formula"), q("formula1"), q("formula2")):
                new = el.text and self._rebased(el.text, sheet, edit, base, new_base, f"{sheet} rule formula")
                if new != el.text:
                    el.text = new
                    touched = True
        dvs = root.find(q("dataValidations"))
        if dvs is not None:
            dvs.set("count", str(len(dvs)))
            if not len(dvs):
                root.remove(dvs)                 # an empty dataValidations is not valid
        if touched:
            self.touch(self.sheets[sheet]["part"])

    def _translate_defined_names(self, edit: StructuralEdit) -> None:
        wb = self.tree(self.wb_part)
        dns = wb.find(q("definedNames"))
        if dns is None:
            return
        by_index = {str(s["index"]): s["name"] for s in self.sheets.values()}
        changed = False
        for dn in dns.findall(q("definedName")):
            if not dn.text:
                continue
            home = by_index.get(dn.get("localSheetId")) if dn.get("localSheetId") is not None else None
            new = self._translate_formula_text(dn.text, home, edit, f"defined name {dn.get('name')}")
            if new != dn.text:
                dn.text = new
                changed = True
        if changed:
            self.touch(self.wb_part)

    def _rebased(self, text: str, sheet: str, edit: StructuralEdit, base: int, new_base: int, where: str) -> str:
        """``text`` is written as on row ``base`` (0: position-free) of ``sheet``, and goes on row ``new_base``
        after the edit: the formula of the first row from ``base`` that survives is translated where it is, then
        rebased. Anything not exact (a reference lost or crossing the edit) is refused."""
        moved = base and sheet == edit.sheet
        shift = (lambda r: _shift_index(r, edit.at, edit.count)) if moved else (lambda r: (r, False))
        k0 = edit.at - edit.count if shift(base)[1] else base
        res = translate_formula_structural(translate_formula_copy(text, k0 - base, 0), sheet, edit)
        new = translate_formula_copy(res.text, new_base - shift(k0)[0], 0)
        if res.unsupported or res.ref_errors or new.count("#REF!") > text.count("#REF!"):
            raise UnsupportedOperationError(f"{where}: formula {text} cannot be remapped")
        return new

    def _translate_tables(self, edit: StructuralEdit) -> None:
        for sheet in self.worksheet_names():
            for part in self.sheet_rel_parts(sheet, _REL_TABLE):
                root = self.tree(part)
                hdr = root.get("headerRowCount") != "0"
                d1 = parse_ref(root.get("ref")).bounds()[0] + hdr          # first data row
                if sheet == edit.sheet:
                    self._move_table(root, part, edit)
                nd1 = parse_ref(root.get("ref")).bounds()[0] + hdr
                for el in root.iter(q("calculatedColumnFormula"), q("totalsRowFormula")):
                    # a calculated column's formula is written as on the first data row; a totals formula sits on
                    # the totals row, which moves with the table (so nothing to rebase)
                    calc = el.tag == q("calculatedColumnFormula")
                    new = el.text and self._rebased(el.text, sheet, edit, d1 if calc else 0, nd1 if calc else 0,
                                                    f"table {root.get('name')}")
                    if new != el.text:
                        el.text = new
                        self.touch(part)

    def _move_table(self, root, part: str, edit: StructuralEdit) -> None:
        changed = False
        for el in [root] + list(root.iter(q("autoFilter"), q("sortState"), q("sortCondition"))):
            if el.get("ref"):
                ref = parse_ref(el.get("ref"))
                r1, _, r2, _ = ref.bounds()
                new, errs, _ = translate_ref_structural(ref, edit.sheet, edit)
                hdr, tot = root.get("headerRowCount") != "0", int(root.get("totalsRowCount") or 0)
                lo, hi = edit.at, edit.at - edit.count - 1      # rows deleted (none when inserting)
                if errs or (el is root and ((hdr and lo <= r1 <= hi) or (tot and lo <= r2 <= hi)
                                            or lo <= r1 + hdr <= r2 - tot <= hi)):
                    raise UnsupportedOperationError(f"table {root.get('name')}: deletion removes its header, "
                                                    "totals or every data row")
                # rows appended directly below a table become table rows (Excel auto-expansion)
                if edit.count > 0 and el is root and edit.at == r2 + 1 and \
                        root.get("totalsRowCount") in (None, "0") and any(
                        x.first <= r2 <= x.last + 1 and x.last == r2 for x in edit.extensions):
                    new = parse_ref(f"{ref.start.text()}:{idx_to_col(ref.end.col)}{r2 + edit.count}")
                if new.text() != el.get("ref"):
                    el.set("ref", new.text())
                    changed = True
        if changed:
            self.touch(part)

    def _all_chart_parts(self) -> list[str]:
        return [p for p in self.pkg.order if p.startswith("xl/charts/chart") and p.endswith(".xml")]

    def _translate_charts(self, edit: StructuralEdit) -> None:
        cns = NS["c"]
        for part in self._all_chart_parts():
            root = self.tree(part)
            changed = False
            for f in root.iter(f"{{{cns}}}f", f"{{{_CX}}}f"):
                if not f.text:
                    continue
                new = self._translate_formula_text(f.text, None, edit, f"chart {part}")
                if new != f.text:
                    f.text = new
                    changed = True
            if changed:
                self.touch(part)
                self.log.stale_caches.append({"part": part, "kind": "chart_cache",
                                              "note": "series references remapped; cached points refresh on open"})

    def _shift_drawings(self, edit: StructuralEdit) -> None:
        xdr = NS["xdr"]
        for part in self.sheet_rel_parts(edit.sheet, _REL_DRAWING):
            root = self.tree(part)
            changed = False
            # anchors anywhere, also inside mc:AlternateContent (e.g. chartEx frames)
            for anchor in root.iter(f"{{{xdr}}}twoCellAnchor", f"{{{xdr}}}oneCellAnchor"):
                if anchor.get("editAs") == "absolute":
                    continue
                gone, span = 0, []
                for pos in ("from", "to"):
                    el = anchor.find(f"{{{xdr}}}{pos}/{{{xdr}}}row")
                    if el is None:
                        continue
                    r = int(el.text) + 1
                    nr, deleted = _shift_index(r, edit.at, edit.count)
                    if deleted:
                        gone += 1
                        if gone == 2:
                            raise UnsupportedOperationError(f"{edit.sheet}: deleting rows would remove a drawing "
                                                            "object anchored wholly in them")
                        nr = edit.at if pos == "from" else max(edit.at - 1, 1)
                    span.append(nr - r)
                    if nr != r:
                        el.text = str(nr - 1)
                        changed = True
                if anchor.get("editAs") == "oneCell" and len(set(span)) > 1:
                    raise UnsupportedOperationError(f"{edit.sheet}: the row edit would resize a drawing object "
                                                    "that moves with its cells without sizing")
            if changed:
                self.touch(part)

    def _shift_comments(self, edit: StructuralEdit) -> None:
        for part in self.sheet_rel_parts(edit.sheet, _REL_COMMENTS):
            root = self.tree(part)
            changed = False
            cl = root.find(q("commentList"))
            for cm in (cl if cl is not None else []):
                r, c = split_cell(cm.get("ref"))
                nr, deleted = _shift_index(r, edit.at, edit.count)
                if deleted:
                    raise UnsupportedOperationError(f"{edit.sheet}: deleting rows would drop note at {cm.get('ref')}")
                if nr != r:
                    cm.set("ref", cell_name(nr, c))
                    changed = True
            if changed:
                self.touch(part)
        if self.sheet_rel_parts(edit.sheet, "/threadedComment"):
            raise UnsupportedOperationError(f"{edit.sheet}: threaded comments cannot be remapped under row edits")
        for part in self.sheet_rel_parts(edit.sheet, _REL_VML):
            try:
                root = self.tree(part)        # once parsed, the tree carries earlier edits' shifts
            except Exception as exc:
                raise UnsupportedOperationError(f"{part}: legacy VML not well-formed; note anchors cannot be remapped") from exc
            changed = False
            for el in root.iter():
                ln = etree.QName(el).localname if isinstance(el.tag, str) else ""
                if ln == "Row" and el.text and el.text.strip().isdigit():
                    r = int(el.text.strip()) + 1
                    nr, deleted = _shift_index(r, edit.at, edit.count)
                    if not deleted and nr != r:
                        el.text = str(nr - 1)
                        changed = True
                elif ln == "Anchor" and el.text:
                    nums = [x.strip() for x in el.text.split(",")]
                    if len(nums) == 8 and all(n.lstrip("-").isdigit() for n in nums):
                        for idx in (2, 6):
                            r = int(nums[idx]) + 1
                            nr, deleted = _shift_index(r, edit.at, edit.count)
                            if deleted:
                                nr = edit.at
                            nums[idx] = str(nr - 1)
                        new = ", ".join(nums)
                        if new != el.text:
                            el.text = new
                            changed = True
            if changed:
                self.touch(part)

    def _guard_pivots(self, edit: StructuralEdit) -> None:
        if self.sheet_rel_parts(edit.sheet, "/pivotTable"):
            raise UnsupportedOperationError(f"{edit.sheet}: a pivot table on the sheet cannot be moved")
        for p in self.pkg.order:
            if p.startswith("xl/pivotCache/pivotCacheDefinition") and p.endswith(".xml"):
                root = self.tree(p)
                for ws in root.iter(f"{{{M}}}worksheetSource"):
                    if sheet_key(ws.get("sheet") or "") == sheet_key(edit.sheet):
                        ref = parse_ref(ws.get("ref") or "A1")
                        r1, _, r2, _ = ref.bounds() if ref else (1, 1, 1, 1)
                        if edit.at <= r2 + 1:
                            raise UnsupportedOperationError(
                                f"structural edit on {edit.sheet} affects pivot cache source {ws.get('ref')}; "
                                "needs a certified pivot backend")

    def _update_dimension(self, root) -> None:
        dim = root.find(q("dimension"))
        if dim is None:
            return
        mr = mc = 0
        lo_r = lo_c = None
        for row in self._sheet_data(root).findall(q("row")):
            for cel in row.findall(q("c")):
                r, c = split_cell(cel.get("r"))
                mr, mc = max(mr, r), max(mc, c)
                lo_r = r if lo_r is None else min(lo_r, r)
                lo_c = c if lo_c is None else min(lo_c, c)
        if mr:
            dim.set("ref", f"{cell_name(lo_r, lo_c)}:{cell_name(mr, mc)}" if (lo_r, lo_c) != (mr, mc)
                    else cell_name(mr, mc))

    def _drop_calc_chain(self) -> None:
        part = "xl/calcChain.xml"
        if not self.pkg.has(part) or part in self.log.parts_removed:
            return
        self.log.parts_removed.add(part)
        rels_part = SafePackage.rels_part_for(self.wb_part)
        rels = self.tree(rels_part)
        for r in list(rels):
            if r.get("Type", "").endswith("/calcChain"):
                rels.remove(r)
        self.touch(rels_part)
        ct = self.tree("[Content_Types].xml")
        for o in list(ct):
            if o.get("PartName") == "/" + part:
                ct.remove(o)
        self.touch("[Content_Types].xml")
        self.log.notes.append("calcChain.xml removed (calculation-order cache; Excel rebuilds it)")

    # -- calculation caches ------------------------------------------------------------------------
    def refresh_caches(self, extra_dirty: set | None = None, *, unrepeatable: bool = False) -> dict:
        """Recompute caches of every formula downstream of an edit with the built-in oracle.

        Verified results are written as cached values; unverifiable dirty cells have their stale cache
        removed; untouched formulas keep their original (Excel-computed) cache. fullCalcOnLoad is set
        whenever anything changed so Excel recalculates on open. With ``unrepeatable`` the results of
        TODAY/NOW/RAND/CELL/INFO formulas (and what depends on them) are refreshed too: their stored values
        are then removed here and supplied by Excel (``fill_caches``).

        An array formula that must be recalculated takes its whole result with it: the stored results in the
        rest of its range are removed too (never left stale), and so is every cache computed from them. The
        built-in engine computes no array results; Excel supplies them (``fill_spills``).
        """
        src, graph = self._calc_state()
        seeds = set(self.log.changed_cells) | set(self._formula_cells_changed) | (extra_dirty or set())
        if unrepeatable:
            seeds |= {k for k, info in graph.formulas.items() if UNREPEATABLE_FUNCS.intersection(info.functions)}
        for sheet, top in self._moved_from.items():     # what a cell holds there changed even where no text did:
            seeds |= set(graph.formula_cells_in(sheet, top, 1, MAX_ROW, MAX_COL))      # ROW() and the like
            seeds |= {k for k, info in graph.formulas.items()                         # SUM(A:A), INDEX(A:A,5)
                      if any(r2 >= top and sheet_key(s) == sheet_key(sheet) for s, _, _, r2, _ in info.refs)}
        dirty = {k for k in seeds if k in graph.formulas} | graph.downstream(seeds)
        dirty |= {k for k in graph.formulas if _no_result(src.element(*k))}     # never calculated: supply it if we can
        stats = {"evaluated": 0, "unverifiable": 0, "dirty": len(dirty), "kept_original_cache": 0,
                 "unverifiable_cells": [], "spill_cells_cleared": 0}
        self.uncomputed = self._recompute(src, graph, dirty, stats)
        stats["dirty"] = len(dirty)                     # with what _recompute added
        stats["kept_original_cache"] = len(graph.formulas) - stats["dirty"]
        if self.log.parts_modified:
            self._set_full_calc()
        self.log.calc = stats
        return stats

    def _calc_state(self):
        src = PatchedSource(self)
        graph = DependencyGraph()
        groups: dict = {}                    # shared-formula group -> its master's dependencies, how they move
        for key, cel in src.formula_elements():
            f, info = cel.find(q("f")), None
            if f.get("t") == "shared" and not f.text:
                g = (key[0], f.get("si"))
                if g not in groups:
                    groups[g] = _group_analysis(src, *g)
                info = groups[g] and _moved(groups[g], key)
            graph.add(info or analyse_formula(key, src.formula_text(key, cel, graph=True), src.defined_name))
        return src, graph

    def array_anchors(self, src=None) -> dict:
        """(sheet, row, col) of every array formula -> ((r1, c1, r2, c2) of its range, dynamic)."""
        src = src or PatchedSource(self)
        out = {}
        for key, cel in src.formula_elements():
            f = cel.find(q("f"))
            if f.get("t") == "array":
                out[key] = (array_bounds(f.get("ref"), key[1], key[2]), cel.get("cm") is not None)
        return out

    def _recompute(self, src, graph, dirty: set, stats: dict) -> list:
        """Recompute ``dirty`` formulas (plus everything that reads the results of a dirty array formula);
        returns those the built-in engine could not compute."""
        anchors = self.array_anchors(src)
        pending: set = set()                 # stored results of dirty array formulas: removed, not read
        seen: set = set()
        while True:
            fresh = set()
            for a in (dirty & anchors.keys()) - seen:
                seen.add(a)
                (r1, c1, r2, c2), _dyn = anchors[a]
                fresh |= {(a[0], r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)} - {a}
            fresh -= pending
            if not fresh:
                break
            pending |= fresh
            dirty |= graph.downstream(fresh)
        for sheet, r, c in sorted(pending):
            if (sheet, r, c) in self.log.changed_cells:      # planned content: left for Excel to judge
                continue
            cel = src.element(sheet, r, c)
            if cel is not None and cel.find(q("f")) is None and self._clear_result(cel):
                stats["spill_cells_cleared"] = stats.get("spill_cells_cleared", 0) + 1
                self.touch(self.sheets[sheet]["part"])
        src.pending = pending
        ev = Evaluator(src)
        uncomputed = []                      # (sheet, row, col) whose result the built-in engine cannot compute
        for key in sorted(dirty):
            sheet, r, c = key
            cel = src.element(sheet, r, c)
            if cel is None or cel.find(q("f")) is None:
                continue
            try:
                val = ev.value(sheet, r, c)
                try:
                    if isinstance(val, str):
                        _xml_safe(val)
                except UnsupportedOperationError as exc:
                    raise Unverifiable(str(exc)) from exc
                _write_result(cel, val, cache=True)
                stats["evaluated"] = stats.get("evaluated", 0) + 1
            except (Unverifiable, CircularReference) as exc:
                v = cel.find(q("v"))
                if v is not None:
                    cel.remove(v)
                if cel.get("t") in ("str", "b", "e", "n"):
                    del cel.attrib["t"]
                stats["unverifiable"] = stats.get("unverifiable", 0) + 1
                stats.setdefault("unverifiable_cells", []).append({"cell": f"{sheet}!{cell_name(r, c)}",
                                                                    "reason": str(exc)})
                if isinstance(exc, Unverifiable):     # a circular reference has no single result to supply
                    uncomputed.append(key)
            self.touch(self.sheets[sheet]["part"])
        return uncomputed

    @staticmethod
    def _clear_result(cel) -> bool:
        """Remove a stored (spilled) result from a value cell, keeping its style. True if there was one."""
        had = False
        for child in list(cel):
            if etree.QName(child).localname in ("v", "is"):
                cel.remove(child)
                had = True
        if "t" in cel.attrib:
            del cel.attrib["t"]
        return had

    def _clear_range(self, sheet: str, r1: int, c1: int, r2: int, c2: int, keep=None) -> None:
        root = self.sheet_root(sheet)
        for r in range(r1, r2 + 1):
            row = self._row(root, r, create=False)
            if row is None:
                continue
            for c in range(c1, c2 + 1):
                if (r, c) == keep:
                    continue
                cel = self._cell(row, r, c, create=False)
                if cel is not None and cel.find(q("f")) is None and self._clear_result(cel):
                    self.log.changed_cells.add((sheet, r, c))
        self.touch(self.sheets[sheet]["part"])

    def fill_caches(self, values: dict) -> int:
        """Store externally computed results (``{(sheet, row, col): value}``; errors as '#N/A'-style text)
        for formula cells whose result the built-in engine could not compute."""
        src = PatchedSource(self)
        n = 0
        for (sheet, r, c), val in values.items():
            cel = src.element(sheet, r, c)
            if cel is None or cel.find(q("f")) is None:
                continue
            val = _external(val)
            _write_result(cel, val, cache=True)
            self.touch(self.sheets[sheet]["part"])
            n += _storable(val)
        return n

    def fill_spills(self, results: dict) -> tuple[int, set]:
        """Store the whole result of array formulas as Excel computed it.

        ``results``: {anchor: (kind, rows, cols, values)} from ``excel_compute``. A dynamic array's range is
        resized to its result (cells it no longer reaches are left empty); a legacy array formula keeps its
        fixed range. A result that would land on any content other than the formula's own stored results is
        not written (Excel itself reports #SPILL! there). Returns (formulas filled, cells whose stored value
        changed or may have changed)."""
        src = PatchedSource(self)
        anchors = self.array_anchors(src)
        n, changed = 0, set()
        for key, (kind, rows, cols, vals) in results.items():
            if key not in anchors or rows < 1 or cols < 1:
                continue
            sheet, r, c = key
            (r1, c1, r2, c2), dynamic = anchors[key]
            if not dynamic and (rows, cols) != (r2 - r1 + 1, c2 - c1 + 1):
                continue                     # a legacy array's range is fixed: a different size is not its own
            old = {(rr, cc) for rr in range(r1, r2 + 1) for cc in range(c1, c2 + 1)}
            new = {(r + i, c + j) for i in range(rows) for j in range(cols)}
            blocked = False
            for rr, cc in new - old:
                cel = src.element(sheet, rr, cc)
                if cel is not None and (cel.find(q("f")) is not None or cel.find(q("v")) is not None
                                        or cel.find(q("is")) is not None):
                    blocked = True
                    break
            if blocked:
                continue
            root = self.sheet_root(sheet)
            anchor = src.element(sheet, r, c)
            _write_result(anchor, _external(vals[0][0]), cache=True)
            f = anchor.find(q("f"))
            f.set("ref", cell_name(r, c) if rows == cols == 1 else
                  f"{cell_name(r, c)}:{cell_name(r + rows - 1, c + cols - 1)}")
            for i in range(rows):
                for j in range(cols):
                    if i == j == 0:
                        continue
                    row = self._row(root, r + i)
                    cel = self._cell(row, r + i, c + j, create=False)
                    if cel is None:                # a cell the spill now reaches: it keeps the grid's format
                        st = self._style_of(root, r + i, c + j) or _col_style(root, c + j)
                        cel = self._cell(row, r + i, c + j)
                        if st:
                            cel.set("s", st)
                    if cel.find(q("f")) is not None:
                        continue
                    _write_result(cel, _external(vals[i][j]))
            for rr, cc in old - new:
                cel = self.cell_at(root, rr, cc)
                if cel is not None and cel.find(q("f")) is None:
                    self._clear_result(cel)
            changed |= {(sheet, rr, cc) for rr, cc in (old | new) - {(r, c)}}
            self.touch(self.sheets[sheet]["part"])
            n += 1
        self._invalidate_rows()
        return n, changed

    def refresh_after_spills(self, changed: set, done: set) -> dict:
        """Recompute what reads cells whose stored value a filled array result changed (a spill that grew
        reaches cells the first pass read as empty); ``done`` holds results Excel already supplied. Sets
        ``uncomputed`` to what the built-in engine could not compute."""
        src, graph = self._calc_state()
        dirty = graph.downstream(changed) - done
        stats = self.log.calc
        self.uncomputed = self._recompute(src, graph, dirty, stats) if dirty else []
        return stats

    def _set_full_calc(self) -> None:
        wb = self.tree(self.wb_part)
        calc = wb.find(q("calcPr"))
        if calc is None:
            calc = etree.Element(q("calcPr"))
            anchor = None
            for tag in ("definedNames", "externalReferences", "functionGroups", "sheets"):
                anchor = wb.find(q(tag))
                if anchor is not None:
                    break
            anchor.addnext(calc)
        if calc.get("fullCalcOnLoad") != "1":
            calc.set("fullCalcOnLoad", "1")
            self.touch(self.wb_part)

    # -- output -----------------------------------------------------------------------------------
    def save_bytes(self) -> bytes:
        if self.log.parts_modified:
            self._drop_calc_chain()          # it lists formula cells: one added or removed makes it invalid
        for info in self.sheets.values():    # the stored used range must cover every cell (readers trust it)
            if info["part"] in self.log.parts_modified and info["part"] in self.trees:
                self._update_dimension(self.trees[info["part"]])
        buf = io.BytesIO()
        src = zipfile.ZipFile(io.BytesIO(self.pkg.raw))
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as out:
            for name in self.pkg.order:
                if name in self.log.parts_removed:
                    continue
                info = self.pkg.infos[name]
                zi = zipfile.ZipInfo(name, date_time=info.date_time)
                zi.compress_type = zipfile.ZIP_DEFLATED
                zi.external_attr = info.external_attr
                if name in self.log.parts_modified and name in self.trees:
                    out.writestr(zi, serialize_xml(self.trees[name]))
                else:
                    out.writestr(zi, src.read(name))
        return buf.getvalue()


# Excel decodes text spelled like an escape (_x0041_ is "A"); openpyxl, which the verifier reads with, does not
_ESCAPE = re.compile(r"_x[0-9A-Fa-f]{4}_")


_CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


def _xml_safe(s: str) -> str:
    """Text as written. Refused when Excel would read it otherwise (an _xHHHH_ escape, a control character, a lone
    surrogate) or cannot hold it (over 32,767 UTF-16 units)."""
    try:
        units = len(s.encode("utf-16-le")) // 2
    except UnicodeEncodeError:
        units = -1
    if not 0 <= units <= 32767 or _ESCAPE.search(s) or _CONTROL.search(s):
        raise UnsupportedOperationError(f"text {s[:40]!r} cannot be stored exactly (escape sequence, control "
                                        "character, lone surrogate or over 32,767 characters)")
    return s


class _Deletions:
    """Where rows go under row deletions given edit by edit, each below the one before (so all in original rows)."""

    def __init__(self, edits: list[StructuralEdit]):
        self.edits, self.sheet, self.key = edits, edits[0].sheet, sheet_key(edits[0].sheet)
        self.cuts = sorted((e.at, e.at - e.count - 1) for e in edits)         # deleted (first, last), disjoint
        self.firsts = [a for a, _ in self.cuts]
        self.gone = list(accumulate(b - a + 1 for a, b in self.cuts))

    def __call__(self, r: int | None) -> tuple[int | None, bool]:
        i = -1 if r is None else bisect.bisect_right(self.firsts, r) - 1
        if i >= 0 and r <= self.cuts[i][1]:
            return None, True
        return (r - self.gone[i] if i >= 0 else r), False

    def _survivor(self, r: int, step: int) -> int:      # the nearest row at or after (step 1) / before r kept
        while (i := bisect.bisect_right(self.firsts, r) - 1) >= 0 and r <= self.cuts[i][1]:
            r = self.cuts[i][1] + 1 if step > 0 else self.cuts[i][0] - 1
        return r

    def ref(self, ref):
        """translate_ref_structural through every deletion: a range keeps the rows of it that remain."""
        s, e = ref.start, ref.end
        if e is None:
            if s.row is None:
                return ref
            nr, deleted = self(s.row)
            return replace(ref, is_error=True) if deleted else replace(ref, start=replace(s, row=nr))
        lo, hi = min(s.row or 1, e.row or MAX_ROW), max(s.row or 1, e.row or MAX_ROW)
        if (lo, hi) == (1, MAX_ROW):
            return ref
        a, b = self._survivor(lo, 1), self._survivor(hi, -1)
        if a > b:
            return replace(ref, is_error=True)
        nlo, nhi = self(a)[0], self(b)[0]
        if s.row > e.row:
            nlo, nhi = nhi, nlo
        return replace(ref, start=replace(s, row=nlo), end=replace(e, row=nhi))


def _no_result(cel) -> bool:
    """A formula cell holding no stored result (written by a tool that does not calculate); "" is t="str"."""
    v = cel.find(q("v"))
    return v is None or (not v.text and cel.get("t") != "str")


def _in_collapsed_group(rows: dict, r: int) -> bool:
    """Whether row r lies in a collapsed outline group: Excel marks the row bordering the group collapsed."""
    for level in range(1, int(rows[r].get("outlineLevel", "0")) + 1):
        for step in (-1, 1):
            i = r
            while i + step in rows and int(rows[i + step].get("outlineLevel", "0")) >= level:
                i += step
            edge = rows.get(i + step)
            if edge is not None and edge.get("collapsed") in ("1", "true"):
                return True
    return False


def _copied(master: tuple[str, int, int], r: int, c: int) -> str:
    """A shared formula's text at (r, c), from its master's (text, row, col)."""
    text, mr, mc = master
    return text if (r, c) == (mr, mc) else translate_formula_copy(text, r - mr, c - mc)


def _rich_text(si) -> str:
    """Text of a shared/inline string: its runs only, without phonetic (rPh) readings."""
    return "".join(t.text or "" for t in si.findall(q("t")) + si.findall(f"{q('r')}/{q('t')}"))


def _num_text(v) -> str:
    if isinstance(v, bool):
        return "1" if v else "0"
    try:
        finite = abs(float(v)) <= 1.7976931348623157e308        # False for NaN and infinities
    except (OverflowError, ValueError):
        finite = False
    if not finite:
        raise UnsupportedOperationError(f"number {v!r} cannot be stored in a workbook")
    if isinstance(v, int):
        return str(v)
    if hasattr(v, "is_finite"):           # Decimal
        return format(v.normalize(), "f") if v == v.to_integral_value() else str(v)
    f = float(v)
    if f == int(f) and abs(f) < 1e15:
        return str(int(f))
    return repr(f)


def _col_style(root, col: int) -> str | None:
    cols = root.find(q("cols"))
    for el in (cols if cols is not None else []):
        if int(el.get("min", 0)) <= col <= int(el.get("max", 0)):
            return el.get("style")
    return None


def _external(val):
    """A value from an external engine: error codes arrive as '#N/A'-style text."""
    if isinstance(val, str) and val.startswith("#") and val.upper() in T.ERRORS:
        return ExcelError(val.upper())
    return val


def _inline_text(cel, text: str) -> None:
    """Store text as an inline string (t="inlineStr"): never interpreted as a formula."""
    cel.set("t", "inlineStr")
    t = etree.SubElement(etree.SubElement(cel, q("is")), q("t"))
    t.text = _xml_safe(text)
    if t.text != t.text.strip() or "\n" in t.text:
        t.set(XML_SPACE, "preserve")


def _write_result(cel, val, *, cache: bool = False) -> None:
    """Store a value: a formula's cached result (``cache``), or a spilled result in a value cell, whose text is
    inline and never interpreted as a formula. A value Excel cannot store is left out (Excel computes it)."""
    if isinstance(val, str):                 # refused before anything is changed
        _xml_safe(val)
    elif _storable(val) and not isinstance(val, (bool, ExcelError)):
        _num_text(val or 0)
    Patcher._clear_result(cel)
    if not _storable(val) or (val is None and not cache):
        return
    if isinstance(val, str) and not cache:
        _inline_text(cel, val)
        return
    v = etree.SubElement(cel, q("v"))
    if isinstance(val, bool):
        cel.set("t", "b")
        v.text = "1" if val else "0"
    elif isinstance(val, ExcelError):
        cel.set("t", "e")
        v.text = val.code
    elif isinstance(val, str):
        cel.set("t", "str")
        v.text = _xml_safe(val)
    else:
        v.text = _num_text(val or 0)


# error values a cell can store as such; newer ones (#SPILL!, #CALC!, #FIELD!, ...) Excel stores as #VALUE! with
# rich-value metadata, and a file holding them as plain codes is one Excel refuses to open
_STORABLE_ERRORS = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"}


def _storable(val) -> bool:
    return not (isinstance(val, ExcelError) and val.code.upper() not in _STORABLE_ERRORS)


class PatchedSource:
    """CellSource over the patcher's in-memory XML (writer-side reader, independent of openpyxl)."""

    def __init__(self, p: Patcher):
        self.p = p
        self.masters: dict = {}              # (sheet, si) -> (text, row, col) of a shared formula's master
        self._formulas: list = []            # ((sheet, row, col), <c>) of every formula cell
        self.pending: set = set()
        self._index: dict[str, dict[tuple[int, int], etree._Element]] = {}
        self._bounds: dict[str, tuple[int, int]] = {}
        wb = p.tree(p.wb_part)
        pr = wb.find(q("workbookPr"))
        self.date1904 = pr is not None and pr.get("date1904") in ("1", "true")
        by_index = {str(s["index"]): s["name"] for s in p.sheets.values()}
        self._names = {}
        dns = wb.find(q("definedNames"))
        for dn in (dns if dns is not None else []):
            scope = by_index.get(dn.get("localSheetId")) if dn.get("localSheetId") is not None else None
            self._names[(dn.get("name", "").lower(), scope)] = dn.text or ""
        self._hidden: dict[str, set[int]] = {}
        self._filtered: set[str] = set()
        for sheet in p.worksheet_names():
            idx = {}
            mr = mc = 0
            root = p.sheet_root(sheet)
            if root.find(q("autoFilter")) is not None or root.find(q("tableParts")) is not None:
                self._filtered.add(sheet)     # conservative: a table may carry an autofilter
            hid = self._hidden.setdefault(sheet, set())
            for row in p._sheet_data(root).findall(q("row")):
                if row.get("hidden") in ("1", "true"):
                    hid.add(int(row.get("r")))
                for cel in row.findall(q("c")):
                    r, c = split_cell(cel.get("r"))
                    idx[(r, c)] = cel
                    mr, mc = max(mr, r), max(mc, c)
                    f = cel.find(q("f"))
                    if f is not None:
                        self._formulas.append(((sheet, r, c), cel))
                        if f.text and f.get("t") == "shared":
                            self.masters[(sheet, f.get("si"))] = (f.text, r, c)
            self._index[sheet] = idx
            self._bounds[sheet] = (mr, mc)

    def element(self, sheet, r, c):
        return self._index.get(sheet, {}).get((r, c))

    def formula_elements(self):
        return iter(self._formulas)

    def formula_text(self, key, cel, graph: bool = False) -> str:
        """A formula's text (a shared formula's other cells: its master's, copied to where they are). Array formulas
        are evaluated by Excel; for dependency analysis (``graph``) they read their real precedents."""
        f = cel.find(q("f"))
        if f.get("t") == "dataTable" or (not graph and (f.get("t") == "array" or f.get("cm"))):
            return "__IRONXL_ARRAY__()"
        if f.text or f.get("t") != "shared":
            return f.text or ""
        if (key[0], f.get("si")) not in self.masters:
            raise UnsupportedOperationError(f"{key[0]}: shared formula group {f.get('si')} has no master")
        try:
            return _copied(self.masters[(key[0], f.get("si"))], key[1], key[2])
        except T.TokenizeError:
            return self.masters[(key[0], f.get("si"))][0]   # unparseable either way: analysis reports it

    def cell(self, sheet, r, c) -> Cell:
        if (sheet, r, c) in self.pending:
            raise Unverifiable(f"{sheet}!{cell_name(r, c)} holds the result of an array formula being recalculated")
        cel = self.element(sheet, r, c)
        if cel is None:
            return Cell(None, None)
        if cel.find(q("f")) is not None:
            return Cell(None, self.formula_text((sheet, r, c), cel))
        t = cel.get("t")
        if t == "inlineStr":
            is_ = cel.find(q("is"))
            return _text_cell(_rich_text(is_) if is_ is not None else "")
        v = cel.find(q("v"))
        if v is None or v.text is None:
            return Cell(None, None)
        if t == "s":
            return _text_cell(self.p.sst[int(v.text)])
        if t == "b":
            return Cell(v.text in ("1", "true"), None)
        if t == "e":
            return Cell(ExcelError(v.text), None)
        if t == "str":
            return _text_cell(v.text)
        if t == "d":
            raise Unverifiable(f"{sheet}!{cell_name(r, c)} holds an ISO date (t=\"d\"), which is not evaluated")
        return Cell(float(v.text), None)

    def sheet_names(self):
        return list(self._index)

    def row_hidden(self, sheet, row) -> bool:
        return row in self._hidden.get(sheet, ())

    def has_filter(self, sheet) -> bool:
        return sheet in self._filtered

    def defined_name(self, name, sheet):
        return self._names.get((name.lower(), sheet)) or self._names.get((name.lower(), None))

    def used_bounds(self, sheet):
        return self._bounds.get(sheet, (0, 0))

    def table_defs(self):
        """Tables as the patched parts now define them (read each time: edits move them)."""
        return {t.name.upper(): t for s in self.p.worksheet_names() for t in
                (table_from_xml(s, self.p.tree(part)) for part in self.p.sheet_rel_parts(s, _REL_TABLE))}


def _group_analysis(src: PatchedSource, sheet: str, si: str):
    """Dependencies of a shared formula group from its master's: each reference coordinate moves with the cell or
    stays (seen by comparing the master with its copy one row and column on). None when that does not hold."""
    if (sheet, si) not in src.masters:
        return None
    text, mr, mc = src.masters[(sheet, si)]
    a = analyse_formula((sheet, mr, mc), text, src.defined_name)
    try:
        b = analyse_formula((sheet, mr, mc), translate_formula_copy(text, 1, 1), src.defined_name)
    except T.TokenizeError:
        return None
    if a.parse_error or len(a.refs) != len(b.refs) or a.ref_errors != b.ref_errors:
        return None
    moves = [tuple(y - x for x, y in zip(ra[1:], rb[1:])) for ra, rb in zip(a.refs, b.refs)]
    if any(d[0] != d[2] or d[1] != d[3] or not set(d) <= {0, 1} for d in moves):
        return None
    return a, moves, mr, mc


def _moved(group, key):
    """The analysis of a shared formula's cell at ``key`` (None if a reference would leave the sheet)."""
    a, moves, mr, mc = group
    dr, dc = key[1] - mr, key[2] - mc
    refs = [(s, r1 + dr * d[0], c1 + dc * d[1], r2 + dr * d[0], c2 + dc * d[1])
            for (s, r1, c1, r2, c2), d in zip(a.refs, moves)]
    if any(not (1 <= x[1] <= x[3] <= MAX_ROW and 1 <= x[2] <= x[4] <= MAX_COL) for x in refs):
        return None
    return replace(a, key=key, refs=refs)


def _text_cell(s: str) -> Cell:
    if _ESCAPE.search(s):         # Excel reads it decoded (_x0041_ is "A"): its length, comparisons... differ
        raise Unverifiable(f"text {s[:40]!r} contains an _xHHHH_ escape Excel decodes")
    return Cell(s, None)
