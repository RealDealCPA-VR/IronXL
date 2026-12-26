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

import io
import re
import zipfile
from dataclasses import dataclass, field

from lxml import etree

from ..adapters.package import NS, SafePackage, parse_xml, serialize_xml
from ..errors import UnsupportedOperationError
from ..formulas import tokenizer as T
from ..formulas.evaluator import (Cell, CircularReference, Evaluator, ExcelError, Unverifiable)
from ..formulas.graph import UNREPEATABLE_FUNCS, DependencyGraph, analyse_formula
from ..formulas.references import cell_name, idx_to_col, parse_ref, split_cell
from ..formulas.translate import (Extension, StructuralEdit, _shift_index, translate_formula_copy,
                                  translate_formula_structural, translate_ref_structural, translate_sqref)

M = NS["main"]
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_REL_COMMENTS = "/comments"
_REL_VML = "/vmlDrawing"
_REL_DRAWING = "/drawing"
_REL_TABLE = "/table"
_REL_CHART = "/chart"


def q(tag: str) -> str:
    return f"{{{M}}}{tag}"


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
        self.wb_part = self.pkg.workbook_part()
        self.sst = self._load_sst()
        self._deshared = False
        self._formula_cells_changed: set[tuple[str, int, int]] = set()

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
                for si in self.pkg.xml(r["part"]).findall(q("si")):
                    out.append("".join(t.text or "" for t in si.iter(q("t"))))
        return out

    def worksheet_names(self) -> list[str]:
        return [n for n, s in self.sheets.items() if s["kind"] == "worksheet" and s["part"]]

    def sheet_root(self, sheet: str) -> etree._Element:
        info = self.sheets.get(sheet)
        if info is None or info["kind"] != "worksheet":
            raise UnsupportedOperationError(f"sheet {sheet!r} is not an editable worksheet")
        return self.tree(info["part"])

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

    def _row(self, root, r: int, create: bool = True):
        import bisect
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

    def set_value(self, sheet: str, r: int, c: int, value, vtype: str, style_from: tuple[int, int] | None = None):
        root = self.sheet_root(sheet)
        row = self._row(root, r)
        cel = self._cell(row, r, c)
        if style_from and not cel.get("s"):
            s = self._style_of(root, *style_from)
            if s:
                cel.set("s", s)
        self._clear_content(cel)
        if vtype == "blank" or value is None:
            pass
        elif vtype == "number":
            v = etree.SubElement(cel, q("v"))
            v.text = _num_text(value)
        elif vtype == "bool":
            cel.set("t", "b")
            etree.SubElement(cel, q("v")).text = "1" if value else "0"
        elif vtype == "text":
            # untrusted text is always stored as an inline *string*: never interpreted as a formula
            cel.set("t", "inlineStr")
            is_ = etree.SubElement(cel, q("is"))
            t = etree.SubElement(is_, q("t"))
            text = _xml_safe(str(value))
            t.text = text
            if text != text.strip() or "\n" in text:
                t.set(XML_SPACE, "preserve")
        else:
            raise UnsupportedOperationError(f"unknown value type {vtype}")
        self.touch(self.sheets[sheet]["part"])
        self.log.cells_written += 1
        self.log.changed_cells.add((sheet, r, c))

    def set_formula(self, sheet: str, r: int, c: int, formula: str, style_from: tuple[int, int] | None = None):
        T.tokenize(formula)  # validate: raises on malformed formula text
        root = self.sheet_root(sheet)
        row = self._row(root, r)
        cel = self._cell(row, r, c)
        if style_from and not cel.get("s"):
            s = self._style_of(root, *style_from)
            if s:
                cel.set("s", s)
        old = cel.find(q("f"))
        if old is not None and old.get("t") == "array":
            r1, c1, r2, c2 = _ref_bounds(old.get("ref"), r, c)
            if cel.get("cm") is None and (r1, c1) != (r2, c2):
                raise UnsupportedOperationError(f"{sheet}!{cell_name(r, c)}: replacing part of the array formula "
                                                f"{old.get('ref')} (Excel refuses to change part of an array)")
            self._clear_range(sheet, r1, c1, r2, c2, keep=(r, c))      # its spilled results go with it
        self._clear_content(cel)
        f = etree.SubElement(cel, q("f"))
        f.text = formula
        self.touch(self.sheets[sheet]["part"])
        self.log.cells_written += 1
        self.log.changed_cells.add((sheet, r, c))
        self._formula_cells_changed.add((sheet, r, c))

    # -- shared formulas ---------------------------------------------------------------------
    def deshare_all(self) -> None:
        if self._deshared:
            return
        self._deshared = True
        for sheet in self.worksheet_names():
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
                text, mr, mc = masters[si]
                f.text = text if (r, c) == (mr, mc) else translate_formula_copy(text, r - mr, c - mc)
                for a in ("t", "si", "ref"):
                    if a in f.attrib:
                        del f.attrib[a]
            self.touch(self.sheets[sheet]["part"])
            self.log.notes.append(f"{sheet}: {len(children)} shared formulas expanded to equivalent individual formulas")

    # -- structural edits ---------------------------------------------------------------------
    def insert_rows(self, sheet: str, at: int, count: int, exemplar_row: int | None,
                    extensions: list[Extension] | None = None) -> None:
        if count <= 0:
            return
        edit = StructuralEdit(sheet, "row", at, count, tuple(extensions or ()))
        self._structural(edit, exemplar_row)
        self.log.rows_inserted += count

    def delete_rows(self, sheet: str, at: int, count: int) -> None:
        if count <= 0:
            return
        self._structural(StructuralEdit(sheet, "row", at, -count), None)
        self.log.rows_deleted += count

    def _structural(self, edit: StructuralEdit, exemplar_row: int | None) -> None:
        self._invalidate_rows()
        self.deshare_all()
        self._guard_pivots(edit)
        root = self.sheet_root(edit.sheet)
        part = self.sheets[edit.sheet]["part"]
        self._shift_sheet_rows(root, edit, exemplar_row)
        self._shift_sheet_objects(root, edit, exemplar_row)
        for sh in self.worksheet_names():
            self._translate_sheet_formulas(sh, edit)
        self._translate_defined_names(edit)
        self._translate_tables(edit)
        self._translate_charts(edit)
        self._shift_drawings(edit)
        self._shift_comments(edit)
        self._update_dimension(root)
        self.touch(part)
        self._drop_calc_chain()
        self._invalidate_rows()

    def _shift_sheet_rows(self, root, edit: StructuralEdit, exemplar_row: int | None) -> None:
        sd = self._sheet_data(root)
        rows = sd.findall(q("row"))
        exemplar = None
        for row in rows:
            r = int(row.get("r"))
            if exemplar_row is not None and r == exemplar_row:
                exemplar = row
            nr, deleted = _shift_index(r, edit.at, edit.count)
            if deleted:
                for cel in row.findall(q("c")):
                    if cel.find(q("f")) is not None or cel.find(q("v")) is not None or cel.find(q("is")) is not None:
                        self.log.changed_cells.add((edit.sheet, -r, split_cell(cel.get("r"))[1]))
                sd.remove(row)
                continue
            if nr != r:
                row.set("r", str(nr))
                for cel in row.findall(q("c")):
                    _, c = split_cell(cel.get("r"))
                    cel.set("r", cell_name(nr, c))
                    f = cel.find(q("f"))
                    if f is not None and f.get("t") == "array" and f.get("ref"):
                        pass  # array ranges are translated with formulas below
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
                        if k != "r":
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
                if errs:
                    mcs.remove(mc)
                else:
                    mc.set("ref", new.text())
            for m in new_merges:
                el = etree.SubElement(mcs, q("mergeCell"))
                el.set("ref", m)
            mcs.set("count", str(len(mcs.findall(q("mergeCell")))))
        # conditional formats and data validations (sqref of this sheet)
        for cf in list(root.findall(q("conditionalFormatting"))):
            new, dropped, _ = translate_sqref(cf.get("sqref", ""), sheet, edit)
            if not new:
                root.remove(cf)
                self.log.notes.append(f"{sheet}: conditional format on deleted rows removed")
            else:
                cf.set("sqref", new)
        dvs = root.find(q("dataValidations"))
        if dvs is not None:
            for dv in list(dvs.findall(q("dataValidation"))):
                new, dropped, _ = translate_sqref(dv.get("sqref", ""), sheet, edit)
                if not new:
                    dvs.remove(dv)
                else:
                    dv.set("sqref", new)
            dvs.set("count", str(len(dvs.findall(q("dataValidation")))))
        hls = root.find(q("hyperlinks"))
        if hls is not None:
            for hl in list(hls.findall(q("hyperlink"))):
                new, dropped, _ = translate_sqref(hl.get("ref", ""), sheet, edit)
                if not new:
                    raise UnsupportedOperationError(f"{sheet}: deleting rows would drop hyperlink {hl.get('ref')}")
                hl.set("ref", new)
        for tag in ("autoFilter",):
            el = root.find(q(tag))
            if el is not None and el.get("ref"):
                new, dropped, _ = translate_sqref(el.get("ref"), sheet, edit)
                if new:
                    el.set("ref", new)
        for el in root.iter(q("sortState"), q("sortCondition"), q("ignoredError"), q("selection"),
                            q("protectedRange")):
            for attr in ("ref", "sqref"):
                if el.get(attr):
                    new, _, _ = translate_sqref(el.get(attr), sheet, edit)
                    if new:
                        el.set(attr, new)
            if el.tag == q("selection") and el.get("activeCell"):
                new, _, _ = translate_sqref(el.get("activeCell"), sheet, edit)
                if new:
                    el.set("activeCell", new)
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

    def _translate_formula_text(self, text: str, home: str | None, edit: StructuralEdit, where: str) -> str:
        res = translate_formula_structural(text, home or "\x00", edit)
        if res.unsupported:
            raise UnsupportedOperationError(f"{where}: {'; '.join(res.unsupported)}")
        if res.ref_errors:
            self.log.ref_errors_introduced += res.ref_errors
            self.log.notes.append(f"{where}: {res.ref_errors} reference(s) became #REF!")
        self.log.formulas_extended += res.extended
        return res.text

    def _translate_sheet_formulas(self, sheet: str, edit: StructuralEdit) -> None:
        root = self.sheet_root(sheet)
        touched = False
        for f in root.iter(q("f")):
            cel = f.getparent()
            if f.get("t") == "dataTable":
                if sheet == edit.sheet:
                    raise UnsupportedOperationError(f"{sheet}: what-if data table cannot be remapped")
                continue
            if f.text:
                new = self._translate_formula_text(f.text, sheet, edit, f"{sheet}!{cel.get('r')}")
                if new != f.text:
                    f.text = new
                    touched = True
                    self.log.formulas_changed += 1
                    r, c = split_cell(cel.get("r"))
                    self._formula_cells_changed.add((sheet, r, c))
            if f.get("t") == "array" and f.get("ref") and sheet == edit.sheet:
                ref = parse_ref(f.get("ref"))
                r1, _, r2, _ = ref.bounds()
                if edit.count > 0 and r1 < edit.at <= r2:
                    raise UnsupportedOperationError(f"{sheet}: insertion would split array formula {f.get('ref')}")
                new, errs, _ = translate_ref_structural(ref, sheet, edit)
                if errs:
                    raise UnsupportedOperationError(f"{sheet}: deletion would remove array formula {f.get('ref')}")
                f.set("ref", new.text())
                touched = True
        # conditional-format and validation formulas may point at the edited sheet
        for el in list(root.iter(q("formula"), q("formula1"), q("formula2"))):
            if el.text:
                new = self._translate_formula_text(el.text, sheet, edit, f"{sheet} rule formula")
                if new != el.text:
                    el.text = new
                    touched = True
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

    def _translate_tables(self, edit: StructuralEdit) -> None:
        for part in self.sheet_rel_parts(edit.sheet, _REL_TABLE):
            root = self.tree(part)
            changed = False
            for el in [root] + list(root.iter("{%s}autoFilter" % M)):
                if el.get("ref"):
                    ref = parse_ref(el.get("ref"))
                    r1, _, r2, _ = ref.bounds()
                    new, errs, _ = translate_ref_structural(ref, edit.sheet, edit)
                    if errs:
                        raise UnsupportedOperationError(f"table {root.get('name')}: deletion removes the whole table")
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
            for f in root.iter(f"{{{cns}}}f"):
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
            for anchor in root:
                name = etree.QName(anchor).localname
                if name not in ("twoCellAnchor", "oneCellAnchor"):
                    continue
                if anchor.get("editAs") == "absolute":
                    continue
                for pos, tag in (("from", "from"), ("to", "to")):
                    el = anchor.find(f"{{{xdr}}}{tag}/{{{xdr}}}row")
                    if el is None:
                        continue
                    r = int(el.text) + 1
                    nr, deleted = _shift_index(r, edit.at, edit.count)
                    if deleted:
                        nr = edit.at if pos == "from" else max(edit.at - 1, 1)
                    if nr != r:
                        el.text = str(nr - 1)
                        changed = True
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
        for part in self.sheet_rel_parts(edit.sheet, _REL_VML):
            data = self.pkg.read(part)
            try:
                root = parse_xml(data, part=part)
            except Exception as exc:
                raise UnsupportedOperationError(f"{part}: legacy VML not well-formed; note anchors cannot be remapped") from exc
            self.trees[part] = root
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
        for p in self.pkg.order:
            if p.startswith("xl/pivotCache/pivotCacheDefinition") and p.endswith(".xml"):
                root = self.tree(p)
                for ws in root.iter(f"{{{M}}}worksheetSource"):
                    if ws.get("sheet") == edit.sheet:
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
        dirty = {k for k in seeds if k in graph.formulas} | graph.downstream(seeds)
        if self.log.rows_inserted or self.log.rows_deleted:
            dirty |= set(self._formula_cells_changed)
        stats = {"evaluated": 0, "unverifiable": 0, "dirty": len(dirty), "kept_original_cache": 0,
                 "unverifiable_cells": [], "spill_cells_cleared": 0}
        self.uncomputed = self._recompute(src, graph, dirty, stats)
        stats["dirty"] = stats.pop("_dirty", len(dirty))
        stats["kept_original_cache"] = len(graph.formulas) - stats["dirty"]
        if self.log.parts_modified:
            self._set_full_calc()
        self.log.calc = stats
        return stats

    def _calc_state(self):
        src = PatchedSource(self)
        graph = DependencyGraph()
        for (sheet, r, c), cel in src.formula_elements():
            graph.add(analyse_formula((sheet, r, c), src.graph_text(cel), src.defined_name))
        return src, graph

    def array_anchors(self, src=None) -> dict:
        """(sheet, row, col) of every array formula -> ((r1, c1, r2, c2) of its range, dynamic)."""
        src = src or PatchedSource(self)
        out = {}
        for key, cel in src.formula_elements():
            f = cel.find(q("f"))
            if f.get("t") == "array":
                out[key] = (_ref_bounds(f.get("ref"), key[1], key[2]), cel.get("cm") is not None)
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
        stats["_dirty"] = stats.get("_dirty", 0) + len(dirty)
        ev = Evaluator(src)
        uncomputed = []                      # (sheet, row, col) whose result the built-in engine cannot compute
        for key in sorted(dirty):
            sheet, r, c = key
            cel = src.element(sheet, r, c)
            if cel is None or cel.find(q("f")) is None:
                continue
            try:
                val = ev.value(sheet, r, c)
                _write_cache(cel, val)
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
            _write_cache(cel, val)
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
        n, changed, sheets = 0, set(), set()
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
            _write_cache(anchor, _external(vals[0][0]))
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
                row = self._row(root, rr, create=False)
                cel = self._cell(row, rr, cc, create=False) if row is not None else None
                if cel is not None and cel.find(q("f")) is None:
                    self._clear_result(cel)
            changed |= {(sheet, rr, cc) for rr, cc in (old | new) - {(r, c)}}
            sheets.add(sheet)
            self.touch(self.sheets[sheet]["part"])
            n += 1
        for sheet in sheets:
            self._update_dimension(self.sheet_root(sheet))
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
        stats.pop("_dirty", None)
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


def _xml_safe(s: str) -> str:
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", s)


def _num_text(v) -> str:
    if isinstance(v, bool):
        return "1" if v else "0"
    if isinstance(v, int):
        return str(v)
    if hasattr(v, "is_finite"):           # Decimal
        return format(v.normalize(), "f") if v == v.to_integral_value() else str(v)
    f = float(v)
    if f == int(f) and abs(f) < 1e15:
        return str(int(f))
    return repr(f)


_ERROR_CODES = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!",
                "#CONNECT!", "#BLOCKED!", "#UNKNOWN!", "#FIELD!", "#CALC!"}


def _ref_bounds(ref: str | None, row: int, col: int) -> tuple[int, int, int, int]:
    if not ref:
        return row, col, row, col
    a, _, b = ref.replace("$", "").partition(":")
    r1, c1 = split_cell(a)
    r2, c2 = split_cell(b) if b else (r1, c1)
    return r1, c1, r2, c2


def _col_style(root, col: int) -> str | None:
    cols = root.find(q("cols"))
    for el in (cols if cols is not None else []):
        if int(el.get("min", 0)) <= col <= int(el.get("max", 0)):
            return el.get("style")
    return None


def _external(val):
    """A value from an external engine: error codes arrive as '#N/A'-style text."""
    if isinstance(val, str) and val.startswith("#") and val.upper() in _ERROR_CODES:
        return ExcelError(val.upper())
    return val


def _write_result(cel, val) -> None:
    """A spilled result in a value cell (no formula): text inline, never interpreted as a formula."""
    for child in list(cel):
        if etree.QName(child).localname in ("v", "is"):
            cel.remove(child)
    if "t" in cel.attrib:
        del cel.attrib["t"]
    if val is None or not _storable(val):
        return
    if isinstance(val, bool):
        cel.set("t", "b")
        etree.SubElement(cel, q("v")).text = "1" if val else "0"
    elif isinstance(val, ExcelError):
        cel.set("t", "e")
        etree.SubElement(cel, q("v")).text = val.code
    elif isinstance(val, str):
        cel.set("t", "inlineStr")
        t = etree.SubElement(etree.SubElement(cel, q("is")), q("t"))
        t.text = _xml_safe(val)
        if t.text != t.text.strip() or "\n" in t.text:
            t.set(XML_SPACE, "preserve")
    else:
        etree.SubElement(cel, q("v")).text = _num_text(val)


# error values a cell can store as such; newer ones (#SPILL!, #CALC!, #FIELD!, ...) Excel stores as #VALUE! with
# rich-value metadata, and a file holding them as plain codes is one Excel refuses to open
_STORABLE_ERRORS = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"}


def _storable(val) -> bool:
    return not (isinstance(val, ExcelError) and val.code.upper() not in _STORABLE_ERRORS)


def _write_cache(cel, val) -> None:
    if not _storable(val):               # no stored result: Excel computes it when the file is opened
        for child in cel.findall(q("v")):
            cel.remove(child)
        if "t" in cel.attrib:
            del cel.attrib["t"]
        return
    v = cel.find(q("v"))
    if v is None:
        v = etree.SubElement(cel, q("v"))
    for a in ("t",):
        if a in cel.attrib:
            del cel.attrib[a]
    if isinstance(val, bool):
        cel.set("t", "b")
        v.text = "1" if val else "0"
    elif isinstance(val, ExcelError):
        cel.set("t", "e")
        v.text = val.code
    elif isinstance(val, str):
        cel.set("t", "str")
        v.text = _xml_safe(val)
    elif val is None:
        v.text = "0"
    else:
        v.text = _num_text(val)


class PatchedSource:
    """CellSource over the patcher's in-memory XML (writer-side reader, independent of openpyxl)."""

    def __init__(self, p: Patcher):
        self.p = p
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
            self._index[sheet] = idx
            self._bounds[sheet] = (mr, mc)

    def element(self, sheet, r, c):
        return self._index.get(sheet, {}).get((r, c))

    def formula_elements(self):
        for sheet, idx in self._index.items():
            for (r, c), cel in idx.items():
                if cel.find(q("f")) is not None:
                    yield (sheet, r, c), cel

    @staticmethod
    def formula_text(cel) -> str:
        f = cel.find(q("f"))
        if f.get("t") in ("array", "dataTable") or f.get("cm"):
            return "__IRONXL_ARRAY__()"
        return f.text or ""

    @staticmethod
    def graph_text(cel) -> str:
        """Formula text for dependency analysis: array formulas read their real precedents."""
        f = cel.find(q("f"))
        if f.get("t") == "dataTable":
            return "__IRONXL_ARRAY__()"
        return f.text or ""

    def cell(self, sheet, r, c) -> Cell:
        if (sheet, r, c) in self.pending:
            raise Unverifiable(f"{sheet}!{cell_name(r, c)} holds the result of an array formula being recalculated")
        cel = self.element(sheet, r, c)
        if cel is None:
            return Cell(None, None)
        if cel.find(q("f")) is not None:
            return Cell(None, self.formula_text(cel))
        t = cel.get("t")
        if t == "inlineStr":
            is_ = cel.find(q("is"))
            return Cell("".join(x.text or "" for x in is_.iter(q("t"))) if is_ is not None else "", None)
        v = cel.find(q("v"))
        if v is None or v.text is None:
            return Cell(None, None)
        if t == "s":
            return Cell(self.p.sst[int(v.text)], None)
        if t == "b":
            return Cell(v.text in ("1", "true"), None)
        if t == "e":
            return Cell(ExcelError(v.text), None)
        if t == "str":
            return Cell(v.text, None)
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
