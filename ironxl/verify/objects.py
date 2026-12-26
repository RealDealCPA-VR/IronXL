"""Package-level verification, default-deny: every part of the output equals the reference after the plan.

Each part is read with the stdlib XML parser (not the writer's lxml path). The expected part is the reference
part with exactly the changes the plan's row edits imply, made by the independent translator
(``verify.shadow``); expected and output are then compared in canonical form (C14N), so any other change - a
property, a relationship, a content type, a chart setting - is a difference. What a part may change is decided
by its content type:

* worksheets: cells (``sheetData``) are compared by the cell checks; merges, conditional formats, validations
  and hyperlinks are compared as items (the writer adds and drops them); other cell addresses are translated;
* workbook: defined names are compared as items, calcPr by the feature check;
* tables, charts (any ``f``, positionally; a cache absent or as in the reference), comments, drawing and note anchors: translated;
* [Content_Types].xml and relationships: only the planned calcChain removal; everything else: identical.
"""
from __future__ import annotations

import io
import posixpath
import xml.etree.ElementTree as ET
from collections import Counter

from ..formulas.references import split_cell
from .shadow import Edit, ShadowUnsupported, _shift, translate_copy, translate_sqref, translate_structural

M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
XM = "{http://schemas.microsoft.com/office/excel/2006/main}"
_KINDS = ((".worksheet+xml", "worksheet"), (".main+xml", "workbook"), (".table+xml", "table"),
          (".chart+xml", "chart"), (".drawing+xml", "drawing"), ("spreadsheetml.comments+xml", "comments"),
          ("vmlDrawing", "vml"), ("relationships+xml", "rels"))
_ITEMS = {f"{{{M}}}{n}" for n in ("sheetData", "dimension", "mergeCells", "conditionalFormatting", "dataValidations",
                                  "hyperlinks", "definedNames", "calcPr")}       # top level only: extLst stays
_ADDRESSED = {"autoFilter", "sortState", "sortCondition", "ignoredError", "selection", "protectedRange"}
_CACHES = {"numCache", "strCache", "multiLvlStrCache", "dlblRangeCache"}


def _ln(el) -> str:
    return el.tag.rsplit("}", 1)[-1]


def _attrs(el, *skip) -> tuple:
    return tuple(sorted((k, v) for k, v in el.attrib.items() if k not in skip))


def _canon(el) -> str:
    return ET.canonicalize(ET.tostring(el, encoding="unicode"))


def compare(ref_pkg, out_pkg, edits: list[Edit], removed: set, adjust=lambda items: items):
    """(differences, unsupported, parts compared). ``removed``: parts the plan may remove; ``adjust`` completes
    the expected items (rows the plan inserts)."""
    owner = _owners(ref_pkg)
    problems, unsupported, ref_items, out_items, n = [], [], [], [], 0
    removed = {p for p in removed if ref_pkg.has(p) and not out_pkg.has(p)}
    for part in ref_pkg.order:
        if not out_pkg.has(part):
            continue                                # missing parts: package parity
        a, b = ref_pkg.read(part), out_pkg.read(part)
        ct = "types" if part == "[Content_Types].xml" else ref_pkg.content_type(part) or ""
        kind = next((k for suffix, k in _KINDS if ct.endswith(suffix)), ct)
        if a == b and (not edits or kind not in dict(_KINDS).values()):
            continue
        n += 1
        try:
            (ra, rows_a), (rb, rows_b) = (_parse(x, kind == "worksheet") for x in (a, b))
            sheet = owner.get(part, "\x00")
            ref_items += [(k, sheet, *rest) for k, *rest in rows_a]
            out_items += [(k, sheet, *rest) for k, *rest in rows_b]
        except ET.ParseError:
            if a != b:
                problems.append(f"{part}: changed")
            continue
        try:
            _expect(kind, ra, rb, owner.get(part, "\x00"), edits, removed, part, ref_items, out_items)
        except ShadowUnsupported as exc:
            unsupported.append(f"{part}: {exc}")
            continue
        ca, cb = _canon(ra), _canon(rb)
        if ca != cb:
            i = next(i for i, (x, y) in enumerate(zip(ca + "\0", cb + "\0")) if x != y)
            problems.append(f"{part} differs from the reference beyond the planned edits: expected "
                            f"...{ca[max(i - 60, 0):i + 60]!r}, found ...{cb[max(i - 60, 0):i + 60]!r}")
    expected, uns = predict(ref_items, edits)
    return problems + diff(adjust(expected), out_items), unsupported + uns, n


def _owners(pkg) -> dict[str, str]:
    """part -> the sheet it belongs to: each sheet's own part and the parts it relates to (tables, drawings...)."""
    owner = {}
    for sh in pkg.sheet_parts():
        if sh.get("part"):
            owner[sh["part"]] = sh["name"]
            owner.update((r["part"], sh["name"]) for r in pkg.rels(sh["part"]) if r["part"])
    return owner


def range_readers(pkg) -> dict[tuple, tuple[str | None, str]]:
    """Every range a part other than a cell or a defined name reads, keyed by where it is (so the reference's and
    the output's line up): conditional-format and validation ranges and formulas, table refs, chart series.
    Value: (home sheet or None, text as a formula body; a sqref's ranges joined by ',')."""
    owner, out = _owners(pkg), {}
    for part in pkg.order:
        ct = pkg.content_type(part) or ""
        kind = next((k for suffix, k in _KINDS if ct.endswith(suffix)), None)
        if kind not in ("worksheet", "table", "chart"):
            continue
        data = pkg.read(part)
        if kind == "worksheet" and not any(t in data for t in (b"conditionalFormatting", b"dataValidation", b"sqref>")):
            continue                     # no rule to read: the (possibly huge) cell data need not be parsed
        try:
            root = _parse(data, kind == "worksheet")[0]
        except ET.ParseError:
            continue
        home = owner.get(part)
        if kind == "worksheet":
            for i, cf in enumerate(root.findall(f"{{{M}}}conditionalFormatting")):
                out["cf", part, i] = home, ",".join((cf.get("sqref") or "").split())
                for j, f in enumerate(cf.iter(f"{{{M}}}formula")):
                    out["cf", part, i, j] = home, f.text or ""
            for i, dv in enumerate(root.iter(f"{{{M}}}dataValidation")):
                out["dv", part, i] = home, ",".join((dv.get("sqref") or "").split())
                for tag in ("formula1", "formula2"):
                    f = dv.find(f"{{{M}}}{tag}")
                    if f is not None:
                        out["dv", part, i, tag] = home, f.text or ""
            for i, el in enumerate(el for el in root.iter() if el.tag in (XM + "f", XM + "sqref")):
                out["x14", part, i] = home, ",".join((el.text or "").split()) if el.tag == XM + "sqref" else el.text or ""
        elif kind == "table":
            out["table", part] = home, root.get("ref") or ""
        else:
            for i, el in enumerate(el for el in root.iter() if _ln(el) == "f"):
                out["chart", part, i] = None, el.text or ""
    return out


def _expect(kind, ra, rb, sheet, edits, removed, part, ref_items, out_items) -> None:
    """Turn ``ra`` (the reference part) into the expected part, in place; take out of both what is compared
    as items."""
    mine = [e for e in edits if e.sheet == sheet]
    if kind == "types":
        _drop_where(ra, lambda el: el.get("PartName", "").lstrip("/") in removed)
    elif kind == "rels":
        base = posixpath.dirname(posixpath.dirname(part))
        _drop_where(ra, lambda el: posixpath.normpath(posixpath.join(base, el.get("Target", ""))).lstrip("/") in removed)
    elif kind == "workbook":
        for root, items in ((ra, ref_items), (rb, out_items)):
            names = [s.get("name") for s in root.iter(f"{{{M}}}sheet")]
            for dn in root.iter(f"{{{M}}}definedName"):
                i = dn.get("localSheetId")
                scope = names[int(i)] if i is not None and int(i) < len(names) else None
                items.append(("defined_name", scope, dn.get("name"), dn.text or "", _attrs(dn, "name", "localSheetId")))
            _drop_where(root, lambda el: el.tag in _ITEMS)
    elif kind == "worksheet":
        for root, items in ((ra, ref_items), (rb, out_items)):
            items += _sheet_items(root, sheet)
            _drop_where(root, lambda el: el.tag in _ITEMS)
        parent = {ch: p for p in ra.iter() for ch in p}
        for el in list(ra.iter()):
            if el.tag in (XM + "f", XM + "sqref") and el.text and edits and el.text != (
                    translate_structural if el.tag == XM + "f" else translate_sqref)(el.text, sheet, edits):
                raise ShadowUnsupported(f"extension rule {el.text!r} would move under the row edits")
            for attr in ("ref", "sqref", "activeCell") if _ln(el) in _ADDRESSED else ():
                new = el.get(attr) and translate_sqref(el.get(attr), sheet, edits)
                if new:
                    el.set(attr, new)
                elif el.get(attr) and _ln(el) in ("selection", "ignoredError") and el in parent:
                    parent.pop(el).remove(el)                # the writer drops these with their cells
        _drop_where(ra, lambda el: el.tag == f"{{{M}}}ignoredErrors" and not len(el))
        rb_ = ra.find(f"{{{M}}}rowBreaks")
        if rb_ is not None and mine:
            for brk in list(rb_):
                r = int(brk.get("id"))
                for e in mine:
                    r = r if r is None else _shift(r, e)
                if r is None:
                    rb_.remove(brk)
                else:
                    brk.set("id", str(r))
            rb_.set("count", str(len(rb_)))
            rb_.set("manualBreakCount", str(sum(b.get("man") in ("1", "true") for b in rb_)))
    elif kind == "table":                  # one edit at a time; a calculated column is as on the first data row
        hdr = ra.get("headerRowCount") != "0"
        for e in edits:
            d1 = split_cell(ra.get("ref").split(":")[0])[0] + hdr
            for el in ra.iter():
                if el.get("ref"):
                    el.set("ref", translate_sqref(el.get("ref"), sheet, [e]))
            nd1 = split_cell(ra.get("ref").split(":")[0])[0] + hdr
            for el in ra.iter():
                if _ln(el) in ("calculatedColumnFormula", "totalsRowFormula") and el.text:
                    calc = _ln(el) == "calculatedColumnFormula"
                    el.text = _rebased(el.text, sheet, e, d1 if calc else 0, nd1 if calc else 0)
    elif kind == "chart":
        def holders(root):
            return [el for el in root.iter() if any(_ln(ch) == "f" for ch in el)]
        for ha, hb in zip(holders(ra), holders(rb)):     # the writer may drop a cache, never write or change one
            if not any(_ln(ch) in _CACHES for ch in hb):
                _drop_where(ha, lambda ch: _ln(ch) in _CACHES)
        for el in ra.iter():
            if _ln(el) == "f" and el.text:
                el.text = translate_structural(el.text, "\x00", edits)
    elif kind == "comments":
        for cm in ra.iter(f"{{{M}}}comment"):
            new = translate_sqref(cm.get("ref"), sheet, edits)
            if not new:
                raise ShadowUnsupported(f"note at {cm.get('ref')} in deleted rows")
            cm.set("ref", new)
    elif kind == "drawing":
        for e in mine:
            for anchor in ra.iter():                   # also inside mc:AlternateContent
                if _ln(anchor) in ("twoCellAnchor", "oneCellAnchor") and anchor.get("editAs") != "absolute":
                    _shift_anchor(anchor, e)
    elif kind == "vml":
        for e in mine:
            _shift_notes(ra, e)


def _drop_where(root, cond) -> None:
    for el in [el for el in root if cond(el)]:
        root.remove(el)


def _shift_anchor(anchor, e: Edit) -> None:
    """The writer's rule: an end in deleted rows moves to the deletion (from: its first row, to: the row above);
    an anchor wholly in them is refused."""
    gone = 0
    for i, pos in enumerate(("from", "to")):
        el = anchor.find(f"{{{XDR}}}{pos}/{{{XDR}}}row")
        if el is not None:
            r = _shift(int(el.text) + 1, e)
            if r is None:
                gone += 1
                if gone == 2:
                    raise ShadowUnsupported("drawing anchored wholly in deleted rows")
                r = e.at if i == 0 else max(e.at - 1, 1)
            el.text = str(r - 1)


def _shift_notes(root, e: Edit) -> None:
    """Legacy note shapes: x:Row, and rows 2 and 6 of each 8-number x:Anchor (rewritten as the writer does)."""
    for el in root.iter():
        nums = [x.strip() for x in (el.text or "").split(",")]
        if _ln(el) == "Row" and nums[0].isdigit():
            r = _shift(int(nums[0]) + 1, e)
            if r is not None and r != int(nums[0]) + 1:
                el.text = str(r - 1)
        elif _ln(el) == "Anchor" and len(nums) == 8 and all(n.lstrip("-").isdigit() for n in nums):
            for i in (2, 6):
                r = _shift(int(nums[i]) + 1, e)
                nums[i] = str((e.at if r is None else r) - 1)
            el.text = ", ".join(nums)


def _sheet_items(root, name: str) -> list[tuple]:
    out = []
    for mc in root.iter(f"{{{M}}}mergeCell"):
        out.append(("merge", name, mc.get("ref")))
    for hl in root.iter(f"{{{M}}}hyperlink"):
        out.append(("hyperlink", name, hl.get("ref"), _attrs(hl, "ref")))
    for dvs in root.findall(f"{{{M}}}dataValidations"):
        for dv in dvs:
            f1, f2 = dv.find(f"{{{M}}}formula1"), dv.find(f"{{{M}}}formula2")
            out.append(("data_validation", name, dv.get("sqref"), None if f1 is None else f1.text,
                        None if f2 is None else f2.text, _attrs(dv, "sqref") + _attrs(dvs, "count")))
    for cf in root.findall(f"{{{M}}}conditionalFormatting"):
        rules = tuple((_attrs(rule), tuple(f.text or "" for f in rule.findall(f"{{{M}}}formula")),
                       tuple((_ln(el), _attrs(el)) for el in rule.iter()
                             if el is not rule and el.tag != f"{{{M}}}formula"))
                      for rule in cf.iter(f"{{{M}}}cfRule"))
        out.append(("conditional_format", name, cf.get("sqref"), rules, _attrs(cf, "sqref")))
    return out


def _parse(data: bytes, worksheet: bool) -> tuple:
    """(tree, row items). A worksheet's rows are read as items while it is parsed and left out of the tree, which
    would otherwise hold every cell of both workbooks at once (peak memory); the cell checks compare the cells."""
    if not worksheet:
        return ET.fromstring(data), []
    root = rows = None
    out, r, depth = [], 0, 0
    for ev, el in ET.iterparse(io.BytesIO(data), events=("start", "end")):     # (the tree runs ahead of events)
        depth += 1 if ev == "start" else -1
        if ev == "start":
            root = el if root is None else root
            rows = el if el.tag == f"{{{M}}}sheetData" and depth == 2 else rows
            continue
        if el.tag != f"{{{M}}}row" or rows is None or depth != 2:
            continue
        r, col = int(el.get("r") or r + 1), 0                 # r may be omitted: the next row / cell
        if _attrs(el, "r", "spans"):
            out.append(("row", r, _attrs(el, "r", "spans")))
        for c in el:                          # an inline string that is more than plain text (runs, phonetics)
            col, is_ = split_cell(c.get("r"))[1] if c.get("r") else col + 1, c.find(f"{{{M}}}is")
            if is_ is not None and (len(is_) != 1 or is_[0].tag != f"{{{M}}}t"):
                out.append(("runs", r, col, _canon(is_)))
            if _attrs(c, "r", "s", "t"):        # s and t: compared as the cell's style and value type
                out.append(("cell", r, col, _attrs(c, "r", "s", "t")))
        rows.remove(el)
    return root, out


def _exact(text: str, sheet: str, edits: list[Edit]) -> str:
    new = translate_structural(text, sheet, edits)
    if new.count("#REF!") > text.count("#REF!"):
        raise ShadowUnsupported(f"{text} cannot be remapped")
    return new


def _rebased(text: str, sheet: str, e: Edit, base: int, new_base: int) -> str:
    """The writer's rule for a formula written as on row ``base`` (0: position-free) that goes on ``new_base``:
    the first row from ``base`` that survives the edit is translated where it is, then moved to ``new_base``."""
    moved = base and sheet == e.sheet
    k0 = e.at - e.count if moved and _shift(base, e) is None else base
    return translate_copy(_exact(translate_copy(text, k0 - base), sheet, [e]),
                          new_base - (_shift(k0, e) if moved else k0))


def _move_rule(sheet: str, sq: str, texts: list, edits: list[Edit]) -> tuple[str, list]:
    """A validation or format rule, one edit at a time: its range is translated (no range left: the rule goes)
    and each formula, written as at the range's first cell, is rebased."""
    for e in edits:
        new = translate_sqref(sq, sheet, [e])
        if not new:
            return "", texts
        (base, c0), (nb, c1) = (split_cell(x.split()[0].split(":")[0]) for x in (sq, new))
        if any(texts) and (c0 != c1 or not translate_sqref(sq.split()[0], sheet, [e])):
            raise ShadowUnsupported(f"the first range of {sq} goes: its formulas cannot be rebased by row alone")
        texts, sq = [t and _rebased(t, sheet, e, base, nb) for t in texts], new
    return sq, texts


def predict(items: list[tuple], edits: list[Edit]) -> tuple[list[tuple], list[str]]:
    """Expected output items from reference items under the plan's row edits."""
    if not edits:
        return list(items), []
    out, unsupported = [], []
    for it in items:
        kind = it[0]
        try:
            if kind == "defined_name":
                out.append((kind, it[1], it[2], translate_structural(it[3], it[1] or "\x00", edits), it[4]))
            elif kind == "merge":     # on an edited sheet, a merge shrunk to one cell goes, as with the writer
                ref = translate_sqref(it[2], it[1], edits)
                if len(set(ref.split(":"))) == 2 or ref and all(e.sheet != it[1] for e in edits):
                    out.append((kind, it[1], ref))
            elif kind == "hyperlink":
                out.append((kind, it[1], translate_sqref(it[2], it[1], edits), tuple(
                    (k, _exact(v, it[1], edits) if k == "location" else v) for k, v in it[3])))
            elif kind == "data_validation":
                sq, (f1, f2) = _move_rule(it[1], it[2], [it[3], it[4]], edits)
                if sq:
                    out.append((kind, it[1], sq, f1, f2, it[5]))
            elif kind == "conditional_format":
                if any(t == "cfvo" and k == "val" and v and translate_structural(v, it[1], edits) != v
                       for _a, _fs, ch in it[3] for t, at in ch for k, v in at):
                    raise ShadowUnsupported("a format threshold would move: the writer leaves it")
                sq, fl = _move_rule(it[1], it[2], [f for _a, fs, _c in it[3] for f in fs], edits)
                if sq:
                    fl = iter(fl)
                    out.append((kind, it[1], sq, tuple((a, tuple(next(fl) for _ in fs), ch) for a, fs, ch in it[3]),
                                *it[4:]))
            else:                                      # row, runs: a deleted row takes them with it
                r = it[2]
                for e in edits:
                    r = _shift(r, e) if r is not None and e.sheet == it[1] else r
                if r is not None:
                    out.append(it[:2] + (r,) + it[3:])
        except ShadowUnsupported as exc:
            unsupported.append(f"{kind} {it[1:]}: {exc}")
            out.append(it)
    return out, unsupported


def diff(expected: list[tuple], actual: list[tuple]) -> list[str]:
    e, a = Counter(expected), Counter(actual)
    problems = []
    for it in sorted((e - a).elements(), key=repr):
        problems.append(f"expected {it[0]} {repr(it[1:])[:300]} is missing or different")
    for it in sorted((a - e).elements(), key=repr):
        problems.append(f"unexpected {it[0]} {repr(it[1:])[:300]}")
    return problems


__all__ = ["compare", "predict", "diff"]
