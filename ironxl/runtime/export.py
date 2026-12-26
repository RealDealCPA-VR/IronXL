"""Sanitised, portable blueprint export.

A normal ``.ixl`` bundle is data-bearing: it embeds the byte-exact reference workbook and the blueprint
records cell values. ``export_sanitized`` produces a template bundle that carries structure, formulas,
styles and positional objects but no client data:

level ``values``  every numeric constant becomes 0: in cells, and as literals in formulas and defined names
                  (small whole numbers, structural arguments such as ROUND digits, are kept); date constants
                  are blanked, every cached formula result is removed (the workbook is flagged to recalculate
                  on open), chart caches are zeroed, comments, page headers and footers, validation messages
                  and document properties are redacted, the thumbnail is dropped and external hyperlink
                  targets replaced. Labels (account names, headers) stay
                  so the template can still be matched against another client's data.
level ``labels``  additionally replaces every text label, formula string literal, list-validation item and
                  chart category with a keyed pseudonym (random per export, not reversible). Period tokens
                  (FY2025, months) are kept so period semantics survive. Approved aliases are dropped.

The blueprint is re-learned from the sanitised workbook (never copied from the data-bearing one) and the
approved rules re-validated against it. Then an independent leak scan compares every text node of every
exported part, and every value in the blueprint, against the original reference's confidential values. Any
hit refuses the export. Workbooks with features whose data cannot be sanitised here (pivot caches, external
links, VBA, embedded objects, query connections, custom XML) are refused rather than exported partially.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import hmac
import io
import json
import os
import re
import tempfile
import zipfile
from dataclasses import replace
from pathlib import Path

from lxml import etree

from ..adapters.package import SafePackage
from ..errors import UnsupportedOperationError
from ..formulas import tokenizer as T
from ..infer.compile import compile_blueprint
from ..inventory.cells import load_model
from ..ir.bundle import Bundle, load_bundle, save_bundle
from ..ir.schema import Rules, to_jsonable

M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
REFUSED_PARTS = ("xl/pivotCache/", "xl/pivotTables/", "xl/externalLinks/", "xl/vbaProject.bin", "xl/embeddings/",
                 "xl/connections.xml", "xl/queryTables/", "customXml/", "xl/model/", "xl/activeX/")
PERIOD_TOKEN = re.compile(r"^\s*(?:FY|CY|Q[1-4]\s*)?\s*'?(?:19|20)\d{2}\s*$|^\s*(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|"
                          r"nov|dec)[a-z]*\.?\s*(?:'?\d{2,4})?\s*$|^\s*(?:Total|Subtotal)\s*$", re.I)


class ExportRefused(UnsupportedOperationError):
    code = "export_refused"


def _q(ns, tag):
    return f"{{{ns}}}{tag}"


class _Pseudo:
    def __init__(self):
        self.salt = os.urandom(16)
        self.map: dict[str, str] = {}

    def __call__(self, s: str) -> str:
        if s is None or s.strip() == "" or PERIOD_TOKEN.match(s):
            return s
        if s not in self.map:
            self.map[s] = "L" + hmac.new(self.salt, s.encode(), hashlib.sha256).hexdigest()[:10]
        return self.map[s]


# a numeric literal that is a small whole number is a structural argument (ROUND digits, a column index, a
# month): kept, so the template still computes. Every other numeric literal is a value.
def _is_value(f: float) -> bool:
    return not (f.is_integer() and abs(f) < 100)


_ARRAY_ITEM = re.compile(r'"(?:[^"]|"")*"|[^,;{}"]+')


def _literals(text: str) -> list[str]:
    """The numeric literals of a formula, array constants included (formula text the tokenizer cannot read
    yields none)."""
    try:
        toks = T.tokenize(text)
    except T.TokenizeError:
        return []
    out = [t.text for t in toks if t.kind == T.NUMBER]
    for t in toks:
        if t.kind == T.ARRAY:
            out += [m.group(0) for m in _ARRAY_ITEM.finditer(t.text) if _as_float(m.group(0)) is not None]
    return out


def _scrub(text: str, labels: bool, pseudo: _Pseudo) -> str:
    """Formula text with its numeric literals zeroed and, at level ``labels``, its string literals replaced."""
    def num(s):
        f = _as_float(s)
        return "0" if f is not None and _is_value(f) else s

    def lit(s):
        return '"' + pseudo(s[1:-1].replace('""', '"')).replace('"', '""') + '"' if labels else s
    try:
        toks = T.tokenize(text)
    except T.TokenizeError as exc:
        raise ExportRefused(f"cannot read formula {text[:40]!r}, export refused") from exc
    for t in toks:
        if t.kind == T.NUMBER:
            t.text = num(t.text)
        elif t.kind == T.TEXT:
            t.text = lit(t.text)
        elif t.kind == T.ARRAY:
            t.text = _ARRAY_ITEM.sub(lambda m: lit(m.group(0)) if m.group(0).startswith('"') else num(m.group(0)),
                                     t.text)
    return T.render(toks)


_HEADER_FOOTER = ("oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter")


def sanitize_package(raw: bytes, level: str) -> tuple[bytes, _Pseudo]:
    pseudo = _Pseudo()
    zin = zipfile.ZipFile(io.BytesIO(raw))
    names = zin.namelist()
    bad = sorted({n for n in names for p in REFUSED_PARTS if n.startswith(p)})
    if bad:
        raise ExportRefused("cannot sanitise these data-bearing parts, export refused: " + ", ".join(bad[:8]))
    labels = level == "labels"
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            n = info.filename
            if n.startswith("docProps/thumbnail"):       # a picture of the sheet: dropped with its relationship
                continue
            data = zin.read(n)
            if n.endswith((".xml", ".rels", ".vml")):
                try:
                    root = etree.fromstring(data, parser=etree.XMLParser(resolve_entities=False, no_network=True,
                                                                         huge_tree=False))
                except etree.XMLSyntaxError as exc:
                    raise ExportRefused(f"{n}: not well-formed XML") from exc
                changed = _sanitize_part(n, root, labels, pseudo)
                if changed:
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(info, data)
    return out.getvalue(), pseudo


def _sanitize_part(n: str, root, labels: bool, pseudo: _Pseudo) -> bool:
    if n == "xl/sharedStrings.xml":
        if labels:
            for si in root.findall(_q(M, "si")):
                text = "".join(t.text or "" for t in si.iter(_q(M, "t")))
                for ch in list(si):
                    si.remove(ch)
                t = etree.SubElement(si, _q(M, "t"))
                t.text = pseudo(text)
                if t.text != t.text.strip():
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        return labels
    if n.startswith("xl/worksheets/sheet"):
        for c in root.iter(_q(M, "c")):
            f, v, t = c.find(_q(M, "f")), c.find(_q(M, "v")), c.get("t")
            if f is not None:
                if v is not None:
                    c.remove(v)
                if t in ("str", "b", "e", "n", "d"):
                    del c.attrib["t"]
                if f.text:
                    f.text = _scrub(f.text, labels, pseudo)
            elif t in (None, "n") and v is not None:
                v.text = "0"
            elif t == "d":                               # an ISO date constant: blanked
                if v is not None:
                    c.remove(v)
                del c.attrib["t"]
            elif t == "inlineStr" and labels:
                is_ = c.find(_q(M, "is"))
                text = "".join(x.text or "" for x in is_.iter(_q(M, "t"))) if is_ is not None else ""
                for ch in list(is_):
                    is_.remove(ch)
                etree.SubElement(is_, _q(M, "t")).text = pseudo(text)
            elif t == "str" and v is not None and labels:
                v.text = pseudo(v.text or "")
        if labels:
            for dv in root.iter(_q(M, "dataValidation")):
                for tag in ("formula1", "formula2"):
                    el = dv.find(_q(M, tag))
                    if el is not None and el.text and el.text.startswith('"'):
                        items = el.text.strip('"').split(",")
                        el.text = '"' + ",".join(pseudo(i) for i in items) + '"'
        for cf in root.iter(_q(M, "formula")):
            if cf.text:
                cf.text = _scrub(cf.text, labels, pseudo)
        for tag in _HEADER_FOOTER:                       # free text, like comments: redacted at both levels
            for el in root.iter(_q(M, tag)):
                el.text = ""
        for dv in root.iter(_q(M, "dataValidation")):
            for attr in ("promptTitle", "prompt", "errorTitle", "error"):
                if dv.get(attr) is not None:
                    dv.set(attr, "")
        for hl in root.iter(_q(M, "hyperlink")):
            for attr in ("display", "tooltip"):
                if hl.get(attr) is not None:
                    hl.set(attr, "[redacted]")
        return True
    if n.startswith("xl/tables/"):
        if labels:
            for col in root.iter(_q(M, "tableColumn")):
                col.set("name", pseudo(col.get("name") or ""))
        for el in root.iter(_q(M, "calculatedColumnFormula")):
            if el.text:
                el.text = _scrub(el.text, labels, pseudo)
        return True
    if n.startswith("xl/charts/chart"):
        for cache in root.iter(_q(C, "numCache")):
            for v in cache.iter(_q(C, "v")):
                v.text = "0"
        for cache in root.iter(_q(C, "strCache")):
            for v in cache.iter(_q(C, "v")):
                v.text = pseudo(v.text or "") if labels else v.text
        for tx in root.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t"):
            if labels:
                tx.text = pseudo(tx.text or "")
        return True
    if n.startswith(("xl/comments", "xl/threadedComments/", "xl/persons/")):
        for el in root.iter():
            if isinstance(el.tag, str) and el.tag.rsplit("}", 1)[-1] in ("t", "text") and el.text:
                el.text = "[redacted]"
            for attr in ("displayName", "userId", "author"):
                if el.get(attr) is not None:
                    el.set(attr, "redacted")
        for el in root.iter(_q(M, "author")):
            el.text = "redacted"
        return True
    if n.startswith("xl/drawings/vmlDrawing") or n.endswith(".vml"):
        for el in root.iter():
            if el.text and el.text.strip() and isinstance(el.tag, str) and "textbox" not in el.tag.lower():
                if el.tag.rsplit("}", 1)[-1] in ("div", "font", "span", "p"):
                    el.text = "[redacted]"
        return True
    if n.endswith(".rels"):
        hit = False
        for rel in list(root):
            if (rel.get("Type") or "").endswith("/thumbnail"):
                root.remove(rel)
                hit = True
            elif rel.get("TargetMode") == "External":
                rel.set("Target", "https://redacted.invalid/")
                hit = True
        return hit
    if n == "[Content_Types].xml":
        for el in list(root):
            if (el.get("PartName") or "").startswith("/docProps/thumbnail"):
                root.remove(el)
        return True
    if n == "docProps/custom.xml":                   # every custom property value, whatever its type
        for el in root.iter("{http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes}*"):
            if len(el) == 0:
                local = el.tag.rsplit("}", 1)[-1]
                el.text = {"bool": "false", "filetime": "1900-01-01T00:00:00Z", "date": "1900-01-01T00:00:00Z",
                           "lpstr": "", "lpwstr": "", "bstr": "", "clsid": el.text}.get(local, "0")
        return True
    if n == "docProps/core.xml" or n == "docProps/app.xml":
        for el in root.iter():
            if not isinstance(el.tag, str) or el.text is None or len(el):
                continue
            local = el.tag.rsplit("}", 1)[-1]
            if local in ("creator", "lastModifiedBy", "title", "subject", "keywords", "description", "category",
                         "Company", "Manager", "HyperlinkBase", "lpwstr", "lpstr", "contentStatus", "identifier"):
                if n != "docProps/app.xml" or local in ("Company", "Manager", "HyperlinkBase"):
                    el.text = ""
        return True
    if n == "xl/workbook.xml":
        for dn in root.iter(_q(M, "definedName")):
            if dn.text:                                  # Rate = 0.0725, {0.0725} or 48000+2500 are values
                dn.text = _scrub(dn.text, labels, pseudo)
            if dn.get("comment") is not None:
                dn.set("comment", "")
        calc = root.find(_q(M, "calcPr"))
        if calc is None:
            calc = etree.SubElement(root, _q(M, "calcPr"))
        calc.set("fullCalcOnLoad", "1")
        return True
    return False


# --- leak scan ---------------------------------------------------------------------------------------
def _confidential(raw: bytes, level: str) -> tuple[set[float], set[str], list[str]]:
    model = load_model(SafePackage(raw, name="reference.xlsx"))
    nums, texts = set(), set()
    structural = {s.name for s in model.sheets} | {k for (k, _s) in model.names} | \
        {t["name"] for s in model.sheets for t in s.tables}
    formulas = list(model.names.values()) + [ci.formula for sd in model.sheets for ci in sd.cells.values()
                                             if ci.kind == "f" and ci.formula]
    nums |= {f for text in formulas for f in map(_as_float, _literals(text)) if _is_value(f)}
    with zipfile.ZipFile(io.BytesIO(raw)) as z:                  # header and footer text
        for part in z.namelist():
            if part.startswith("xl/worksheets/sheet") and part.endswith(".xml"):
                root = etree.fromstring(z.read(part), etree.XMLParser(resolve_entities=False, no_network=True))
                texts |= {el.text for tag in _HEADER_FOOTER for el in root.iter(_q(M, tag))
                          if el.text and len(el.text.strip()) >= 4}
    for sd in model.sheets:
        for ci in sd.cells.values():
            v = ci.cached if ci.kind == "f" else ci.value
            if isinstance(v, bool):
                continue
            if isinstance(v, dt.date):                   # ISO dates (t="d") are written as text
                texts.add(v.isoformat()[:10])
            elif isinstance(v, (int, float)) and abs(float(v)) not in (0.0, 1.0):
                nums.add(float(v))
            elif level == "labels" and isinstance(v, str) and len(v.strip()) >= 4 \
                    and not PERIOD_TOKEN.match(v) and v not in structural:
                texts.add(v.strip())
    return nums, texts, sorted(structural, key=len, reverse=True)


# numbers are looked for only where values live (cell values, strings, formulas, chart caches): counts,
# widths, style ids and drawing anchors are structural and would otherwise collide with small values
_FORMULA_TAGS = {"f", "formula", "formula1", "formula2", "calculatedColumnFormula", "definedName"}
_VALUE_TAGS = {"v", "t", "text"} | _FORMULA_TAGS


_STRUCT: list[str] = []


def _strip_struct(s: str) -> str:
    if not _STRUCT:
        return s
    global _STRUCT_RE
    if _STRUCT_RE is None or _STRUCT_RE[0] is not _STRUCT:
        _STRUCT_RE = (_STRUCT, re.compile("|".join(re.escape(n) for n in _STRUCT if n), re.I))
    return _STRUCT_RE[1].sub("\x00", s)


_STRUCT_RE = None


def _as_float(s: str):
    try:
        return float(s.strip())
    except (ValueError, AttributeError):
        return None


def leak_scan(bundle_bytes: bytes, nums: set[float], texts: set[str], structural=()) -> list[str]:
    """Structural identifiers (sheet, name and table names) are kept by design and are removed from each
    string before looking for labels inside it."""
    global _STRUCT
    _STRUCT = list(structural)
    hits = []
    with zipfile.ZipFile(io.BytesIO(bundle_bytes)) as zb:
        for name in zb.namelist():
            data = zb.read(name)
            if name.startswith("reference/"):
                with zipfile.ZipFile(io.BytesIO(data)) as zr:
                    for part in zr.namelist():
                        if part.endswith((".xml", ".rels", ".vml")):
                            hits += _scan_xml(f"{name}:{part}", zr.read(part), nums, texts)
                        elif texts or nums:
                            hits += [f"{name}:{part}: binary part"] if not part.endswith(
                                (".png", ".jpeg", ".jpg", ".gif", ".emf", ".wmf")) else []
            elif name.endswith(".json"):
                hits += _scan_json(name, json.loads(data), nums, texts)
    return hits


def _scan_xml(where, data, nums, texts):
    hits = []
    root = etree.fromstring(data, parser=etree.XMLParser(resolve_entities=False, no_network=True))
    for el in root.iter():
        local = el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""
        if el.text and local in _VALUE_TAGS:
            f = _as_float(el.text)
            if f is not None and f in nums:
                hits.append(f"{where}: number {el.text.strip()}")
            elif local in _FORMULA_TAGS:                 # literals inside formula text
                hits += [f"{where}: number {x}" for x in _literals(el.text) if _as_float(x) in nums
                         and _is_value(_as_float(x))]
        for s in [el.text] + list(el.attrib.values()):
            if not s:
                continue
            s = _strip_struct(s)
            for t in texts:
                if t in s:
                    hits.append(f"{where}: text {t[:20]!r}")
    return hits


def _scan_json(where, obj, nums, texts, path=""):
    hits = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            hits += _scan_json(where, v, nums, texts, f"{path}.{k}")
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            hits += _scan_json(where, v, nums, texts, f"{path}[{i}]")
    elif isinstance(obj, str):
        f = _as_float(obj)
        if f is not None and f in nums:
            hits.append(f"{where}{path}: number {obj}")
        obj = _strip_struct(obj)
        for t in texts:
            if t in obj:
                hits.append(f"{where}{path}: text {t[:20]!r}")
    elif isinstance(obj, (int, float)) and not isinstance(obj, bool) and float(obj) in nums \
            and path.rsplit(".", 1)[-1] in ("value", "cached", "tolerance"):
        hits.append(f"{where}{path}: number {obj}")
    return hits


def _remap_rules(old_bp, new_bp, rules: Rules, pseudo) -> Rules:
    """Region ids embed title text, so they can change when labels are pseudonymised: carry each approved
    rule over to the region at the same position. A rule whose region has no positional twin refuses."""
    pos = {(r.sheet, r.first_row, r.key_col): r.id for r in new_bp.regions}
    idmap = {}
    for r in old_bp.regions:
        nid = pos.get((r.sheet, r.first_row, r.key_col))
        if nid:
            idmap[r.id] = nid

    def rid(k):
        if k == "*":
            return k
        if k not in idmap:
            raise ExportRefused(f"approved rule for region {k} has no counterpart in the sanitised template")
        return idmap[k]

    def hist_key(k):
        reg, _, fld = k.partition(":")
        return f"{rid(reg)}:{fld}" if fld else k
    p = pseudo or (lambda x: x)
    return replace(
        rules,
        aliases={rid(k): v for k, v in rules.aliases.items()} if not pseudo else {},
        field_bindings={rid(k): v for k, v in rules.field_bindings.items()},
        table_bindings={rid(k): v for k, v in rules.table_bindings.items()},
        region_policies={rid(k): v for k, v in rules.region_policies.items()},
        historical={hist_key(k): v for k, v in rules.historical.items()},
        key_fields={rid(k): v for k, v in rules.key_fields.items()},
        ignore_keys=[p(k) for k in rules.ignore_keys],
        ignore_columns={k: [p(c) for c in v] for k, v in rules.ignore_columns.items()} if pseudo
        else rules.ignore_columns,
    )


def export_sanitized(blueprint_path: str | Path, out: str | Path, *, level: str = "values") -> dict:
    if level not in ("values", "labels"):
        raise ExportRefused("level must be 'values' or 'labels'")
    src = load_bundle(blueprint_path)
    clean, pseudo = sanitize_package(src.reference, level)
    rules = src.blueprint.rules
    with tempfile.TemporaryDirectory(prefix="ironxl-export-") as tmp:
        tp = Path(tmp) / "template.xlsx"
        tp.write_bytes(clean)
        bp, raw = compile_blueprint(tp, policy=src.blueprint.policy)
    from .api import _merge_rules, validate_rules
    rules = _remap_rules(src.blueprint, bp, rules, pseudo if level == "labels" else None)
    try:
        validate_rules(bp, rules)
    except Exception as exc:
        raise ExportRefused(f"approved rules do not apply to the sanitised template: {exc}") from exc
    bp.rules = _merge_rules(bp.rules, rules)
    bp.exportable = True
    bp.sensitivity = f"sanitized:{level}"
    bundle = Bundle(bp, raw, "template.xlsx")
    with tempfile.TemporaryDirectory(prefix="ironxl-export-") as tmp:
        staged = Path(tmp) / "out.ixl"
        save_bundle(bundle, staged)
        data = staged.read_bytes()
    nums, texts, structural = _confidential(src.reference, level)
    hits = leak_scan(data, nums, texts, structural)
    if hits:
        raise ExportRefused(f"leak scan found {len(hits)} confidential values; export refused",
                            details={"hits": hits[:50]})
    out = Path(out)
    from ..ir.bundle import atomic_write
    atomic_write(out, data)
    return {"output": str(out), "level": level, "blueprint_id": bp.blueprint_id,
            "source_blueprint_id": src.blueprint.blueprint_id, "checked_numbers": len(nums),
            "checked_texts": len(texts), "leaks": 0, "pseudonyms": len(pseudo.map),
            "regions": len(bp.regions), "rules": to_jsonable(bp.rules)}


__all__ = ["export_sanitized", "sanitize_package", "leak_scan", "ExportRefused", "Rules"]
