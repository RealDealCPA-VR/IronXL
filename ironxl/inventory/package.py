"""Package-level inventory: every part, its content type, hash, and the workbook features it carries.

Feature detection works from the OOXML package itself (content types, relationships, element
presence), independent of any spreadsheet library, so nothing a library cannot model goes unseen.
"""
from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field

from lxml import etree

from ..adapters.package import NS, SafePackage

# content-type fragment -> feature name
_CT_FEATURES = [
    ("spreadsheetml.worksheet", "worksheets"),
    ("spreadsheetml.chartsheet", "chartsheets"),
    ("spreadsheetml.dialogsheet", "dialogsheets"),
    ("drawingml.chart+xml", "charts"),
    ("drawingml.chartshapes", "chart_user_shapes"),
    ("drawing+xml", "drawings"),
    ("spreadsheetml.table+xml", "tables"),
    ("pivotTable+xml", "pivot_tables"),
    ("pivotCacheDefinition", "pivot_caches"),
    ("pivotCacheRecords", "pivot_cache_records"),
    ("externalLink", "external_links"),
    ("connections+xml", "connections"),
    ("queryTable", "query_tables"),
    ("vbaProject", "vba"),
    ("comments+xml", "comments"),
    ("threadedComments", "threaded_comments"),
    ("vmlDrawing", "vml_drawings"),
    ("slicer", "slicers"),
    ("timeline", "timelines"),
    ("customXml", "custom_xml"),
    ("calcChain", "calc_chain"),
    ("digital-signature", "signatures"),
    ("activeX", "activex"),
    ("ctrlProp", "form_controls"),
    ("sheetMetadata", "cell_metadata"),
    ("model", "data_model"),
    ("persons", "persons"),
]

KNOWN_PART_PREFIXES = (
    "[Content_Types].xml", "_rels/", "docProps/", "xl/workbook", "xl/_rels/", "xl/worksheets/",
    "xl/styles.xml", "xl/sharedStrings.xml", "xl/theme/", "xl/calcChain.xml", "xl/charts/",
    "xl/drawings/", "xl/media/", "xl/tables/", "xl/pivotTables/", "xl/pivotCache/", "xl/externalLinks/",
    "xl/connections.xml", "xl/queryTables/", "xl/vbaProject.bin", "xl/comments", "xl/threadedComments/",
    "xl/persons/", "xl/printerSettings/", "xl/metadata.xml", "xl/slicers/", "xl/slicerCaches/",
    "xl/timelines/", "xl/timelineCaches/", "customXml/", "xl/customXml/", "_xmlsignatures/",
    "xl/chartsheets/", "xl/activeX/", "xl/ctrlProps/", "xl/model/", "xl/richData/", "xl/webextensions/",
    "xl/dialogsheets/", "xl/embeddings/", "xl/volatileDependencies.xml", "xl/vbaProjectSignature.bin",
)


@dataclass
class PackageInventory:
    file_name: str
    sha256: str
    size: int
    parts: list[dict] = field(default_factory=list)
    features: dict[str, int] = field(default_factory=dict)
    feature_parts: dict[str, list[str]] = field(default_factory=dict)
    unknown_parts: list[str] = field(default_factory=list)
    sheets: list[dict] = field(default_factory=list)
    workbook: dict = field(default_factory=dict)
    sheet_features: dict[str, dict[str, int]] = field(default_factory=dict)
    broken_relationships: list[dict] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)


_SHEET_ELEMENTS = {
    "conditionalFormatting": "conditional_formats",
    "dataValidation": "data_validations",
    "hyperlink": "hyperlinks",
    "mergeCell": "merged_cells",
    "sheetProtection": "sheet_protection",
    "protectedRange": "protected_ranges",
    "autoFilter": "auto_filters",
    "printOptions": "print_options",
    "pageSetup": "page_setup",
    "headerFooter": "header_footer",
    "rowBreaks": "row_breaks",
    "colBreaks": "col_breaks",
    "drawing": "drawing_refs",
    "legacyDrawing": "legacy_drawing_refs",
    "tablePart": "table_parts",
    "oleObjects": "ole_objects",
    "controls": "controls",
    "sortState": "sort_states",
    "x14:conditionalFormatting": "x14_conditional_formats",
    "x14:dataValidation": "x14_data_validations",
    "sparklineGroup": "sparklines",
}


def inventory_package(pkg: SafePackage) -> PackageInventory:
    inv = PackageInventory(pkg.name, pkg.sha256, len(pkg.raw))
    feats: Counter = Counter()
    fparts: dict[str, list[str]] = {}
    for p in pkg.parts():
        inv.parts.append({"name": p.name, "size": p.size, "sha256": p.sha256, "content_type": p.content_type})
        ct = p.content_type or ""
        matched = False
        for frag, feat in _CT_FEATURES:
            if frag.lower() in ct.lower():
                feats[feat] += 1
                fparts.setdefault(feat, []).append(p.name)
                matched = True
                break
        if p.name.startswith("xl/media/"):
            feats["media"] += 1
            fparts.setdefault("media", []).append(p.name)
            matched = True
        if p.name.startswith("xl/embeddings/"):
            feats["embedded_objects"] += 1
            fparts.setdefault("embedded_objects", []).append(p.name)
            matched = True
        if p.name.startswith("_xmlsignatures/"):
            feats["signatures"] += 1
            matched = True
        if not matched and not p.name.startswith(KNOWN_PART_PREFIXES):
            inv.unknown_parts.append(p.name)
    # relationships integrity
    for p in pkg.order:
        if p.endswith(".rels"):
            src = _rels_source(p)
            try:
                for r in pkg.rels(src):
                    if r["mode"] != "External" and r["part"] and not pkg.has(r["part"]):
                        inv.broken_relationships.append({"from": src, "id": r["id"], "target": r["target"]})
                    if r["mode"] == "External":
                        feats["external_relationships"] += 1
            except Exception as exc:  # malformed rels is reported, not fatal for inventory
                inv.errors.append(f"{p}: {exc}")
    # workbook-level settings
    wb_part = pkg.workbook_part()
    wb = pkg.xml(wb_part)
    inv.workbook = _workbook_settings(wb)
    feats["defined_names"] = len(inv.workbook.get("defined_names", []))
    if inv.workbook.get("protection"):
        feats["workbook_protection"] = 1
    if inv.workbook.get("file_sharing"):
        feats["file_sharing"] = 1
    # per-sheet features
    for sh in pkg.sheet_parts():
        inv.sheets.append(sh)
        if sh["state"] == "hidden":
            feats["hidden_sheets"] += 1
        elif sh["state"] == "veryHidden":
            feats["very_hidden_sheets"] += 1
        if sh["kind"] != "worksheet" or not sh["part"] or not pkg.has(sh["part"]):
            continue
        sf = _sheet_features(pkg, sh["part"])
        inv.sheet_features[sh["name"]] = sf
        for k, v in sf.items():
            feats[k] += v
    inv.features = dict(sorted(feats.items()))
    inv.feature_parts = fparts
    return inv


def _rels_source(rels_part: str) -> str:
    if rels_part == "_rels/.rels":
        return ""
    d, f = rels_part.rsplit("/_rels/", 1) if "/_rels/" in rels_part else ("", rels_part[len("_rels/"):])
    return (d + "/" if d else "") + f[:-len(".rels")]


def _workbook_settings(wb) -> dict:
    out: dict = {"defined_names": []}
    dn = wb.find("main:definedNames", NS)
    if dn is not None:
        for el in dn:
            out["defined_names"].append({"name": el.get("name"), "text": el.text or "",
                                         "local_sheet_id": el.get("localSheetId"),
                                         "hidden": el.get("hidden") in ("1", "true")})
    calc = wb.find("main:calcPr", NS)
    out["calc"] = dict(calc.attrib) if calc is not None else {}
    pr = wb.find("main:workbookPr", NS)
    out["workbook_pr"] = dict(pr.attrib) if pr is not None else {}
    out["date1904"] = (pr is not None and pr.get("date1904") in ("1", "true"))
    prot = wb.find("main:workbookProtection", NS)
    out["protection"] = dict(prot.attrib) if prot is not None else None
    fs = wb.find("main:fileSharing", NS)
    out["file_sharing"] = dict(fs.attrib) if fs is not None else None
    return out


_MAIN_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_CLEAR_TAGS = frozenset({_MAIN_NS + "c", _MAIN_NS + "row"})
_CELL_TAGS = _CLEAR_TAGS | {_MAIN_NS + "v", _MAIN_NS + "is", _MAIN_NS + "t"}


def _sheet_features(pkg: SafePackage, part: str) -> dict[str, int]:
    """Stream the sheet XML (iterparse) so large sheets do not build a full tree here."""
    import io
    counts: Counter = Counter()
    data = pkg.read(part)
    formula_kinds: Counter = Counter()
    for _ev, el in etree.iterparse(io.BytesIO(data), events=("end",), resolve_entities=False,
                                   no_network=True, huge_tree=False):
        tag = el.tag
        if tag in _CELL_TAGS:              # cell, value, inline string, row: by far the most common, never features
            if tag in _CLEAR_TAGS:
                el.clear(keep_tail=True)
            continue
        q = etree.QName(el)
        name = q.localname
        if name == "f":
            t = el.get("t", "normal")
            formula_kinds[t] += 1
            if el.get("cm") is not None:
                counts["dynamic_array_formulas"] += 1
        elif name == "c":
            el.clear(keep_tail=True)
            continue
        elif name == "row":
            el.clear(keep_tail=True)
            continue
        key = name
        if q.namespace and "x14" in (q.namespace or "") and name in ("conditionalFormatting", "dataValidation"):
            key = "x14:" + name
        feat = _SHEET_ELEMENTS.get(key)
        if feat:
            counts[feat] += 1
    if formula_kinds.get("shared"):
        counts["shared_formulas"] += formula_kinds["shared"]
    if formula_kinds.get("array"):
        counts["array_formulas"] += formula_kinds["array"]
    if formula_kinds.get("dataTable"):
        counts["data_table_formulas"] += formula_kinds["dataTable"]
    return dict(counts)
