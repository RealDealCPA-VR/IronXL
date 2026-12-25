"""Object-level verification: every positional reference outside cells is compared exactly.

Counting charts or validations proves nothing about where they point. This module reads, with the stdlib
XML parser (not the writer's lxml path), every positional object reference in the reference and output
packages - defined names, table and autofilter ranges, chart series formulas, data-validation and
conditional-format ranges and formulas, merged ranges, hyperlinks and comment anchors - predicts the output
from the reference with the independent translator (``verify.shadow``), and diffs them.
"""
from __future__ import annotations

import posixpath
import xml.etree.ElementTree as ET
from collections import Counter

from .shadow import Edit, ShadowUnsupported, translate_sqref, translate_structural

M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
R_TABLE = "/table"
R_DRAWING = "/drawing"
R_CHART = "/chart"
R_COMMENTS = "/comments"


def _x(pkg, part):
    return ET.fromstring(pkg.read(part))


def collect(pkg) -> list[tuple]:
    """All positional object references in a package as hashable tuples (kind, sheet, ..., text)."""
    out: list[tuple] = []
    wb_part = pkg.workbook_part()
    wb = _x(pkg, wb_part)
    sheets = [(sh["name"], sh["part"]) for sh in pkg.sheet_parts() if sh.get("part") and sh.get("kind") == "worksheet"]
    names_by_idx = [sh["name"] for sh in pkg.sheet_parts()]
    for dn in wb.iter(f"{{{M}}}definedName"):
        lsid = dn.get("localSheetId")
        scope = names_by_idx[int(lsid)] if lsid is not None and int(lsid) < len(names_by_idx) else None
        out.append(("defined_name", scope, dn.get("name"), dn.text or ""))
    for name, part in sheets:
        root = _x(pkg, part)
        for mc in root.iter(f"{{{M}}}mergeCell"):
            out.append(("merge", name, mc.get("ref")))
        for hl in root.iter(f"{{{M}}}hyperlink"):
            out.append(("hyperlink", name, hl.get("ref")))
        for af in root.findall(f"{{{M}}}autoFilter"):
            out.append(("autofilter", name, af.get("ref")))
        for dv in root.iter(f"{{{M}}}dataValidation"):
            f1 = dv.find(f"{{{M}}}formula1")
            f2 = dv.find(f"{{{M}}}formula2")
            out.append(("data_validation", name, dv.get("sqref"), None if f1 is None else f1.text,
                        None if f2 is None else f2.text))
        for cf in root.iter(f"{{{M}}}conditionalFormatting"):
            fs = tuple(f.text or "" for rule in cf.iter(f"{{{M}}}cfRule") for f in rule.findall(f"{{{M}}}formula"))
            out.append(("conditional_format", name, cf.get("sqref"), fs))
        for rel in pkg.rels(part):
            if rel["mode"] == "External" or not rel["part"] or not pkg.has(rel["part"]):
                continue
            if rel["type"].endswith(R_TABLE):
                t = _x(pkg, rel["part"])
                af = t.find(f"{{{M}}}autoFilter")
                out.append(("table", name, t.get("name") or t.get("displayName"), t.get("ref"),
                            None if af is None else af.get("ref")))
            elif rel["type"].endswith(R_COMMENTS):
                for cm in _x(pkg, rel["part"]).iter(f"{{{M}}}comment"):
                    out.append(("comment", name, cm.get("ref")))
            elif rel["type"].endswith(R_DRAWING):
                for drel in pkg.rels(rel["part"]):
                    if drel["type"].endswith(R_CHART) and drel["part"] and pkg.has(drel["part"]):
                        ch = _x(pkg, drel["part"])
                        for f in ch.iter(f"{{{C}}}f"):
                            out.append(("chart_ref", posixpath.basename(drel["part"]), f.text or ""))
    return out


def predict(items: list[tuple], edits: list[Edit]) -> tuple[list[tuple], list[str]]:
    """Expected output objects from reference objects under the plan's row edits."""
    if not edits:
        return list(items), []
    out, unsupported = [], []
    for it in items:
        kind = it[0]
        try:
            if kind == "defined_name":
                out.append((kind, it[1], it[2], translate_structural(it[3], it[1] or "\x00", edits)))
            elif kind in ("merge", "hyperlink", "autofilter", "comment"):
                ref = translate_sqref(it[2], it[1], edits)
                if ref:
                    out.append((kind, it[1], ref))
            elif kind == "data_validation":
                sq = translate_sqref(it[2], it[1], edits)
                if sq:
                    out.append((kind, it[1], sq,
                                None if it[3] is None else translate_structural(it[3], it[1], edits),
                                None if it[4] is None else translate_structural(it[4], it[1], edits)))
            elif kind == "conditional_format":
                sq = translate_sqref(it[2], it[1], edits)
                if sq:
                    out.append((kind, it[1], sq, tuple(translate_structural(f, it[1], edits) for f in it[3])))
            elif kind == "table":
                out.append((kind, it[1], it[2], translate_sqref(it[3], it[1], edits),
                            None if it[4] is None else translate_sqref(it[4], it[1], edits)))
            elif kind == "chart_ref":
                out.append((kind, it[1], translate_structural(it[2], "\x00", edits)))
            else:
                out.append(it)
        except ShadowUnsupported as exc:
            unsupported.append(f"{kind} {it[1:]}: {exc}")
            out.append(it)
    return out, unsupported


def diff(expected: list[tuple], actual: list[tuple]) -> list[str]:
    e, a = Counter(expected), Counter(actual)
    problems = []
    for it in sorted((e - a).elements(), key=repr):
        problems.append(f"expected {it[0]} {it[1:]} is missing or different")
    for it in sorted((a - e).elements(), key=repr):
        problems.append(f"unexpected {it[0]} {it[1:]}")
    return problems


__all__ = ["collect", "predict", "diff"]
