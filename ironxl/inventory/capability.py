"""Feature capability matrix for the built-in OOXML patch backend.

Every inventoried feature receives one status:
  editable         IronXL can change it and remap it under structural edits (certified).
  preserve-only    Bytes are kept intact when untouched; edits that would affect it are blocked.
  unsupported      Present but cannot be handled safely; affected operations fail closed.
  requires-backend Needs an external certified engine (e.g. recalculation outside the built-in subset).
"""
from __future__ import annotations

from ..ir.schema import CAP_BACKEND, CAP_EDITABLE, CAP_PRESERVE, CAP_UNSUPPORTED, Capability

WRITER_BACKEND = "ironxl-ooxml-patch/1"

# feature -> (status, note, blocks_structural_edits_on_same_sheet)
MATRIX: dict[str, tuple[str, str, bool]] = {
    "worksheets": (CAP_EDITABLE, "cells, values, formulas, styles by reference", False),
    "merged_cells": (CAP_EDITABLE, "shifted; exemplar-row merges replicated on inserted rows", False),
    "defined_names": (CAP_EDITABLE, "references translated under structural edits", False),
    "conditional_formats": (CAP_EDITABLE, "sqref and rule formulas translated", False),
    "data_validations": (CAP_EDITABLE, "sqref and list/formula references translated", False),
    "hyperlinks": (CAP_EDITABLE, "cell anchors shifted", False),
    "auto_filters": (CAP_EDITABLE, "range translated", False),
    "row_breaks": (CAP_EDITABLE, "page breaks shifted", False),
    "col_breaks": (CAP_PRESERVE, "row edits do not affect column breaks", False),
    "print_options": (CAP_PRESERVE, "kept verbatim", False),
    "page_setup": (CAP_PRESERVE, "kept verbatim; print areas live in defined names", False),
    "header_footer": (CAP_PRESERVE, "kept verbatim", False),
    "drawing_refs": (CAP_EDITABLE, "drawing anchors shifted with rows", False),
    "drawings": (CAP_EDITABLE, "two/one-cell anchors shifted; absolute anchors untouched", False),
    "charts": (CAP_EDITABLE, "series/category references translated; caches marked stale", False),
    "media": (CAP_PRESERVE, "images kept byte-identical", False),
    "tables": (CAP_EDITABLE, "table ranges translated; structured references are name-based", False),
    "table_parts": (CAP_EDITABLE, "see tables", False),
    "shared_formulas": (CAP_EDITABLE, "de-shared into equivalent individual formulas before edits", False),
    "array_formulas": (CAP_EDITABLE, "ranges translated; edits splitting an array are blocked; results recalculated "
                       "by Excel and checked whole by a second engine", False),
    "dynamic_array_formulas": (CAP_PRESERVE, "spills recalculated by Excel (every cell and the spill size) and "
                               "checked by a second engine; rows are not inserted or deleted on their sheet", True),
    "data_table_formulas": (CAP_PRESERVE, "what-if data tables cannot be remapped safely", True),
    "comments": (CAP_EDITABLE, "note anchors shifted in comments and VML parts", False),
    "vml_drawings": (CAP_EDITABLE, "note shape anchors shifted", False),
    "legacy_drawing_refs": (CAP_EDITABLE, "see vml_drawings", False),
    "threaded_comments": (CAP_PRESERVE, "modern threaded comments are not remapped", True),
    "sheet_protection": (CAP_PRESERVE, "never bypassed; locked cells are not edited", False),
    "protected_ranges": (CAP_PRESERVE, "kept verbatim", True),
    "workbook_protection": (CAP_PRESERVE, "kept verbatim", False),
    "hidden_sheets": (CAP_PRESERVE, "visibility state preserved", False),
    "very_hidden_sheets": (CAP_PRESERVE, "visibility state preserved", False),
    "vba": (CAP_PRESERVE, "macro binary kept, never executed; structural edits blocked (macros may "
                          "address cells)", False),
    "external_links": (CAP_PRESERVE, "kept; never refreshed", False),
    "external_relationships": (CAP_PRESERVE, "kept; never fetched", False),
    "connections": (CAP_PRESERVE, "kept; never refreshed", False),
    "query_tables": (CAP_PRESERVE, "Power Query / query tables are not refreshed", True),
    "pivot_tables": (CAP_BACKEND, "kept; refresh needs a certified backend; caches flagged stale", False),
    "pivot_caches": (CAP_BACKEND, "edits inside a pivot source range are blocked", False),
    "pivot_cache_records": (CAP_PRESERVE, "kept", False),
    "slicers": (CAP_PRESERVE, "kept", True),
    "timelines": (CAP_PRESERVE, "kept", True),
    "data_model": (CAP_BACKEND, "Power Pivot model kept; never refreshed", False),
    "signatures": (CAP_UNSUPPORTED, "any edit invalidates a digital signature; blocked unless policy allows",
                   False),
    "activex": (CAP_PRESERVE, "kept; anchors not remapped", True),
    "form_controls": (CAP_PRESERVE, "kept; anchors not remapped", True),
    "controls": (CAP_PRESERVE, "kept; anchors not remapped", True),
    "ole_objects": (CAP_PRESERVE, "kept; anchors not remapped", True),
    "embedded_objects": (CAP_PRESERVE, "kept byte-identical", False),
    "custom_xml": (CAP_PRESERVE, "kept byte-identical", False),
    "calc_chain": (CAP_EDITABLE, "dropped whenever the workbook is edited (a cache Excel rebuilds); planned delta",
                   False),
    "cell_metadata": (CAP_PRESERVE, "kept", False),
    "persons": (CAP_PRESERVE, "kept", False),
    "chartsheets": (CAP_PRESERVE, "kept; chart references translated", False),
    "chart_user_shapes": (CAP_PRESERVE, "kept", False),
    "dialogsheets": (CAP_PRESERVE, "kept", False),
    "x14_conditional_formats": (CAP_PRESERVE, "extension-list rules are not remapped", True),
    "x14_data_validations": (CAP_PRESERVE, "extension-list validations are not remapped", True),
    "sparklines": (CAP_PRESERVE, "sparkline ranges are not remapped", True),
    "sort_states": (CAP_PRESERVE, "kept", False),
    "file_sharing": (CAP_PRESERVE, "kept", False),
    "unknown_parts": (CAP_PRESERVE, "unrecognised parts kept byte-identical", False),
    "column_insertion": (CAP_UNSUPPORTED, "horizontal expansion is not yet certified", False),
    "recalculation": (CAP_BACKEND, "caches refreshed by the built-in engine (~70 functions); certification "
                                   "needs an independent engine: `formulas` package (bundled), LibreOffice "
                                   "headless, or Microsoft Excel (used automatically where installed)", False),
}


def capability(feature: str) -> tuple[str, str]:
    st, note, _ = MATRIX.get(feature, (CAP_PRESERVE, "not modelled; kept byte-identical", False))
    return st, note


def blocks_structural(feature: str) -> bool:
    return MATRIX.get(feature, (None, None, True))[2]


def capabilities_from_inventory(features: dict[str, int], feature_parts: dict[str, list[str]],
                                unknown_parts: list[str]) -> list[Capability]:
    out = []
    for feat, count in sorted(features.items()):
        if not count:
            continue
        st, note = capability(feat)
        out.append(Capability(feat, count, st, note, sorted(feature_parts.get(feat, []))[:50]))
    if unknown_parts:
        st, note = capability("unknown_parts")
        out.append(Capability("unknown_parts", len(unknown_parts), st, note, unknown_parts[:50]))
    return out


def matrix_markdown() -> str:
    lines = ["| Feature | Status | Structural edits on same sheet | Notes |", "|---|---|---|---|"]
    for feat, (st, note, blocks) in sorted(MATRIX.items()):
        lines.append(f"| `{feat}` | **{st}** | {'blocked' if blocks else 'allowed'} | {note} |")
    return "\n".join(lines)
