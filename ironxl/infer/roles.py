"""Cell-role, period, semantic and invariant inference.

Every relevant cell receives exactly one primary role (or ``ambiguous``) with a confidence and the
evidence that produced it. Evidence precedence (FR-02): approved rule > named/schema relationship >
corroborated structural/formula evidence > keyword/semantic candidate.
"""
from __future__ import annotations

import re
from collections import Counter

from ..formulas.references import cell_name
from ..formulas.translate import references_in
from ..inventory.cells import WorkbookModel
from ..ir.schema import CellRecord, Invariant, PeriodInfo, Region
from .regions import YEAR_RE, link_target, r1c1_pattern

CONTROL_WORDS = re.compile(r"\b(check|control|difference|diff|variance|reconcil\w*|out of balance|balanced?|"
                           r"tie[- ]?out|proof)\b", re.I)
TOTAL_WORDS = re.compile(r"\b(total|subtotal|net|sum|gross)\b", re.I)

ACCOUNT_TYPES = [
    ("cogs", re.compile(r"\b(cost of (goods|sales|revenue)|cogs)\b", re.I)),
    ("revenue", re.compile(r"\b(revenue|sales|income from|fees earned|turnover)\b", re.I)),
    ("expense", re.compile(r"\b(expenses?|rent|salar\w*|wages|payroll|insurance|utilit\w*|marketing|advertis\w*|"
                           r"software|depreciation|amortization|travel|supplies|repairs|professional|legal|"
                           r"interest expense|taxes|office)\b", re.I)),
    ("asset", re.compile(r"\b(cash|receivable|inventory|prepaid|equipment|assets?)\b", re.I)),
    ("liability", re.compile(r"\b(payable|accrued|loan|debt|liabilit\w*|deferred)\b", re.I)),
    ("equity", re.compile(r"\b(equity|retained earnings|capital|drawings)\b", re.I)),
]


def account_type(text: str) -> str | None:
    for name, rx in ACCOUNT_TYPES:
        if rx.search(text or ""):
            return name
    return None


def unit_from_format(fmt: str | None) -> str | None:
    if not fmt:
        return None
    if "%" in fmt:
        return "percent"
    for sym, cur in (("$", "USD"), ("€", "EUR"), ("£", "GBP"), ("¥", "JPY")):
        if sym in fmt:
            return cur
    if re.search(r"[#0]", fmt):
        return "number"
    if re.search(r"[dmy]", fmt, re.I):
        return "date"
    return None


def detect_period(model: WorkbookModel, regions: list[Region]) -> PeriodInfo:
    header_rows = {(r.sheet, r.header_row) for r in regions if r.header_row}
    years: Counter = Counter()
    cells: list[str] = []
    for sd in model.sheets:
        for (r, c), ci in sd.cells.items():
            text = None
            if ci.kind == "s":
                text = str(ci.value)
            elif ci.kind == "n" and (sd.name, r) in header_rows and isinstance(ci.value, (int, float)) \
                    and ci.value == int(ci.value) and 1900 <= ci.value <= 2100:
                text = str(int(ci.value))
            if not text:
                continue
            found = YEAR_RE.findall(text)
            if found:
                for y in found:
                    years[y] += 1
                cells.append(f"{sd.name}!{cell_name(r, c)}")
    if not years:
        return PeriodInfo()
    top = max(years)  # the latest year mentioned in labels is the reporting period by convention
    prior = str(int(top) - 1) if str(int(top) - 1) in years else None
    conf = 0.9 if years[top] >= 2 else 0.6
    return PeriodInfo(reference=top, prior=prior, cells=sorted(cells), confidence=conf)


def classify(model: WorkbookModel, regions: list[Region], period: PeriodInfo,
             overrides: dict[str, str] | None = None) -> list[CellRecord]:
    overrides = overrides or {}
    region_cell: dict[tuple[str, int, int], tuple[Region, str]] = {}
    for reg in regions:
        for rr in reg.rows:
            for f in reg.fields:
                region_cell[(reg.sheet, rr.row, f.col)] = (reg, f.id)
    summary_cells = {(reg.sheet, s.row, s.col) for reg in regions for s in reg.summaries}
    header_cells = set()
    title_cells = set()
    for reg in regions:
        if reg.header_row:
            for f in reg.fields:
                header_cells.add((reg.sheet, reg.header_row, f.col))
    referenced: set[tuple[str, int, int]] = set()
    for sheet, r, c, ci in model.formula_cells():
        for ref in references_in(ci.formula or ""):
            if not ref.is_range and not ref.is_error and not ref.is_external and not ref.is_3d \
                    and ref.start.row is not None:
                referenced.add((ref.resolved_sheet(sheet), ref.start.row, ref.start.col))
    period_cells = set(period.cells)
    records: list[CellRecord] = []
    for sd in model.sheets:
        row_labels: dict[int, str] = {}
        for (r, c), ci in sorted(sd.cells.items()):
            if ci.kind == "s" and r not in row_labels:
                row_labels[r] = str(ci.value)
        control_sheet = bool(CONTROL_WORDS.search(sd.name))
        filled_per_row: dict[int, int] = {}
        for (rr, _c), cc in sd.cells.items():
            if cc.kind != "blank":
                filled_per_row[rr] = filled_per_row.get(rr, 0) + 1
        for (r, c), ci in sorted(sd.cells.items()):
            key = (sd.name, r, c)
            ref = f"{sd.name}!{cell_name(r, c)}"
            rec = CellRecord(sd.name, cell_name(r, c), r, c, ci.kind, number_format=ci.number_format,
                             formula=ci.formula if ci.kind == "f" else None)
            if ci.kind == "f":
                rec.pattern = r1c1_pattern(ci.formula or "", r, c) if ci.formula else None
                rec.cached = ci.cached
            elif ci.kind != "blank":
                rec.value = ci.value
            tags: list[str] = []
            if ref in period_cells:
                tags.append("period")
            if sd.protected and ci.locked:
                tags.append("protected")
            if ci.has_comment:
                tags.append("comment")
            unit = unit_from_format(ci.number_format) if ci.kind in ("n", "f") else None
            if unit:
                tags.append(f"unit:{unit}")
            role, conf, reason = "ambiguous", 0.3, "no corroborating evidence"
            if key in region_cell:
                reg, fid = region_cell[key]
                rec.region_id = reg.id
                fs = next(f for f in reg.fields if f.id == fid)
                if fs.role == "key":
                    role, conf, reason = "row_key", 0.9, f"key column of region {reg.id}"
                    at = account_type(str(ci.value)) or account_type(reg.title or "")
                    if at:
                        tags.append(f"account:{at}")
                elif fs.role == "group":
                    role, conf, reason = "label", 0.8, f"category column of region {reg.id}"
                    tags.append("group")
                elif fs.role in ("input", "historical"):
                    if ci.kind == "blank":
                        role, conf, reason = "template_blank", 0.7, "blank input slot inside a records region"
                    else:
                        role = "historical" if fs.role == "historical" else "input"
                        conf, reason = reg.confidence, f"constant in repeating records region {reg.id}"
                elif fs.role == "link":
                    role, conf, reason = "formula", 0.95, f"link to {fs.link_sheet} (mirror region {reg.id})"
                    tags.append("link")
                elif fs.role == "formula":
                    role, conf, reason = "formula", 0.95, f"repeated pattern {fs.pattern}"
                elif fs.role == "label":
                    role, conf, reason = "label", 0.7, "text column in region"
            elif key in summary_cells:
                role, conf, reason = "summary", 0.95, "aggregates exactly an inferred region"
            elif key in header_cells:
                role, conf, reason = ("period_axis" if "period" in tags else "header"), 0.85, "labels region columns"
            elif ci.kind == "f":
                label = row_labels.get(r, "")
                if ci.formula_type != "normal":
                    role, conf, reason = "formula", 0.8, f"{ci.formula_type} formula (preserve-only)"
                elif "[" in (ci.formula or "") and any(x.is_external for x in references_in(ci.formula or "")):
                    role, conf, reason = "external_ref", 0.95, "references another workbook"
                elif CONTROL_WORDS.search(label) or control_sheet:
                    role, conf, reason = "control", 0.8, "control/check label or sheet" \
                        if CONTROL_WORDS.search(label) else "formula on a control sheet"
                elif TOTAL_WORDS.search(label):
                    role, conf, reason = "summary", 0.75, f"total label '{label}'"
                else:
                    role, conf, reason = "formula", 0.9, "formula"
                if link_target(ci.formula or "", sd.name):
                    tags.append("link")
            elif ci.kind == "s":
                if "period" in tags and r <= 4:
                    role, conf, reason = "period_axis", 0.7, "title carrying the reporting period"
                elif r <= 3 and (ci.bold or (ci.font_size or 0) >= 13):
                    role, conf, reason = "section_title", 0.75, "emphasised text at top of sheet"
                elif filled_per_row.get(r, 0) == 1:
                    role, conf, reason = "section_title", 0.6, "standalone label row"
                    title_cells.add(key)
                else:
                    role, conf, reason = "label", 0.6, "text"
            elif ci.kind in ("n", "d", "b", "e"):
                if key in referenced:
                    role, conf, reason = "assumption", 0.55, "constant read by formulas outside any region"
                else:
                    role, conf, reason = "ambiguous", 0.3, "unreferenced constant outside any region"
                    tags.append("needs_review")
            elif ci.kind == "blank":
                if key in referenced:
                    role, conf, reason = "missing", 0.6, "referenced by formulas but empty"
                else:
                    role, conf, reason = "spacer", 0.5, "styled empty cell"
            if ref in overrides:
                role, conf, reason, rec.provenance = overrides[ref], 1.0, "approved rule", "rule"
            rec.role, rec.confidence, rec.reason, rec.tags = role, round(conf, 2), reason, tags
            records.append(rec)
    return records


def _is_alone(sd, r: int) -> bool:
    n = sum(1 for (rr, _c), ci in sd.cells.items() if rr == r and ci.kind != "blank")
    return n == 1


def infer_invariants(model: WorkbookModel, cells: list[CellRecord], evaluator=None) -> list[Invariant]:
    out = []
    for rec in cells:
        if rec.role != "control" or rec.kind != "f":
            continue
        val = rec.cached
        if val is None and evaluator is not None:
            try:
                val = evaluator.value(rec.sheet, rec.row, rec.col)
            except Exception:
                val = None
        if isinstance(val, bool) and val is True:
            out.append(Invariant(f"inv-{rec.sheet}-{rec.ref}".lower(), "true",
                                 f"control {rec.sheet}!{rec.ref} evaluates TRUE in the reference",
                                 [f"{rec.sheet}!{rec.ref}"]))
        elif isinstance(val, (int, float)) and not isinstance(val, bool) and abs(val) < 0.005:
            out.append(Invariant(f"inv-{rec.sheet}-{rec.ref}".lower(), "zero",
                                 f"control {rec.sheet}!{rec.ref} is zero in the reference",
                                 [f"{rec.sheet}!{rec.ref}"]))
    return out


def tag_region_semantics(regions: list[Region], period: PeriodInfo) -> None:
    for reg in regions:
        types = Counter(account_type(r.key) for r in reg.rows)
        types.pop(None, None)
        if reg.title and account_type(reg.title):
            reg.semantic["account_type"] = account_type(reg.title)
        elif types:
            reg.semantic["account_type_mix"] = dict(types)
        for f in reg.fields:
            u = unit_from_format(f.number_format)
            if u and f.role != "key":
                f.unit = u
            ys = YEAR_RE.findall(f.header or "")
            if ys:
                f.period = ys[-1]
                if period.reference and f.role == "input" and ys[-1] < period.reference:
                    f.role = "historical"
        months = sum(1 for r in reg.rows if _month_of(r.key))
        if months >= max(2, len(reg.rows) // 2):
            reg.semantic["axis"] = "month"


_MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"]


def _month_of(text: str) -> int | None:
    t = str(text).strip().lower()[:3]
    return _MONTHS.index(t) + 1 if t in _MONTHS else None
