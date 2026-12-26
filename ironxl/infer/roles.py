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
from ..mapping.normalize import currencies, month_token, period_label
from .regions import _year_number, link_target, r1c1_pattern, years_in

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
    if "%" in re.sub(r'"[^"]*"|\\.', "", fmt):         # a quoted '"%"' or escaped '\%' is literal text
        return "percent"
    tag, body = re.search(r"\[\$([^\]-]+)", fmt), re.sub(r"\[[^\]]*\]", "", fmt)
    cur = currencies(tag.group(1) if tag else body)     # '[$A$-C09]#,##0': the symbol before the locale
    if len(cur) == 1:
        return cur.pop()
    if re.search(r"[#0]", body):
        return "number"
    if re.search(r"[dmy]", body, re.I):
        return "date"
    return None


def detect_period(model: WorkbookModel, regions: list[Region]) -> PeriodInfo:
    """The reporting period is the latest year named in titles (first rows of a sheet, outside regions) and
    region headers; years in other text (notes, descriptions) are not period labels. Period cells are those
    titles, headers and region keys ('Jan 2025') that carry the reference or prior year, and (rule L) every text cell
    outside the regions' data rows with a period token or a full date naming the reference year or the one before
    (a footer 'Reviewed for the Dec 2025 close')."""
    from .periods import label_dates, period_tokens
    header_rows = {(r.sheet, r.header_row) for r in regions if r.header_row}
    region_rows = {(g.sheet, rr.row) for g in regions for rr in g.rows}
    key_cells = {(g.sheet, rr.row, g.key_col) for g in regions for rr in g.rows}
    years: Counter = Counter()
    found: dict[str, list[str]] = {}
    named: dict[str, set[str]] = {}        # rule L: the years each text cell outside data rows names
    for sd in model.sheets:
        for (r, c), ci in sd.cells.items():
            if ci.kind == "s" and (sd.name, r) not in region_rows:
                named[f"{sd.name}!{cell_name(r, c)}"] = {str(t[2]) for t in period_tokens(ci.value)} | {
                    str(d.year) for _m, ds in label_dates(ci.value) for d in ds}
            label = (sd.name, r) in header_rows or (r <= 4 and (sd.name, r) not in region_rows)
            text = None
            if ci.kind == "s" and (label or (sd.name, r, c) in key_cells and period_label(ci.value)):
                text = str(ci.value)
            elif (sd.name, r) in header_rows and _year_number(ci):
                text = str(int(ci.value))
            ys = years_in(text)
            if ys:
                found[f"{sd.name}!{cell_name(r, c)}"] = ys
                if label:
                    years.update(ys)
            elif ci.kind == "d" and label and (sd.name, r) not in header_rows and hasattr(ci.value, "month") and \
                    (ci.value.month, ci.value.day) in ((1, 1), (12, 31)):     # 'Period end' 31/12/2025: FY2025
                years.update([str(ci.value.year)])
    if not years:
        return PeriodInfo()
    top = max(years)
    prior = str(int(top) - 1) if any(str(int(top) - 1) in ys for ys in found.values()) else None   # keys count
    # confident only if the labels name consecutive years up to the latest (FY2025, FY2024, FY2023; not 'Vision 2030'
    # beside 'FY2025'); all of them are period labels then
    clear = set(years) == {str(y) for y in range(int(min(years)), int(top) + 1)}
    run = [str(y) for y in range(min(int(min(years)), int(prior or top)), int(top) + 1)]    # key years count
    cells = sorted({ref for ref, ys in found.items() if set(run if clear else [top, prior]) & set(ys)} |
                   {ref for ref, ys in named.items() if {top, str(int(top) - 1)} & ys})
    return PeriodInfo(reference=top, prior=prior, cells=cells, confidence=0.9 if clear else 0.5,
                      years=run if clear else [])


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


def infer_invariants(model: WorkbookModel, cells: list[CellRecord], evaluator=None) -> list[Invariant]:
    """A control cell that is TRUE or zero in the reference stays so; so does a total that is exactly zero over
    non-zero values (a trial balance)."""
    out = []
    for rec in cells:
        if rec.role not in ("control", "summary") or rec.kind != "f":
            continue
        val = rec.cached
        if val is None and evaluator is not None:
            try:
                val = evaluator.value(rec.sheet, rec.row, rec.col)
            except Exception:
                val = None
        num = isinstance(val, (int, float)) and not isinstance(val, bool)
        kind = "true" if val is True and rec.role == "control" else "zero" if num and (
            abs(val) < 0.005 if rec.role == "control" else val == 0 and _over_values(model, rec)) else None
        if kind:
            out.append(Invariant(f"inv-{rec.sheet}-{rec.ref}".lower(), kind, f"{rec.role} {rec.sheet}!{rec.ref} "
                                 f"{'evaluates TRUE' if kind == 'true' else 'is zero'} in the reference",
                                 [f"{rec.sheet}!{rec.ref}"]))
    return out


def _over_values(model: WorkbookModel, rec: CellRecord) -> bool:
    """Whether a formula reads a non-zero number (in ranges of at most 10,000 cells)."""
    for ref in references_in(rec.formula or ""):
        e, sheet = ref.end or ref.start, ref.resolved_sheet(rec.sheet)
        if None in (ref.start.row, ref.start.col, e.row, e.col) or (e.row - ref.start.row + 1) * (
                e.col - ref.start.col + 1) > 10000:
            continue
        for r in range(min(ref.start.row, e.row), max(ref.start.row, e.row) + 1):
            for c in range(min(ref.start.col, e.col), max(ref.start.col, e.col) + 1):
                v = getattr(model.get(sheet, r, c), "value", None)
                if isinstance(v, (int, float)) and not isinstance(v, bool) and v:
                    return True
    return False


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
            ys = years_in(f.header)
            if ys:
                f.period = ys[-1]
                if period.reference and f.role == "input" and ys[-1] < period.reference:
                    f.role = "historical"
        months = sum(1 for r in reg.rows if month_token(r.key))
        if months >= max(2, len(reg.rows) // 2):
            reg.semantic["axis"] = "month"

