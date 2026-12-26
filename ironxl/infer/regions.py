"""Structural inference: repeating line-item regions, headers, sections and summaries.

A *region* is a maximal run of consecutive rows that share a key (label) column and a compatible
value signature. Each column's cell is reduced to a kind token:

    num                constant number (input / historical / constant)
    text               constant text (e.g. a category/group column)
    link:<sheet>:<col>:<sign>   a formula that is a single reference (optionally negated)
    f:<R1C1 pattern>   any other formula, canonicalised relative to its cell

Runs of identical signatures are the evidence for repetition; ranges in other formulas that cover
exactly a run's rows are the evidence for its summaries. No sheet- or workbook-specific logic.
"""
from __future__ import annotations

import hashlib
import re
from collections import Counter, defaultdict

from ..formulas import tokenizer as T
from ..formulas.references import cell_name, idx_to_col, parse_ref, to_r1c1
from ..inventory.cells import CellInfo, SheetData, WorkbookModel
from ..ir.schema import Evidence, FieldSpec, Region, RegionRow, SummaryCell
from ..mapping.normalize import SHORT_YEAR, norm_text

YEAR_RE = re.compile(r"(?<!\d)(19\d{2}|20\d{2})(?!\d)")
# a year with what follows it: a split year ('2025-26', 'FY2025/26', '2025_26', '2025 – 2026') is one label, named by
# its END year (FY2026) as a Jul-Jun fiscal year is everywhere else
SPLIT_YEAR = re.compile(r"(?<!\d)((?:19|20)\d\d)(?!\d)(?:(\s*[-/_–—]\s*)((?:19|20)?\d\d)(?![-/_–—]?\d))?")


def split_end(m) -> str | None:
    """The end year of a ``SPLIT_YEAR`` match that is a split year ('2025-26' -> '2026'), else None."""
    return str(int(m[1]) + 1) if m[3] and int(m[3]) % 100 == (int(m[1]) + 1) % 100 else None


def years_in(text) -> list[str]:
    t, ys = str(text or ""), []
    for m in SPLIT_YEAR.finditer(t):
        ys += [split_end(m)] if split_end(m) else [m[1]] + YEAR_RE.findall(m[0][4:])
    return ys + ["20" + m.group(2) for m in SHORT_YEAR.finditer(t)]


def name_years(name) -> list[str]:
    """The years a source (file, sheet, table) is named for; date stamps ('2027-01-05', '20270105') are not."""
    return years_in(re.sub(r"(?<!\d)(?:19|20)\d\d([-_.]?)(?:0[1-9]|1[0-2])\1(?:[0-2]\d|3[01])(?!\d)", " ",
                           str(name).split("@FY")[0]))


def r1c1_pattern(formula: str, row: int, col: int) -> str:
    try:
        toks = T.tokenize(formula)
    except T.TokenizeError:
        return "?" + formula
    out = []
    for t in toks:
        if t.kind == T.OPERAND and t.sub == "ref":
            out.append(to_r1c1(parse_ref(t.text), row, col))
        elif t.kind == T.WS:
            continue
        else:
            out.append(t.text.upper() if t.kind in (T.FUNC, T.BOOL) else t.text)
    return "".join(out)


def link_target(formula: str, home: str):
    """If formula is ``[+-]ref`` return (sheet, row, col, sign) else None."""
    try:
        toks = [t for t in T.tokenize(formula) if t.kind not in (T.WS, T.EQ)]
    except T.TokenizeError:
        return None
    sign = 1
    while toks and toks[0].kind == T.PREFIX:
        if toks[0].text == "-":
            sign = -sign
        toks = toks[1:]
    if len(toks) != 1 or toks[0].kind != T.OPERAND or toks[0].sub != "ref":
        return None
    ref = parse_ref(toks[0].text)
    if ref.is_range or ref.is_external or ref.is_error or ref.is_3d or ref.start.row is None:
        return None
    return ref.resolved_sheet(home), ref.start.row, ref.start.col, sign


def cell_token(sheet: str, ci: CellInfo | None) -> str | None:
    if ci is None or ci.kind == "blank":
        return None
    if ci.kind in ("n",):
        return "num"
    if ci.kind == "d":
        return "date"
    if ci.kind in ("s", "b"):
        return "text"
    if ci.kind == "e":
        return "num"
    if ci.kind == "f":
        if ci.formula_type != "normal":
            return f"array:{ci.formula_type}"
        lt = link_target(ci.formula or "", sheet)
        if lt:
            return f"link:{lt[0]}:{lt[2]}:{lt[3]}"
        return "f:" + r1c1_pattern(ci.formula or "", ci.row, ci.col)
    return None


def _compatible(a: dict[int, str | None], b: dict[int, str | None]) -> bool:
    cols = set(a) | set(b)
    for c in cols:
        x, y = a.get(c), b.get(c)
        if x == y:
            continue
        if x is None and y in ("num", "text", "date"):
            continue
        if y is None and x in ("num", "text", "date"):
            continue
        return False
    # must share at least one non-empty value column
    return any(a.get(c) and b.get(c) for c in cols)


def _row_label(sd: SheetData, row: int, cols_by_row) -> tuple[int, str] | None:
    for c in cols_by_row[row]:
        ci = sd.cells[(row, c)]
        if ci.kind == "s" and str(ci.value).strip():
            return c, str(ci.value).strip()
    return None


def region_id(sheet: str, key_col: int, anchor: str) -> str:
    h = hashlib.sha1(f"{sheet}\x00{key_col}\x00{anchor}".encode()).hexdigest()[:8]
    slug = re.sub(r"[^a-z0-9]+", "-", f"{sheet}-{anchor}".lower()).strip("-")[:40]
    return f"{slug}-{h}"


def detect_regions(model: WorkbookModel) -> list[Region]:
    regions: list[Region] = []
    for sd in model.sheets:
        if sd.is_chartsheet or not sd.cells:
            continue
        regions.extend(_detect_sheet(sd))
    _inherit_headers(regions)
    _link_mirrors(model, regions)
    _attach_summaries(model, regions)
    return regions


def _content_cols_by_row(sd: SheetData) -> dict[int, list[int]]:
    cols_by_row: dict[int, list[int]] = defaultdict(list)
    for (r, c), ci in sd.cells.items():
        cols_by_row[r].append(c)
    for r in cols_by_row:
        cols_by_row[r].sort()
    return cols_by_row


def column_blocks(sd: SheetData) -> list[tuple[list[int], int, int]]:
    """Split the sheet into 2-D blocks: row *islands* (runs of consecutive non-empty rows) cut into column
    blocks wherever a column is empty for the whole island. Side-by-side tables become separate blocks."""
    content: dict[int, set[int]] = defaultdict(set)
    for (r, c), ci in sd.cells.items():
        if ci.kind != "blank":
            content[r].add(c)
    rows = sorted(content)
    islands: list[list[int]] = []
    for r in rows:
        if islands and r == islands[-1][-1] + 1:
            islands[-1].append(r)
        else:
            islands.append([r])
    out = []
    for isl in islands:
        used = sorted(set().union(*(content[r] for r in isl)))
        start = prev = used[0]
        for c in used[1:] + [None]:
            if c is not None and c == prev + 1:
                prev = c
                continue
            out.append((isl, start, prev))
            if c is not None:
                start = prev = c
    return out


def _detect_sheet(sd: SheetData) -> list[Region]:
    full = _content_cols_by_row(sd)
    out = []
    for island, lo, hi in column_blocks(sd):
        cols_by_row = defaultdict(list)
        for r, cs in full.items():
            sel = [c for c in cs if lo <= c <= hi]
            if sel:
                cols_by_row[r] = sel
        out.extend(_detect_block(sd, island, cols_by_row))
    return out


def _detect_block(sd: SheetData, island: list[int], cols_by_row) -> list[Region]:
    rows = [r for r in island if r in cols_by_row]
    line_rows = []   # (row, key_col, label, signature)
    for r in rows:
        lab = _row_label(sd, r, cols_by_row)
        if not lab:
            continue
        kc, label = lab
        sig = {}
        for c in cols_by_row[r]:
            if c <= kc:
                continue
            tok = cell_token(sd.name, sd.cells[(r, c)])
            sig[c] = tok
        if not any(v for v in sig.values()):
            continue
        line_rows.append((r, kc, label, sig))
    runs: list[list[tuple]] = []
    counters: list[dict[int, Counter]] = []      # incremental per-run column token counts (linear time)

    def add(i, item):
        for c, tok in item[3].items():
            if tok is not None:
                counters[i].setdefault(c, Counter())[tok] += 1
            else:
                counters[i].setdefault(c, Counter())

    for item in line_rows:
        if runs:
            last = runs[-1][-1]
            dom = _dominant_from(counters[-1])
            if item[0] == last[0] + 1 and item[1] == last[1] and _compatible(dom, item[3]) \
                    and not _is_summary_sig(item[3]) and not _is_summary_sig(dom):
                runs[-1].append(item)
                add(len(runs) - 1, item)
                continue
        runs.append([item])
        counters.append({})
        add(len(runs) - 1, item)
    out = []
    for ri, run in enumerate(runs):
        sig = _dominant_from(counters[ri])
        has_link = any(v and v.startswith("link:") for v in sig.values())
        has_num = any(v == "num" for v in sig.values())
        if _is_summary_sig(sig):
            continue
        if len(run) < 2 and not has_link:
            continue
        if not has_link and not has_num:
            # formula-only runs (e.g. a block of ratios) are "computed" regions only when repeating
            if len(run) < 3:
                continue
        out.append(_build_region(sd, run, sig, cols_by_row))
    return out


def _is_summary_sig(sig: dict[int, str | None]) -> bool:
    vals = [v for v in sig.values() if v]
    return bool(vals) and all(v.startswith("f:") and re.match(r"f:(SUM|SUBTOTAL)\(", v) for v in vals)


def _dominant_from(counters: dict[int, Counter]) -> dict[int, str | None]:
    return {c: (cnt.most_common(1)[0][0] if cnt else None) for c, cnt in sorted(counters.items())}


def _header_for(sd: SheetData, first_row: int, key_col: int, value_cols: list[int], cols_by_row):
    for r in range(first_row - 1, max(0, first_row - 4), -1):
        if r not in cols_by_row:
            continue
        heads = {c: sd.cells[(r, c)] for c in cols_by_row[r] if c in value_cols or c == key_col}
        texty = [ci for ci in heads.values() if ci.kind in ("s", "n") and ci.value not in (None, "")]
        if any(c in value_cols for c in heads) and len(texty) >= 1 and \
                all(ci.kind in ("s", "n", "blank") for ci in heads.values()) and \
                any(sd.cells[(r, c)].kind == "s" or _year_number(sd.cells[(r, c)]) for c in heads if c in value_cols):
            return r
    return None


def _year_number(ci: CellInfo) -> bool:
    return ci.kind == "n" and isinstance(ci.value, (int, float)) and 1900 <= ci.value <= 2100 and ci.value == int(ci.value)


def _title_for(sd: SheetData, first_row: int, header_row: int | None, key_col: int, cols_by_row):
    # a section label between the header and the first line wins over text above the header
    if header_row and first_row - header_row > 1:
        for r in range(first_row - 1, header_row, -1):
            if r in cols_by_row:
                cells = [sd.cells[(r, c)] for c in cols_by_row[r] if sd.cells[(r, c)].kind != "blank"]
                if len(cells) == 1 and cells[0].kind == "s":
                    return r, str(cells[0].value).strip()
                if cells:
                    break
    start = (header_row or first_row) - 1
    for r in range(start, max(0, start - 3), -1):
        if r not in cols_by_row:
            continue
        cells = [sd.cells[(r, c)] for c in cols_by_row[r] if sd.cells[(r, c)].kind != "blank"]
        if len(cells) == 1 and cells[0].kind == "s":
            return r, str(cells[0].value).strip()
        if cells:
            break
    return None, None


def _build_region(sd: SheetData, run, sig, cols_by_row) -> Region:
    first, last = run[0][0], run[-1][0]
    key_col = run[0][1]
    value_cols = sorted(c for c, v in sig.items() if v)
    header_row = _header_for(sd, first, key_col, value_cols, cols_by_row)
    title_row, title = _title_for(sd, first, header_row, key_col, cols_by_row)
    evidence = [Evidence("repeating_signature", f"{len(run)} consecutive rows share signature "
                         f"{', '.join(f'{idx_to_col(c)}={v}' for c, v in sig.items() if v)}", 1.0)]
    fields: list[FieldSpec] = [FieldSpec(id="key", col=key_col, role="key", dtype="text",
                                         header=_header_text(sd, header_row, key_col))]
    text_fields = []
    for c in value_cols:
        tok = sig[c]
        head = _header_text(sd, header_row, c)
        fid = _field_id(head, c, [f.id for f in fields])
        ex = next((sd.cells.get((it[0], c)) for it in run if sd.cells.get((it[0], c)) is not None), None)
        nf = ex.number_format if ex else None
        if tok == "num":
            fields.append(FieldSpec(fid, c, head, "input", "number", nf))
        elif tok == "date":
            fields.append(FieldSpec(fid, c, head, "input", "date", nf))
        elif tok == "text":
            f = FieldSpec(fid, c, head, "label", "text", nf)
            fields.append(f)
            text_fields.append(f)
        elif tok.startswith("link:"):
            _, lsheet, lcol, lsign = tok.split(":")
            fields.append(FieldSpec(fid, c, head, "link", "number", nf, link_sheet=lsheet, link_col=int(lcol),
                                    link_sign=int(lsign), sign_convention="negated" if lsign == "-1" else "as_is"))
        else:
            fields.append(FieldSpec(fid, c, head, "formula", "number", nf, pattern=tok[2:]))
    rows = [RegionRow(it[0], it[2]) for it in run]
    group_field = None
    for f in text_fields:
        vals = [str(sd.cells[(r.row, f.col)].value) for r in rows if sd.cells.get((r.row, f.col)) is not None
                and sd.cells[(r.row, f.col)].kind == "s"]
        distinct = set(vals)
        if vals and 1 <= len(distinct) < len(rows):
            f.role = "group"
            group_field = f.id
            for rr in rows:
                ci = sd.cells.get((rr.row, f.col))
                rr.group = str(ci.value) if ci is not None and ci.value is not None else None
            evidence.append(Evidence("group_column", f"column {idx_to_col(f.col)} has {len(distinct)} repeated "
                                     f"categories over {len(rows)} rows", 0.6))
            break
    kinds = {f.role for f in fields}
    kind = "mirror" if "link" in kinds else ("records" if "input" in kinds else "computed")
    anchor = YEAR_RE.sub("", title or (fields[0].header or "") or str(first)).strip() or str(first)
    reg = Region(id=region_id(sd.name, key_col, f"{anchor}:{first}"), sheet=sd.name, kind=kind,
                 first_row=first, last_row=last, key_col=key_col, col_lo=key_col, col_hi=max(value_cols),
                 header_row=header_row, title=title, fields=fields, rows=rows, group_field=group_field,
                 evidence=evidence, exemplar_row=last)
    if header_row:
        reg.evidence.append(Evidence("header_row", f"row {header_row} labels the value columns", 0.5))
    if title:
        reg.evidence.append(Evidence("section_title", f"'{title}' above row {first}", 0.3))
    reg.confidence = round(min(0.99, 0.55 + 0.08 * min(len(run), 5) + (0.1 if header_row or title else 0)), 2)
    return reg


def _header_text(sd, header_row, col):
    if not header_row:
        return None
    ci = sd.cells.get((header_row, col))
    if ci is None or ci.value in (None, ""):
        return None
    v = ci.value
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return str(v).strip()


def _field_id(head: str | None, col: int, taken: list[str]) -> str:
    base = re.sub(r"[^a-z0-9]+", "_", (head or f"col_{idx_to_col(col)}").lower()).strip("_") or f"col_{idx_to_col(col)}"
    fid, i = base, 2
    while fid in taken:
        fid, i = f"{base}_{i}", i + 1
    return fid


def _inherit_headers(regions: list[Region]) -> None:
    """Sections further down a statement share the column header row of the first section."""
    for reg in regions:
        if reg.header_row:
            continue
        cols = {f.col for f in reg.fields if f.role != "key"}
        donors = [d for d in regions if d.sheet == reg.sheet and d.header_row and d.first_row < reg.first_row
                  and {f.col for f in d.fields if f.role != "key"} == cols]
        if not donors:
            continue
        donor = max(donors, key=lambda d: d.first_row)
        reg.header_row = donor.header_row
        by_col = {f.col: f for f in donor.fields}
        for f in reg.fields:
            src = by_col.get(f.col)
            if src is not None and f.role != "key":
                f.id, f.header = src.id, src.header
        reg.evidence.append(Evidence("header_row", f"inherits column headers of row {donor.header_row} "
                                     f"(region {donor.id})", 0.4))


def _link_mirrors(model: WorkbookModel, regions: list[Region]) -> None:
    by_sheet = defaultdict(list)
    for r in regions:
        by_sheet[r.sheet].append(r)
    for reg in regions:
        links = [f for f in reg.fields if f.role == "link"]
        if not links:
            continue
        lf = links[0]
        targets = []
        for rr in reg.rows:
            ci = model.get(reg.sheet, rr.row, lf.col)
            lt = link_target(ci.formula, reg.sheet) if ci is not None and ci.formula else None
            targets.append(lt)
        src = None
        for cand in by_sheet.get(lf.link_sheet, []):
            if cand.kind != "records":
                continue
            hit = [t for t in targets if t and cand.first_row <= t[1] <= cand.last_row]
            if hit and len(hit) == len([t for t in targets if t]):
                src = cand
                break
        if src is None:
            continue
        reg.source_region = src.id
        key_by_row = {r.row: r for r in src.rows}
        agree = 0
        groups = set()
        for rr, t in zip(reg.rows, targets):
            if t and t[1] in key_by_row:
                if norm_text(key_by_row[t[1]].key) == norm_text(rr.key):
                    agree += 1
                if key_by_row[t[1]].group:
                    groups.add(key_by_row[t[1]].group)
        reg.filter_values = sorted(groups)
        reg.evidence.append(Evidence("mirror_link", f"rows link to {src.sheet}!{idx_to_col(lf.link_col)} rows of "
                                     f"region {src.id}; {agree}/{len(reg.rows)} labels match source keys", 1.0))
        if groups:
            reg.evidence.append(Evidence("mirror_filter", f"mirrors {src.group_field} in {sorted(groups)}", 0.8))
        reg.confidence = round(min(0.99, reg.confidence + 0.2 * agree / max(1, len(reg.rows))), 2)


def _attach_summaries(model: WorkbookModel, regions: list[Region]) -> None:
    from ..formulas.translate import references_in
    for sheet, r, c, ci in model.formula_cells():
        if not ci.formula:
            continue
        for ref in references_in(ci.formula):
            if not ref.is_range or ref.is_external or ref.is_error or ref.is_3d:
                continue
            rs = ref.resolved_sheet(sheet)
            r1, c1, r2, c2 = ref.bounds()
            for reg in regions:
                if reg.sheet != rs or r2 != reg.last_row or not (reg.first_row - 1 <= r1 <= reg.first_row):
                    continue
                if c2 < reg.col_lo or c1 > reg.col_hi:
                    continue
                if sheet == reg.sheet and reg.first_row <= r <= reg.last_row:
                    continue
                kind = "total" if sheet == reg.sheet else "derived"
                if not any(s.row == r and s.col == c for s in reg.summaries):
                    reg.summaries.append(SummaryCell(r, c, ci.formula, kind))
    for reg in regions:
        if reg.summaries:
            reg.evidence.append(Evidence("summary_ranges", f"{len(reg.summaries)} formulas aggregate exactly this "
                                         f"region ({', '.join(cell_name(s.row, s.col) for s in reg.summaries[:4])})", 0.9))
            reg.confidence = round(min(0.99, reg.confidence + 0.1), 2)
