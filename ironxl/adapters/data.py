"""Data-source adapters: CSV/TSV, JSON, XLSX and in-memory Python records.

Each adapter yields :class:`Table` objects whose rows keep full provenance (file, table, line,
original raw values). Values are *not* coerced here; normalisation happens in ``mapping``.
An empty CSV field is an explicit null (``None``); an absent column is a missing field.
"""
from __future__ import annotations

import csv
import io
import json
import re
from dataclasses import dataclass, field
from pathlib import Path

from ..errors import InvalidInputError, UnsupportedFormatError
from ..runtime.resources import building
from ..limits import Limits, default_limits
from .package import sha256_bytes


@dataclass
class Table:
    name: str
    source: str
    columns: list[str]
    rows: list[dict] = field(default_factory=list)
    lines: list[int] = field(default_factory=list)     # source line/row number of each data row
    sha256: str = ""
    format: str = ""
    malformed: dict[int, str] = field(default_factory=dict)   # line -> problem (record kept but quarantined)
    decimal_comma: bool = False     # ';'-delimited: the source likely writes decimals with ','
    stated: str = ""        # what the source says of all its values outside the columns (file name, title lines,
    #                         JSON metadata): the scale and currency of columns that state none of their own
    encoding: str = ""      # 'cp1252': a CSV that is not UTF-8, read as Windows-1252

    def manifest(self) -> dict:
        return {"name": self.name, "source": self.source, "format": self.format, "sha256": self.sha256,
                "columns": self.columns, "rows": len(self.rows),
                "malformed": {str(k): v for k, v in sorted(self.malformed.items())}}


def load_tables(sources, *, limits: Limits | None = None) -> list[Table]:
    """``sources``: iterable of paths, or dicts ``{"name":..., "records":[...]}`` for Python records."""
    with building():
        return _load_tables(sources, limits=limits)


def _load_tables(sources, *, limits: Limits | None = None) -> list[Table]:
    limits = limits or default_limits()
    out: list[Table] = []
    names = set()
    for src in sources:
        if isinstance(src, dict):
            tables = [records_table(src.get("name", f"records{len(out) + 1}"), src["records"])]
        elif isinstance(src, Table):
            tables = [src]
        else:
            tables = load_path(src, limits=limits)
        for t in tables:
            base, i = t.name, 2
            while t.name in names:
                t.name = f"{base}#{i}"
                i += 1
            names.add(t.name)
            if len(t.rows) > limits.max_data_records:
                raise InvalidInputError(f"{t.name}: more than {limits.max_data_records} records")
            out.append(t)
    return out


def records_table(name: str, records: list[dict]) -> Table:
    cols: list[str] = []
    for r in records:
        if not isinstance(r, dict):
            continue
        for k in r:
            if k not in cols:
                cols.append(str(k))
    data = json.dumps(records, sort_keys=True, default=str).encode()
    t = Table(name, "<python>", cols, [dict(r) if isinstance(r, dict) else {} for r in records], list(range(1, len(records) + 1)),
              sha256_bytes(data), "records")
    for i, r in enumerate(records, start=1):
        if not isinstance(r, dict):
            t.malformed[i] = "record is not an object"
        elif any(isinstance(v, (dict, list)) for v in r.values()):
            t.malformed[i] = "record holds nested values that cannot be placed in a cell"
    return t


def load_path(path, *, limits: Limits) -> list[Table]:
    p = Path(path)
    if not p.exists():
        raise InvalidInputError(f"data source not found: {p}")
    if p.stat().st_size > limits.max_file_bytes:
        raise InvalidInputError(f"{p.name}: data file too large")
    raw = p.read_bytes()
    digest = sha256_bytes(raw)
    ext = p.suffix.lower()
    if ext in (".csv", ".tsv", ".txt"):
        return [_csv(p, raw, digest, "\t" if ext == ".tsv" else None)]
    if ext == ".json":
        return _json(p, raw, digest)
    if ext in (".xlsx", ".xlsm"):
        return _xlsx(p, raw, digest, limits)
    if ext in (".xls", ".xlsb", ".ods"):
        raise UnsupportedFormatError(f"{p.name}: {ext} data sources need a conversion adapter")
    raise InvalidInputError(f"{p.name}: unsupported data format {ext!r}")


def _blank(v) -> bool:
    return v is None or str(v).strip() == ""


def _columns(p: Path, header: list, rows: list) -> list[str]:
    """Column names: unnamed columns become ``colN``; trailing unnamed columns empty in every row (Excel's
    ``a,b,,``) are dropped; duplicate names are refused (a value could otherwise be read from the wrong one)."""
    n = len(header)
    while n and _blank(header[n - 1]) and all(len(r) < n or _blank(r[n - 1]) for r in rows):
        n -= 1
    cols = [f"col{j + 1}" if _blank(h) else str(h).strip() for j, h in enumerate(header[:n])]
    if len(set(cols)) != len(cols):
        raise InvalidInputError(f"{p.name}: duplicate column names {cols}")
    return cols


def _csv(p: Path, raw: bytes, digest: str, delim: str | None) -> Table:
    utf16 = raw[:2] in (b"\xff\xfe", b"\xfe\xff")
    encoding = ""
    try:
        text = raw.decode("utf-16" if utf16 else "utf-8-sig")
    except UnicodeDecodeError as exc:
        try:        # not UTF-8: Excel's 'CSV' on Windows writes Windows-1252 ('£', 'é' as one byte each)
            text, encoding = (None, "") if utf16 else (raw.decode("cp1252"), "cp1252")
        except UnicodeDecodeError:
            text = None
        if text is None:
            raise InvalidInputError(f"{p.name}: not UTF-8, UTF-16 or Windows-1252 text ({exc}); re-save it as "
                                    "UTF-8") from exc
    if delim is None:
        try:
            delim = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|").delimiter
        except csv.Error:
            delim = ","
    reader = csv.reader(io.StringIO(text), delimiter=delim)
    rows = list(reader)
    if not rows:
        raise InvalidInputError(f"{p.name}: empty data file")
    h = _csv_header_row(rows)
    header = _columns(p, rows[h], rows[h + 1:])
    t = Table(p.stem, str(p), header, sha256=digest, format="csv" if delim != "\t" else "tsv",
              decimal_comma=delim == ";", stated=_stated([p.stem] + [c for r in rows[:h] for c in r]),
              encoding=encoding)
    for i, r in enumerate(rows[h + 1:], start=h + 2):
        if not any(cell.strip() for cell in r):
            continue
        rec = {}
        for j, col in enumerate(header):
            v = r[j] if j < len(r) else None
            rec[col] = None if v is None or v.strip() == "" else v
        if len(r) > len(header) and any(x.strip() for x in r[len(header):]):
            t.malformed[i] = f"{len(r)} fields for {len(header)} columns: values beyond the header would be lost"
        elif len(r) < len(header):
            t.malformed[i] = f"{len(r)} fields for {len(header)} columns: record is truncated"
        t.rows.append(rec)
        t.lines.append(i)
    return t


def _csv_header_row(rows: list[list[str]]) -> int:
    """Title lines above the header ('ACME LTD', 'Trial balance as at 31/12/2026', blank lines: one text at most
    each) are not the header: it is the first row of two or more names, none a number (a year may be: '2026'), as
    wide as the rows below. The title lines are kept in ``Table.stated``."""
    def filled(r):
        return [v.strip() for v in r if v.strip()]
    h = next((i for i, r in enumerate(rows) if len(filled(r)) > 1), None)
    if not h or not any(filled(r) for r in rows[:h]):
        return 0
    below = [r for r in rows[h + 1:] if filled(r)]
    number = re.compile(r"[-+(]?[$€£¥]?\d[\d.,\s]*\)?-?%?")
    names = filled(rows[h])
    return h if below and all(len(r) <= len(rows[h]) for r in below) and all(
        not number.fullmatch(v) or re.fullmatch(r"(?:19|20)\d\d", v) for v in names) else 0


def _stated(texts) -> str:
    """The file name, title lines and metadata of a source, joined: 'tb_2026 | Trial balance (USD thousands)'."""
    return " | ".join(str(x).strip() for x in texts if not _blank(x))


def _json(p: Path, raw: bytes, digest: str) -> list[Table]:
    try:
        data = json.loads(raw.decode("utf-8-sig"))
    except (ValueError, UnicodeDecodeError) as exc:
        raise InvalidInputError(f"{p.name}: invalid JSON ({exc})") from exc
    if isinstance(data, list):
        t = records_table(p.stem, data)
        t.source, t.sha256, t.format, t.stated = str(p), digest, "json", _stated([p.stem])
        return [t]
    if isinstance(data, dict) and isinstance(data.get("tables"), dict):
        out = []
        meta = _stated([p.stem] + [f"({v})" for k, v in data.items() if re.search(r"unit|scale|currenc|ccy", k, re.I)
                                   and isinstance(v, (str, int)) and not isinstance(v, bool)])   # {"units": "k"}
        for name, recs in data["tables"].items():
            t = records_table(name, recs)
            t.source, t.sha256, t.format, t.stated = str(p), digest, "json", meta
            out.append(t)
        return out
    raise InvalidInputError(f"{p.name}: JSON must be a list of records or {{'tables': {{name: [records]}}}}")


def _header_row(rows, start: int) -> int:
    """Titles above the header (lone texts in column A, then a row of two or more names) are not the header."""
    def lone(r):
        return isinstance(r[0], str) and not any(v not in (None, "") for v in r[1:])
    nxt = next((i for i in range(start, len(rows)) if any(v not in (None, "") for v in rows[i]) and not lone(rows[i])),
               None)
    names = [v for v in rows[nxt] if v not in (None, "")] if nxt is not None and lone(rows[start]) else []
    return nxt if len(names) > 1 and all(isinstance(v, str) for v in names) else start


def _xlsx(p: Path, raw: bytes, digest: str, limits: Limits) -> list[Table]:
    from ..adapters.package import SafePackage
    from ..inventory.cells import scan_xml_safety
    import openpyxl
    pkg = SafePackage(raw, name=p.name, limits=limits)
    scan_xml_safety(pkg)
    wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True, read_only=True)
    out = []
    for ws in wb.worksheets:
        ws.reset_dimensions()       # a stale <dimension> would otherwise silently drop rows
        rows = list(ws.iter_rows(values_only=True))
        start = next((i for i, r in enumerate(rows) if any(v not in (None, "") for v in r)), None)
        if start is None:
            continue
        start = _header_row(rows, start)
        header = _columns(p, rows[start], rows[start + 1:])
        t = Table(f"{p.stem}:{ws.title}", str(p), header, sha256=digest, format="xlsx",
                  stated=_stated([p.stem] + [v for r in rows[:start] for v in r]))
        for i, r in enumerate(rows[start + 1:], start=start + 2):
            if not any(v not in (None, "") for v in r):
                continue
            t.rows.append({h: (r[j] if j < len(r) else None) for j, h in enumerate(header)})
            t.lines.append(i)
        out.append(t)
    wb.close()
    return out
