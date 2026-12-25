"""Independent source re-reader for verification.

Deliberately separate from ``ironxl.adapters.data`` and ``ironxl.mapping.normalize``: the verifier re-reads
every input file itself, checks its hash against the plan, and parses values with its own (documented,
equivalent) rules. A parsing bug in the planner path therefore shows up as a reconciliation mismatch
instead of being silently agreed with.
"""
from __future__ import annotations

import csv
import hashlib
import io
import json
import re
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path

_CURRENCY_CHARS = "$€£¥"
_MONTHS = ("january", "february", "march", "april", "may", "june", "july", "august", "september", "october",
           "november", "december")


def file_sha256(path: str | Path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def read_source(path: str | Path) -> dict[str, list[tuple[int, dict]]]:
    """table name -> [(line, record)]. Names follow the documented convention: CSV/TSV -> file stem,
    JSON list -> stem, JSON {'tables': {...}} -> each key, XLSX -> 'stem:Sheet'."""
    p = Path(path)
    raw = p.read_bytes()
    ext = p.suffix.lower()
    if ext in (".csv", ".tsv", ".txt"):
        text = raw.decode("utf-8-sig")
        first = text.splitlines()[0] if text else ""
        if ext == ".tsv":
            delim = "\t"
        else:
            counts = {d: first.count(d) for d in (",", ";", "\t", "|")}
            delim = max(counts, key=lambda d: (counts[d], d == ","))
        rows = list(csv.reader(io.StringIO(text), delimiter=delim))
        header = [h.strip() for h in rows[0]] if rows else []
        out = []
        for i, r in enumerate(rows[1:], start=2):
            if not any(c.strip() for c in r):
                continue
            out.append((i, {h: (r[j] if j < len(r) and r[j].strip() != "" else None) for j, h in enumerate(header)}))
        return {p.stem: out}
    if ext == ".json":
        data = json.loads(raw.decode("utf-8-sig"))
        if isinstance(data, list):
            return {p.stem: [(i, r if isinstance(r, dict) else {}) for i, r in enumerate(data, start=1)]}
        return {name: [(i, r if isinstance(r, dict) else {}) for i, r in enumerate(recs, start=1)]
                for name, recs in data["tables"].items()}
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True, read_only=True)
        out = {}
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            start = next((i for i, r in enumerate(rows) if any(v not in (None, "") for v in r)), None)
            if start is None:
                continue
            header = [str(v).strip() if v is not None else f"col{j + 1}" for j, v in enumerate(rows[start])]
            recs = []
            for i, r in enumerate(rows[start + 1:], start=start + 2):
                if any(v not in (None, "") for v in r):
                    recs.append((i, {h: (r[j] if j < len(r) else None) for j, h in enumerate(header)}))
            out[f"{p.stem}:{ws.title}"] = recs
        wb.close()
        return out
    raise ValueError(f"unsupported source {p.name}")


def to_decimal(raw) -> tuple[Decimal | None, bool]:
    """(value, ok). None/blank -> (None, True); unparseable -> (None, False)."""
    if raw is None:
        return None, True
    if isinstance(raw, bool):
        return None, False
    if isinstance(raw, int):
        return Decimal(raw), True
    if isinstance(raw, float):
        return (None, True) if raw != raw else (Decimal(repr(raw)), True)
    s = unicodedata.normalize("NFKC", str(raw)).strip()
    if s == "" or s.lower() in ("null", "none", "n/a", "na", "-", "\u2014"):
        return None, True
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1].strip()
    if s.endswith("-") and re.fullmatch(r"[\d.,]+-", s):
        neg, s = True, s[:-1]
    s = "".join(ch for ch in s if ch not in _CURRENCY_CHARS)
    s = re.sub(r"^(USD|EUR|GBP|JPY|CAD|AUD|CHF)\s*|\s*(USD|EUR|GBP|JPY|CAD|AUD|CHF)$", "", s, flags=re.I)
    pct = s.endswith("%")
    if pct:
        s = s[:-1]
    s = s.replace(",", "").replace(" ", "")
    try:
        v = Decimal(s)
    except InvalidOperation:
        return None, False
    if not v.is_finite():
        return None, False
    if pct:
        v = v / 100
    return (-v if neg else v), True


def key_text(v) -> str | None:
    """Case/space/punctuation-insensitive identity text (independent of mapping.normalize)."""
    if v is None:
        return None
    import datetime as dt
    if isinstance(v, (dt.date, dt.datetime)):
        return f"month:{v.month:02d}"
    if isinstance(v, float) and v == int(v):
        v = int(v)
    raw = unicodedata.normalize("NFKC", str(v)).strip().casefold()
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})|(\d{1,2})[-/.](\d{4})", raw)
    if m:
        mo = int(m.group(2) or m.group(3))
        if 1 <= mo <= 12:
            return f"month:{mo:02d}"
    m = re.fullmatch(r"([a-z]+)\.?(?:[\s,.-]+(\d{4}))?", raw)
    if m and len(m.group(1)) >= 3:
        for i, name in enumerate(_MONTHS):
            if name.startswith(m.group(1)):
                return f"month:{i + 1:02d}"
    s = raw.replace("&", " and ")
    s = re.sub(r"[^\w]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s or None


__all__ = ["read_source", "to_decimal", "key_text", "file_sha256"]
