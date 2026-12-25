"""Typed, versioned intermediate representation (blueprint, plan, report).

All IR objects are dataclasses that serialise to canonical JSON (sorted keys, no floats where
exactness matters - monetary values travel as decimal strings). ``from_dict`` reconstructs nested
dataclasses from type hints so that a blueprint written by one run loads identically in another.
"""
from __future__ import annotations

import dataclasses
import hashlib
import json
import sys
import types
import typing
from dataclasses import dataclass, field
from typing import Any, Optional

BLUEPRINT_SCHEMA = "ironxl.blueprint/1"
PLAN_SCHEMA = "ironxl.plan/1"
REPORT_SCHEMA = "ironxl.report/1"

# --- cell roles (PRD FR-02) ------------------------------------------------------------------
ROLES = (
    "input", "historical", "constant", "assumption",
    "formula", "summary", "control", "external_ref",
    "header", "section_title", "period_axis", "row_key", "spacer", "template_blank",
    "missing", "protected", "ambiguous", "label",
)

CAP_EDITABLE = "editable"
CAP_PRESERVE = "preserve-only"
CAP_UNSUPPORTED = "unsupported"
CAP_BACKEND = "requires-backend"


def canonical_json(obj: Any) -> str:
    return json.dumps(to_jsonable(obj), sort_keys=True, separators=(",", ":"), ensure_ascii=False)


def pretty_json(obj: Any) -> str:
    return json.dumps(to_jsonable(obj), sort_keys=True, indent=2, ensure_ascii=False)


def content_hash(obj: Any, *, exclude: tuple[str, ...] = ()) -> str:
    h = hashlib.sha256()
    for piece in iter_canonical_json(obj, exclude=exclude):
        h.update(piece.encode())
    return h.hexdigest()


_ENCODER = json.JSONEncoder(sort_keys=True, separators=(",", ":"), ensure_ascii=False)


def _dumps(obj) -> str:
    # one prebuilt encoder: json.dumps(..., sort_keys=...) constructs a new encoder on every call
    return _ENCODER.encode(obj)


_STREAM_MIN = 256      # lists at least this long are streamed element by element
_enc_str = json.encoder.encode_basestring            # what a JSONEncoder(ensure_ascii=False) uses for str
_INF, _NINF = float("inf"), float("-inf")
_FAST: dict[type, tuple] = {}


def _encode(v) -> str:
    """Canonical JSON of one value; equals ``_dumps(to_jsonable(v))``."""
    t = type(v)
    if t in _FAST or (dataclasses.is_dataclass(v) and not isinstance(v, type)):
        return _encode_record(v)
    return _dumps(to_jsonable(v))


def _encode_record(obj) -> str:
    """A dataclass instance written field by field in sorted key order: the same text as
    ``_dumps(to_jsonable(obj))`` without building a dict per record (a blueprint has one per cell)."""
    t = type(obj)
    spec = _FAST.get(t)
    if spec is None:
        names = sorted(_field_names(t))
        spec = _FAST[t] = tuple((("{" if i == 0 else ",") + _dumps(n) + ":", n) for i, n in enumerate(names))
    if not spec:
        return "{}"
    parts = []
    for prefix, n in spec:
        v = getattr(obj, n)
        tv = type(v)
        if tv is str:
            enc = _enc_str(v)
        elif v is None:
            enc = "null"
        elif tv is int:
            enc = int.__repr__(v)
        elif tv is float:
            enc = float.__repr__(v) if v == v and v != _INF and v != _NINF else _enc_str(str(v))
        elif tv is bool:
            enc = "true" if v else "false"
        elif tv is list and not v:
            enc = "[]"
        else:
            enc = _encode(v)
        parts.append(prefix)
        parts.append(enc)
    parts.append("}")
    return "".join(parts)


def iter_canonical_json(obj: Any, *, exclude: tuple[str, ...] = ()):
    """Yield the canonical JSON of ``obj`` in pieces: ``"".join(...)`` equals
    ``json.dumps(to_jsonable(obj), sort_keys=True, separators=(",", ":"), ensure_ascii=False)`` (with the
    top-level ``exclude`` keys dropped), without ever building the whole document or its dict tree.
    A million-cell blueprint would otherwise need gigabytes of transient objects to save or hash."""
    t = type(obj)
    if t in _FIELD_NAMES or (dataclasses.is_dataclass(obj) and not isinstance(obj, type)):
        items = [(n, getattr(obj, n)) for n in _field_names(t) if n not in exclude]
    elif isinstance(obj, dict):
        items = [(str(k), v) for k, v in obj.items()]
        items = list({k: v for k, v in items if k not in exclude}.items())
    elif isinstance(obj, (list, tuple)) and len(obj) >= _STREAM_MIN:
        yield "["
        first = True
        for v in obj:
            piece = None if _has_big_list(v) else _encode(v)
            if piece is None:
                if not first:
                    yield ","
                yield from iter_canonical_json(v)
            else:
                yield piece if first else "," + piece
            first = False
        yield "]"
        return
    else:
        yield _dumps(to_jsonable(obj))
        return
    items.sort(key=lambda kv: kv[0])
    yield "{"
    for i, (k, v) in enumerate(items):
        yield ("," if i else "") + _dumps(k) + ":"
        if (isinstance(v, (list, tuple)) and len(v) >= _STREAM_MIN) or _has_big_list(v):
            yield from iter_canonical_json(v)
        else:
            yield _encode(v)
    yield "}"


_LIST_FIELDS: dict[type, tuple[str, ...]] = {}


def _has_big_list(v) -> bool:
    """A dataclass element holding a long list is itself streamed (e.g. a region's rows)."""
    t = type(v)
    names = _LIST_FIELDS.get(t)
    if names is None:
        if not (dataclasses.is_dataclass(v) and not isinstance(v, type)):
            return False
        hints = typing.get_type_hints(t)
        names = _LIST_FIELDS[t] = tuple(n for n in _field_names(t)
                                        if typing.get_origin(hints.get(n)) in (list, tuple))
    for n in names:
        x = getattr(v, n)
        if isinstance(x, (list, tuple)) and len(x) >= _STREAM_MIN:
            return True
    return False


_SCALARS = (str, int, bool, type(None))
_FIELD_NAMES: dict[type, tuple[str, ...]] = {}


def _field_names(cls) -> tuple[str, ...]:
    names = _FIELD_NAMES.get(cls)
    if names is None:
        names = _FIELD_NAMES[cls] = tuple(f.name for f in dataclasses.fields(cls))
    return names


def to_jsonable(obj: Any) -> Any:
    # exact-type fast path first: a blueprint holds millions of plain strings and ints
    t = type(obj)
    if t in _SCALARS:
        return obj
    if t is list or t is tuple:
        return [to_jsonable(v) for v in obj]
    if t is dict:
        return {str(k): to_jsonable(v) for k, v in obj.items()}
    if t in _FIELD_NAMES or (dataclasses.is_dataclass(obj) and not isinstance(obj, type)):
        out = {}
        for n in _field_names(t):
            v = getattr(obj, n)
            out[n] = v if type(v) in _SCALARS else to_jsonable(v)
        return out
    if isinstance(obj, dict):
        return {str(k): to_jsonable(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [to_jsonable(v) for v in obj]
    if isinstance(obj, float):
        return obj if obj == obj and obj not in (float("inf"), float("-inf")) else str(obj)
    if hasattr(obj, "isoformat"):
        return obj.isoformat()
    if obj.__class__.__name__ == "Decimal":
        return str(obj)
    if obj.__class__.__name__ == "ExcelError":
        return {"error": str(obj)}
    return obj


# Decoders are compiled once per class from its type hints (resolving hints per object dominated
# bundle loading: ~30 s per 100k cells).
_DECODERS: dict[type, tuple] = {}


def _identity(v):
    return v


def _compile(tp):
    origin = typing.get_origin(tp)
    args = typing.get_args(tp)
    if origin in (typing.Union, types.UnionType):
        non_none = [a for a in args if a is not type(None)]
        if len(non_none) == 1:
            return _compile(non_none[0])
        return _identity
    if dataclasses.is_dataclass(tp):
        return lambda v, _c=tp: from_dict(_c, v)
    if origin in (list, tuple) and args:
        inner = _compile(args[0])
        if inner is _identity:
            f = lambda v: list(v) if v is not None else None  # noqa: E731
            f._plain_list = True
            return f
        return lambda v, _f=inner: [None if x is None else _f(x) for x in v] if v is not None else None
    if origin is dict and len(args) == 2:
        inner = _compile(args[1])
        if inner is _identity:
            return _identity
        return lambda v, _f=inner: {k: (None if x is None else _f(x)) for k, x in v.items()} if v is not None else None
    return _identity


def _decoder(cls):
    d = _DECODERS.get(cls)
    if d is None:
        hints = typing.get_type_hints(cls)
        d = _DECODERS[cls] = tuple((f.name, _compile(hints[f.name])) for f in dataclasses.fields(cls))
    return d


_FLAT: dict[type, frozenset | None] = {}


def from_dict(cls, data):
    """Rebuild a dataclass (recursively) from plain JSON data using its type hints."""
    if data is None:
        return None
    flat = _FLAT.get(cls, False)
    if flat is False:
        dec = _decoder(cls)
        # classes whose fields need no conversion (scalars, plain lists/dicts) are built directly
        flat = _FLAT[cls] = frozenset(n for n, _d in dec) if all(
            d is _identity or getattr(d, "_plain_list", False) for _n, d in dec) else None
    if flat is not None:
        # lists are copied, as the general path does, so the record never aliases the caller's data
        return cls(**{k: (list(v) if type(v) is list else v) for k, v in data.items() if k in flat})
    kwargs = {}
    for name, dec in _decoder(cls):
        if name in data:
            v = data[name]
            kwargs[name] = None if v is None else dec(v)
    return cls(**kwargs)


def _coerce(tp, value):
    return None if value is None else _compile(tp)(value)


# --- blueprint ---------------------------------------------------------------------------------
@dataclass
class Evidence:
    kind: str                 # e.g. "formula_pattern", "style_boundary", "label_keyword", "rule"
    detail: str
    weight: float = 1.0


# CellRecord fields whose values repeat across a whole region (sheet names, roles, reasons, region ids,
# R1C1 patterns): interned so a million records share one copy of each instead of a million.
_INTERNED = ("sheet", "kind", "role", "reason", "pattern", "number_format", "region_id", "provenance")


@dataclass(slots=True)
class CellRecord:
    sheet: str
    ref: str
    row: int
    col: int
    kind: str                 # n | s | b | e | d | f (formula) | blank (styled/merged/referenced)
    role: str = "ambiguous"
    tags: list[str] = field(default_factory=list)
    confidence: float = 0.0
    reason: str = ""
    formula: Optional[str] = None
    pattern: Optional[str] = None         # R1C1 canonical form for formulas
    number_format: Optional[str] = None
    style_id: Optional[int] = None
    region_id: Optional[str] = None
    value: Any = None                     # data-bearing; stripped in sanitized exports
    cached: Any = None                    # cached formula result (data-bearing)
    provenance: str = "inferred"          # inferred | rule | fact

    def __post_init__(self):
        for name in _INTERNED:
            v = getattr(self, name)
            if type(v) is str:
                setattr(self, name, sys.intern(v))
        if self.tags:
            self.tags = [sys.intern(t) if type(t) is str else t for t in self.tags]


@dataclass
class FieldSpec:
    id: str
    col: int
    header: Optional[str] = None
    role: str = "input"        # key | group | input | link | formula | label | historical
    dtype: str = "number"      # number | text | date | bool | mixed
    number_format: Optional[str] = None
    pattern: Optional[str] = None          # R1C1 pattern (formula fields)
    link_sheet: Optional[str] = None       # link fields: referenced sheet/column/sign
    link_col: Optional[int] = None
    link_sign: int = 1
    period: Optional[str] = None
    unit: Optional[str] = None
    sign_convention: str = "as_is"
    required: bool = True
    null_policy: str = "flag"              # flag | zero | default
    default: Any = None


@dataclass
class RegionRow:
    row: int
    key: str
    group: Optional[str] = None


@dataclass
class SummaryCell:
    row: int
    col: int
    formula: str
    kind: str = "total"        # total | subtotal | derived


@dataclass
class Region:
    id: str
    sheet: str
    kind: str                  # records | mirror | computed
    first_row: int
    last_row: int
    key_col: int
    col_lo: int
    col_hi: int
    header_row: Optional[int] = None
    title: Optional[str] = None
    fields: list[FieldSpec] = field(default_factory=list)
    rows: list[RegionRow] = field(default_factory=list)
    group_field: Optional[str] = None
    summaries: list[SummaryCell] = field(default_factory=list)
    source_region: Optional[str] = None    # mirror regions: the records region they follow
    filter_values: list[str] = field(default_factory=list)   # mirror: group values mirrored
    expansion: str = "proposed"            # none | proposed | authorized
    absence: str = "flag"                  # flag | zero | remove | carryforward
    confidence: float = 0.0
    evidence: list[Evidence] = field(default_factory=list)
    exemplar_row: Optional[int] = None
    semantic: dict = field(default_factory=dict)     # entity/account-type/metric tags


@dataclass
class Capability:
    feature: str
    count: int
    status: str
    note: str = ""
    parts: list[str] = field(default_factory=list)


@dataclass
class SheetModel:
    name: str
    index: int
    state: str
    part: Optional[str]
    kind: str
    max_row: int = 0
    max_col: int = 0
    cell_count: int = 0
    formula_count: int = 0
    merged: list[str] = field(default_factory=list)
    protected: bool = False
    has_comments: bool = False
    has_drawing: bool = False


@dataclass
class DefinedName:
    name: str
    text: str
    scope: Optional[str] = None
    hidden: bool = False


@dataclass
class Invariant:
    id: str
    kind: str                  # zero | equals | source_sum
    description: str
    cells: list[str] = field(default_factory=list)     # "Sheet!A1" style
    tolerance: str = "0.005"
    status: str = "inferred"   # inferred | confirmed
    region_id: Optional[str] = None
    field_id: Optional[str] = None


@dataclass
class PeriodInfo:
    reference: Optional[str] = None       # e.g. "2025"
    prior: Optional[str] = None
    cells: list[str] = field(default_factory=list)      # label cells carrying period tokens
    confidence: float = 0.0


@dataclass
class Rules:
    aliases: dict[str, dict[str, str]] = field(default_factory=dict)          # region_id|"*" -> {source key: target key}
    field_bindings: dict[str, dict[str, str]] = field(default_factory=dict)   # region_id -> {field_id: source column}
    table_bindings: dict[str, str] = field(default_factory=dict)              # region_id -> source table name
    region_policies: dict[str, dict[str, Any]] = field(default_factory=dict)  # region_id -> {expansion, absence, ...}
    role_overrides: dict[str, str] = field(default_factory=dict)              # "Sheet!A1" -> role
    historical: dict[str, dict[str, Any]] = field(default_factory=dict)       # "Sheet!col" -> {policy}
    invariants: list[Invariant] = field(default_factory=list)
    ignore_keys: list[str] = field(default_factory=list)
    ignore_columns: dict[str, list[str]] = field(default_factory=dict)        # table name|"*" -> columns excluded
    key_fields: dict[str, list[str]] = field(default_factory=dict)            # region_id -> identity field ids


@dataclass
class VersionEntry:
    version: int
    semantic_hash: str
    note: str = ""
    created: str = ""


@dataclass
class SourceInfo:
    file_name: str
    sha256: str
    format: str
    size: int
    part_count: int = 0


@dataclass
class Blueprint:
    schema_version: str = BLUEPRINT_SCHEMA
    blueprint_id: str = ""
    version: int = 1
    parent_version: Optional[int] = None
    semantic_hash: str = ""
    created: str = ""
    engine: str = ""
    policy: str = "strict"
    exportable: bool = False
    sensitivity: dict = field(default_factory=dict)
    source: Optional[SourceInfo] = None
    capabilities: list[Capability] = field(default_factory=list)
    sheets: list[SheetModel] = field(default_factory=list)
    names: list[DefinedName] = field(default_factory=list)
    cells: list[CellRecord] = field(default_factory=list)
    regions: list[Region] = field(default_factory=list)
    period: PeriodInfo = field(default_factory=PeriodInfo)
    invariants: list[Invariant] = field(default_factory=list)
    rules: Rules = field(default_factory=Rules)
    formula_stats: dict = field(default_factory=dict)
    exceptions: list[dict] = field(default_factory=list)
    history: list[VersionEntry] = field(default_factory=list)

    VOLATILE_FIELDS = ("created", "history", "semantic_hash", "blueprint_id")

    def region(self, rid: str) -> Region:
        for r in self.regions:
            if r.id == rid:
                return r
        raise KeyError(rid)

    def compute_semantic_hash(self) -> str:
        return content_hash(self, exclude=self.VOLATILE_FIELDS)


# --- plan ----------------------------------------------------------------------------------------
@dataclass
class PlanException:
    id: str
    severity: str              # blocking | review | info
    kind: str                  # missing_input | new_unmapped | conflict | ambiguous | unsupported | ...
    message: str
    refs: list[str] = field(default_factory=list)
    proposal: Optional[dict] = None
    region_id: Optional[str] = None


@dataclass
class LedgerEntry:
    table: str
    line: int                  # 1-based data row in the source table
    key: Optional[str]
    status: str                # mapped | inserted | quarantined | conflict | duplicate | ignored | aggregated
    region_id: Optional[str] = None
    target_key: Optional[str] = None
    via: Optional[str] = None  # binding | exact | alias | fuzzy | group
    values: dict = field(default_factory=dict)
    note: str = ""


@dataclass
class Binding:
    region_id: str
    table: str
    key_column: str
    field_map: dict[str, str] = field(default_factory=dict)       # field id -> source column
    group_column: Optional[str] = None
    confidence: float = 0.0
    evidence: list[str] = field(default_factory=list)
    key_columns: dict[str, str] = field(default_factory=dict)     # identity field id -> source column
    identity: list[str] = field(default_factory=list)             # identity field ids, in order
    period: Optional[str] = None                                  # data period this binding feeds


@dataclass
class Plan:
    schema_version: str = PLAN_SCHEMA
    plan_id: str = ""
    created: str = ""
    engine: str = ""
    policy: str = "strict"
    status: str = "ready"      # ready | review | blocked
    blueprint_path: str = ""
    blueprint_id: str = ""
    blueprint_version: int = 1
    blueprint_sha256: str = ""
    reference_sha256: str = ""
    params: dict = field(default_factory=dict)
    inputs: list[dict] = field(default_factory=list)
    bindings: list[Binding] = field(default_factory=list)
    ledger: list[LedgerEntry] = field(default_factory=list)
    operations: list[dict] = field(default_factory=list)
    exceptions: list[PlanException] = field(default_factory=list)
    incomplete: list[str] = field(default_factory=list)
    expected: dict = field(default_factory=dict)
    row_maps: dict = field(default_factory=dict)     # sheet -> list of [old_row, new_row|None]
    content_sha256: str = ""   # seal over every field except created/plan_id/content_sha256

    VOLATILE_FIELDS = ("created", "plan_id", "content_sha256")


@dataclass
class Check:
    id: str
    name: str
    status: str                # pass | fail | warn | skip
    detail: str = ""
    items: list = field(default_factory=list)


@dataclass
class Report:
    schema_version: str = REPORT_SCHEMA
    run_id: str = ""
    status: str = "failed"     # verified | review_required | failed
    created: str = ""
    engine: str = ""
    output_path: str = ""
    output_sha256: str = ""
    reference_sha256: str = ""
    plan_id: str = ""
    blueprint_id: str = ""
    blueprint_version: int = 0
    calc: dict = field(default_factory=dict)
    statuses: dict = field(default_factory=dict)   # structural | numerical | semantic -> verified/review/failed
    checks: list[Check] = field(default_factory=list)
    summary: dict = field(default_factory=dict)
    exceptions: list[dict] = field(default_factory=list)
    lineage: list[dict] = field(default_factory=list)

    def human(self) -> str:
        icon = {"verified": "VERIFIED", "review_required": "REVIEW REQUIRED", "failed": "FAILED"}[self.status]
        lines = [f"IronXL verification: {icon}", f"  output: {self.output_path}"]
        if self.statuses:
            lines.append("  " + " | ".join(f"{k} {v}" for k, v in self.statuses.items()))
        s = self.summary
        if s:
            lines.append("  mapped {mapped} | inserted {inserted} | missing {missing} | quarantined {quarantined} | "
                         "conflicts {conflicts}".format(**{k: s.get(k, 0) for k in
                                                           ("mapped", "inserted", "missing", "quarantined",
                                                            "conflicts")}))
            lines.append(f"  formulas changed {s.get('formulas_changed', 0)} | rows inserted "
                         f"{s.get('rows_inserted', 0)} | rows removed {s.get('rows_removed', 0)}")
        c = self.calc
        if c:
            lines.append(f"  calculation: {c.get('status')} via {c.get('engine')} "
                         f"({c.get('evaluated', 0)} evaluated, {c.get('unverifiable', 0)} unverifiable)")
        for ch in self.checks:
            mark = {"pass": "ok  ", "fail": "FAIL", "warn": "warn", "skip": "skip"}[ch.status]
            lines.append(f"  [{mark}] {ch.name}: {ch.detail}")
        for ex in self.exceptions[:20]:
            lines.append(f"  ! {ex.get('severity')}: {ex.get('message')}")
        if len(self.exceptions) > 20:
            lines.append(f"  ... {len(self.exceptions) - 20} more exceptions")
        return "\n".join(lines)
