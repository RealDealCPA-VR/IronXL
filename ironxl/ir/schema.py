"""Typed, versioned intermediate representation (blueprint, plan, report).

All IR objects are dataclasses that serialise to canonical JSON (sorted keys, no floats where
exactness matters - monetary values travel as decimal strings). ``from_dict`` reconstructs nested
dataclasses from type hints so that a blueprint written by one run loads identically in another.
"""
from __future__ import annotations

import dataclasses
import hashlib
import json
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
    data = to_jsonable(obj)
    if isinstance(data, dict) and exclude:
        data = {k: v for k, v in data.items() if k not in exclude}
    return hashlib.sha256(json.dumps(data, sort_keys=True, separators=(",", ":"),
                                     ensure_ascii=False).encode()).hexdigest()


def to_jsonable(obj: Any) -> Any:
    if dataclasses.is_dataclass(obj) and not isinstance(obj, type):
        return {f.name: to_jsonable(getattr(obj, f.name)) for f in dataclasses.fields(obj)}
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


def from_dict(cls, data):
    """Rebuild a dataclass (recursively) from plain JSON data using its type hints."""
    if data is None:
        return None
    hints = typing.get_type_hints(cls)
    kwargs = {}
    for f in dataclasses.fields(cls):
        if f.name not in data:
            continue
        kwargs[f.name] = _coerce(hints[f.name], data[f.name])
    return cls(**kwargs)


def _coerce(tp, value):
    if value is None:
        return None
    origin = typing.get_origin(tp)
    args = typing.get_args(tp)
    if origin in (typing.Union, types.UnionType):
        non_none = [a for a in args if a is not type(None)]
        if len(non_none) == 1:
            return _coerce(non_none[0], value)
        return value
    if dataclasses.is_dataclass(tp):
        return from_dict(tp, value)
    if origin in (list, tuple) and args:
        return [_coerce(args[0], v) for v in value]
    if origin is dict and len(args) == 2:
        return {k: _coerce(args[1], v) for k, v in value.items()}
    return value


# --- blueprint ---------------------------------------------------------------------------------
@dataclass
class Evidence:
    kind: str                 # e.g. "formula_pattern", "style_boundary", "label_keyword", "rule"
    detail: str
    weight: float = 1.0


@dataclass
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
