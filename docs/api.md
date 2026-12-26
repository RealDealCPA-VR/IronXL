# Interfaces: Python, CLI, MCP, UI

One engine and policy layer; every interface is a thin wrapper over `ironxl.runtime.api`.

## Python

```python
import ironxl

bundle = ironxl.learn("reference.xlsx", out="report.ixl", examples=["fy2024.xlsx"], policy="strict")
ironxl.inspect("report.ixl")                    # regions, roles, capabilities, evidence, exceptions
ironxl.explain_cell("report.ixl", "TB!C5")      # role, confidence, reason, provenance, pattern

plan = ironxl.plan("report.ixl", data=["tb_2026.csv", "monthly_2026.csv"], period="2026", out="plan.json",
                   history={"2025": ["tb_2025.csv"]})   # data for comparative columns of earlier periods
plan.status            # ready | review | blocked
plan.exceptions        # consolidated exception queue with proposals
plan.ledger            # every source record: mapped | new | quarantined | conflict | aggregated | ignored

ironxl.amend("report.ixl", {"aliases": {"<region-id>": {"Office Rent": "Rent"}}})   # -> new version
ironxl.rollback("report.ixl", 1)                                                    # restore v1 as new version

# recreate = write to a private staging file -> verify independently -> atomic rename only if verified
result = ironxl.recreate(plan, output="recreated.xlsx", workspace="/close/2026")   # strict: review plans refused
draft  = ironxl.recreate(plan, output="draft.xlsx", allow_partial=True)   # published as review, never certified
report = result.report                       # also written to recreated.xlsx.report.json
report.status          # verified | review_required | failed   (failed -> VerificationError, file quarantined)
report.statuses        # {"structural": ..., "semantic": ..., "numerical": ...}; verified only if all three are
report.calc["engines"] # independent engines used: formulas, libreoffice
print(report.human())

ironxl.verify("recreated.xlsx", plan="plan.json", backends=["libreoffice"])   # re-verify any time

from ironxl.runtime.export import export_sanitized
export_sanitized("report.ixl", "template.ixl", level="values")   # data-free template; refuses on any leak

from ironxl.runtime.batch import run_batch
run_batch("batch.json")                      # see "Batch" below

ironxl.diff("reference.xlsx", "recreated.xlsx")
```

Typed errors (`ironxl.errors`): `InvalidInputError` (5), `UnsafeInputError` (3), `UnsupportedFormatError` (3),
`UnsupportedOperationError` (3), `PreconditionError` (3), `PlanIntegrityError` (3: modified, malformed, forged or
out-of-workspace plan), `ReviewRequiredError` (2), `VerificationError` (4).

## Rules (`amend`)

```json
{
  "aliases":         {"<region-id>|*": {"Office Rent": "Rent"}},
  "field_bindings":  {"<region-id>": {"balance": "amount"}},
  "table_bindings":  {"<region-id>": "tb_2026"},
  "region_policies": {"<region-id>": {"expansion": "authorized", "absence": "flag|zero|remove|carryforward",
                                       "duplicates": "conflict|sum",
                                       "source": "none",
                                       "empty": "allowed",
                                       "date_order": "dmy|mdy",
                                       "reclassify": {"<record key>": "<new group>"},
                                       "sections": {"<record key>": "<section region-id>"},
                                       "fields": {"balance": {"null_policy": "flag|zero|default", "default": 0}}}},
  "historical":      {"<region-id>:<field-id>": {"policy": "rollforward|retain|clear"}},
  "role_overrides":  {"Sheet!B7": "assumption"},
  "invariants":      [{"id": "tb-balances", "kind": "zero", "description": "TB nets to zero", "cells": ["Controls!B3"]}],
  "ignore_keys":     ["Grand Total"],
  "ignore_columns":  {"<table>|*": ["Notes", "Budget"]},
  "key_fields":      {"<region-id>": ["group", "key"]}
}
```

Rules are validated (unknown regions, fields, policies and policy values are rejected), merged, versioned and
recorded in history. `"source": "none"` approves a fixed table (rates, tiers) that no data feeds: its values must
stay unchanged. `"empty": "allowed"` approves a region fed by a data table with no records (all its records absent).
`"date_order"` says how the region's data writes numeric dates ("01/07/2026"): `"dmy"` day first, `"mdy"` month
first. It is needed only when no date in the data table settles it (a day above 12, as in "30/06/2027", does);
ISO ("2026-07-01") and month-name ("1 Jul 2026") dates never need it.
`reclassify` approves records moving to another group (a department transfer); it applies only to a group the
region already has, in a region not laid out in group blocks. `sections` says which linked section (for example
Revenue or Expenses) a new record goes into when several could take it.

Rules that contradict each other are refused: one source column bound to two fields of a region, a column both
bound and ignored, a key both aliased and ignored. `table_bindings` names a table by its file name; next period's
file, named the same apart from its years, months or quarters, is taken as the same table. A field's `null_policy`
of `zero` or `default` also covers a field the data does not report at all (a year-to-date file into a full-year
workbook), provided no column of the data could be that field; the verifier re-reads the data to check that.

When the period rolls, a typed number or date outside every region that sits under a relabelled period label (below
it, right of it, or anywhere on a sheet whose title names the period) and that nothing writes would carry last
period's value into this one: the plan goes to review. Supply the value, or approve it as carrying over with
`role_overrides` `{"Sheet!B7": "assumption"}`, which the plan proposes. A date may instead be approved as the period's
date, `{"Sheet!B2": "period_date"}`: it then moves with the period (a year plan: by the years, a month-end staying a
month-end; a quarter or month plan: a month's first or last day becomes the period's, any other day is review). A
date that a period label names ('as at 30 November 2025' beside 30/11/2025) is one without approval. No other
`role_overrides` value is accepted. A schedule's numbering (1, 2, 3 … down a
column) is exempt. Units and currency a source states outside its columns (a title line, its file name, JSON
metadata such as `{"units": "thousands"}`) apply to every column that states none; a mismatch is review.

## CLI

`python -m ironxl ...` runs the same command.

```bash
ironxl learn reference.xlsx --out report.ixl [--examples fy2024.xlsx] [--rules rules.json]
ironxl inspect report.ixl [--cell "TB!C5"]    # always JSON (--json is accepted)
ironxl plan report.ixl --data tb.csv monthly.csv --period 2026 --out plan.json [--history 2025=tb_2025.csv]
ironxl recreate plan.json --out recreated.xlsx [--allow-partial] [--workspace DIR] [--backend libreoffice]
ironxl verify recreated.xlsx --plan plan.json [--report report.json] [--backend formulas] [--json]
ironxl export report.ixl --out template.ixl [--level values|labels]
ironxl batch batch.json [--concurrency 8]
ironxl diff reference.xlsx recreated.xlsx --json
ironxl amend report.ixl --rules approved-rules.json
ironxl rollback report.ixl --to 1
ironxl capabilities
ironxl ui            # local Learn / Recreate / Results app
ironxl mcp           # MCP server on stdio
```

`--period` is a year (`2026`, `FY2026`, `FY26`), a quarter (`Q1 2026`, `2026-Q1`, `2026Q1`, `Q1-26`) or a month
(`Dec 2026`, `December 2026`, `Dec2026`, `Dec-26`, `2026-12`, `12/2026`).
- **Matching grain:** give it at the grain of the workbook's own labels. A workbook titled "Sales commission Q4 2025"
  needs a quarter. With a year it is left unchanged, for review.
- **Series:** labels that form a series (one sheet per month, Q1–Q4 columns, "Jul 2024 - Jun 2025") move by the
  period's step in their own unit.

| Exit | Meaning |
|---|---|
| 0 | verified success (or command succeeded) |
| 2 | unresolved review |
| 3 | unsupported / unsafe operation |
| 4 | verification failure |
| 5 | I/O or invalid input |

## Batch

```json
{
  "out": "out", "concurrency": 8, "atomic": false,
  "jobs": [
    {"id": "acme-2026",   "blueprint": "acme.ixl",   "data": ["acme/tb.csv"], "period": "2026",
     "history": {"2025": ["acme/tb_2025.csv"]}},
    {"id": "globex-2026", "blueprint": "globex.ixl", "data": ["globex/tb.csv"], "period": "2026",
     "allow_partial": true}
  ]
}
```

Results are routed to `out/verified/`, `out/review/` (drafts, only with `allow_partial`) and `out/rejected/<job>/`
(with `reason.txt` and evidence). A job's key hashes its blueprint and input bytes, parameters and engine version;
a re-run skips jobs whose key is unchanged and whose routed output still has the recorded hash. The journal
(`out/.ironxl-batch/journal.jsonl`) is fsync'd after every job, so an interrupted batch resumes. With
`"atomic": true` nothing is published unless every job verifies. All paths must stay inside the manifest's
`workspace` (default: the manifest's directory). An input that cannot be read rejects only its own job.
`ironxl batch` exits 4 if any job failed (verification failure, blocked plan, unreadable input, error), else 2 if
any job needs review (a draft in `review/`, or rejected only because it needs review and does not allow partial
results), else 0.

## MCP

`ironxl mcp` (or `ironxl-mcp`) speaks JSON-RPC 2.0 over stdio. Tools: `ironxl_learn`, `ironxl_inspect`,
`ironxl_plan`, `ironxl_recreate` (recreates and verifies), `ironxl_verify`, `ironxl_diff`, `ironxl_amend`.
Paths resolve inside `IRONXL_WORKSPACE`, including the blueprint and input paths recorded inside a plan.
`ironxl_plan` accepts `history` (`{"2025": ["tb_2025.csv"]}`).

```json
{"mcpServers": {"ironxl": {"command": "ironxl", "args": ["mcp"], "env": {"IRONXL_WORKSPACE": "/path/to/close"}}}}
```

## UI

`ironxl ui` opens `http://127.0.0.1:8765` with three screens: **Learn** (regions, fields, policies, capabilities),
**Recreate** (data upload, dry-run plan, exception queue) and **Results** (status, checks, evidence download).
No success state is ever shown for an unverified run. Every plan runs in its own `jobs/<id>/` directory; nothing
is overwritten. `POST /api/plan` takes `blueprint`, `data` and optional `period` and `history`
(`{"2025": ["tb_2025.csv"]}`, uploaded names). A malformed request (not JSON, a field missing or of the wrong
type) gets HTTP 400 with an `invalid_input` error.
