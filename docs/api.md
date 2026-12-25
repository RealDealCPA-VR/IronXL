# Interfaces: Python, CLI, MCP, UI

One engine and policy layer; every interface is a thin wrapper over `ironxl.runtime.api`.

## Python

```python
import ironxl

bundle = ironxl.learn("reference.xlsx", out="report.ixl", examples=["fy2024.xlsx"], policy="strict")
ironxl.inspect("report.ixl")                    # regions, roles, capabilities, evidence, exceptions
ironxl.explain_cell("report.ixl", "TB!C5")      # role, confidence, reason, provenance, pattern

plan = ironxl.plan("report.ixl", data=["tb_2026.csv", "monthly_2026.csv"], period="2026", out="plan.json")
plan.status            # ready | review | blocked
plan.exceptions        # consolidated exception queue with proposals
plan.ledger            # every source record: mapped | new | quarantined | conflict | aggregated | ignored

ironxl.amend("report.ixl", {"aliases": {"<region-id>": {"Office Rent": "Rent"}}})   # -> new version
ironxl.rollback("report.ixl", 1)                                                    # restore v1 as new version

result = ironxl.recreate(plan, output="recreated.xlsx")         # strict: refuses a plan that needs review
draft  = ironxl.recreate(plan, output="draft.xlsx", allow_partial=True)   # marked incomplete, never certified
report = ironxl.verify(result, report_out="recreated.report.json")
report.status          # verified | review_required | failed
print(report.human())

ironxl.diff("reference.xlsx", "recreated.xlsx")
```

Typed errors (`ironxl.errors`): `InvalidInputError` (5), `UnsafeInputError` (5), `UnsupportedFormatError` (3),
`UnsupportedOperationError` (3), `PreconditionError` (3), `ReviewRequiredError` (2), `VerificationError` (4).

## Rules (`amend`)

```json
{
  "aliases":         {"<region-id>|*": {"Office Rent": "Rent"}},
  "field_bindings":  {"<region-id>": {"balance": "amount"}},
  "table_bindings":  {"<region-id>": "tb_2026"},
  "region_policies": {"<region-id>": {"expansion": "authorized", "absence": "flag|zero|remove|carryforward",
                                       "duplicates": "conflict|sum",
                                       "fields": {"balance": {"null_policy": "flag|zero|default", "default": 0}}}},
  "historical":      {"<region-id>:<field-id>": {"policy": "rollforward|retain|clear"}},
  "role_overrides":  {"Sheet!B7": "assumption"},
  "invariants":      [{"id": "tb-balances", "kind": "zero", "description": "TB nets to zero", "cells": ["Controls!B3"]}],
  "ignore_keys":     ["Grand Total"]
}
```

Rules are validated (unknown regions/fields/policy values are rejected), merged, versioned and recorded in history.

## CLI

```bash
ironxl learn reference.xlsx --out report.ixl [--examples fy2024.xlsx] [--rules rules.json]
ironxl inspect report.ixl [--json] [--cell "TB!C5"]
ironxl plan report.ixl --data tb.csv monthly.csv --period 2026 --out plan.json
ironxl recreate plan.json --out recreated.xlsx [--allow-partial] [--verify]
ironxl verify recreated.xlsx --plan plan.json [--report report.json] [--json]
ironxl diff reference.xlsx recreated.xlsx --json
ironxl amend report.ixl --rules approved-rules.json
ironxl rollback report.ixl --to 1
ironxl capabilities
ironxl ui            # local Learn / Recreate / Results app
ironxl mcp           # MCP server on stdio
```

| Exit | Meaning |
|---|---|
| 0 | verified success (or command succeeded) |
| 2 | unresolved review |
| 3 | unsupported / unsafe operation |
| 4 | verification failure |
| 5 | I/O or invalid input |

## MCP

`ironxl mcp` (or `ironxl-mcp`) speaks JSON-RPC 2.0 over stdio. Tools: `ironxl_learn`, `ironxl_inspect`,
`ironxl_plan`, `ironxl_recreate` (recreates and verifies), `ironxl_verify`, `ironxl_diff`, `ironxl_amend`.
Paths resolve inside `IRONXL_WORKSPACE`.

```json
{"mcpServers": {"ironxl": {"command": "ironxl", "args": ["mcp"], "env": {"IRONXL_WORKSPACE": "/path/to/close"}}}}
```

## UI

`ironxl ui` opens `http://127.0.0.1:8765` with three screens: **Learn** (regions, fields, policies, capabilities),
**Recreate** (data upload, dry-run plan, exception queue) and **Results** (status, checks, evidence download).
No success state is ever shown for an unverified run.
