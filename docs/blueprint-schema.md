# Blueprint, plan and report schemas

All IR is defined as typed dataclasses in `ironxl/ir/schema.py` and serialised as canonical JSON
(sorted keys; monetary values as decimal strings). Schema ids: `ironxl.blueprint/1`, `ironxl.plan/1`,
`ironxl.report/1`, bundle `ironxl.bundle/1`.

## Bundle (`.ixl`)

| Entry | Content |
|---|---|
| `manifest.json` | schema, blueprint id, version, semantic hash, reference sha256, `exportable`, data-bearing parts, history versions |
| `blueprint.json` | the current `Blueprint` |
| `reference/workbook.xlsx` | byte-exact reference package (**data-bearing**) |
| `history/v<N>.json` | every previous version, for rollback |

## Blueprint

| Field | Meaning |
|---|---|
| `blueprint_id`, `version`, `parent_version`, `semantic_hash`, `history` | identity and lineage. `semantic_hash` excludes volatile metadata (`created`, `history`) so identical inputs give identical hashes |
| `source` | file name, sha256, format, size, part count |
| `capabilities[]` | per-feature `editable / preserve-only / unsupported / requires-backend` with counts and parts |
| `sheets[]` | name, index, visibility, part, extents, merges, protection |
| `names[]` | defined names with scope |
| `cells[]` | sparse inventory: kind, role, tags, confidence, reason, provenance (`inferred/rule`), formula + R1C1 pattern, number format, region id, value/cached (data-bearing) |
| `regions[]` | id, sheet, kind (`records/mirror/computed`), rows, key column, fields (role, header, dtype, unit, period, link target/sign, null policy), rows with keys/groups, summaries, source region + filter (mirrors), `expansion`, `absence`, confidence, evidence |
| `period` | reference period, prior period, label cells carrying period tokens |
| `invariants[]` | inferred or confirmed controls (`zero`, `true`) with tolerance |
| `rules` | approved aliases, bindings, policies, role overrides, historical policies, invariants |
| `formula_stats` | counts, functions, unsupported functions, repeated patterns, cycles, oracle self-check vs cached values |
| `exceptions[]` | learn-time findings (ambiguous cells, broken relationships, calc coverage, circularity) |

### Cell roles

`input`, `historical`, `constant`, `assumption`, `formula`, `summary`, `control`, `external_ref`, `header`,
`section_title`, `period_axis`, `row_key`, `label`, `spacer`, `template_blank`, `missing`, `ambiguous`
(plus tags such as `protected`, `period`, `link`, `unit:USD`, `account:expense`).

## Plan

`plan_id` (content hash), `status` (`ready/review/blocked`), blueprint id/version/sha256, reference sha256, `params`,
`inputs[]` (name, source, sha256, columns, rows), `bindings[]` (table → region with key/group/field map, confidence,
evidence), `ledger[]` (one entry per source record), ordered `operations[]`, `exceptions[]` (severity, kind, message,
refs, proposal), `incomplete[]` (missing cells and every dependent output), `expected` (region sums as decimals,
written cells, row counts, missing cells), `row_maps`.

Operations: `insert_rows` (bottom-up, reference coordinates, exemplar row, membership extensions), `delete_rows`,
`set_value` (final coordinates; `number` as decimal string, `text`, `bool`, `blank`; reason; lineage),
`fill_formula` (repeat the pattern of the exemplar at final row `from_row`, or, when the plan deletes that row,
of the row at reference row `from_reference_row`, copied when the new row is made), `link_formula` (retarget a
mirror link).

## Report

`status` (`verified/review_required/failed`), run id, output/reference sha256, plan and blueprint ids, `calc`
(engine, status, evaluated, unverifiable, mismatches), `checks[]`, `summary`, `exceptions[]`, `lineage[]`
(cell ← table:line:raw value). `Report.human()` renders the concise summary.
