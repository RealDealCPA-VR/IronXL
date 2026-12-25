# Architecture

```
Reference workbook(s)                New data sources (CSV/TSV/JSON/XLSX/records)
         |                                   |
   SafePackage + OOXML inventory       adapters/data.py (provenance kept)
         |                                   |
  Sparse cell model (openpyxl)  ->  infer/  regions · roles · periods · invariants
         |                     |             |
  formulas/ tokenizer -> parser -> graph     |
         +------> ir/ versioned Blueprint (.ixl bundle) <---- amend (rules) / rollback
                            |
                  mapping/ bind + match  (rule > exact > alias > corroborated > fuzzy-as-proposal)
                            |
                  planner/ immutable Plan (bottom-up structural ops, final-coordinate value ops)
                            |
                  writer/ copy-on-write OOXML patch (lxml)  +  built-in calc oracle caches
                            |
                  verify/ independent re-read (openpyxl) · parity · reconciliation · oracle · invariants
                            |
            Workbook + report.json (evidence, lineage, hashes) + exit code
```

## Design decisions

| Decision | Why |
|---|---|
| **Two independent readers.** The writer patches XML with `lxml`; the verifier re-reads the output with `openpyxl` plus IronXL's own package inventory. | A bug in one read path cannot certify itself. |
| **Surgical patching, not regeneration.** Only touched parts are re-serialised; every other part is copied byte-for-byte. | Libraries that "load and save" drop charts, images, VBA and unknown parts. A library's inability to round-trip a feature is not permission to lose it. |
| **Lossless tokenizer.** `render(tokenize(f)) == f` for every formula; reference rewriting replaces reference tokens only. | No regex substitution over formula text; quoting, spacing and function spelling survive. |
| **Structural edit ≠ copy.** `translate_formula_structural` moves every reference at/after an edit (absolute or not); `translate_formula_copy` moves only relative parts. | Excel semantics differ between inserting rows and filling formulas. |
| **Region-membership extension is explicit.** Appending directly below `SUM(C4:C11)` does not grow it in Excel; IronXL grows it only when the blueprint says the range covers that region. | "Extend totals only when inferred region membership requires it." |
| **Bottom-up structural ops, final-coordinate value ops.** | Every op is valid at the moment it is applied; plans replay deterministically; the verifier re-derives the row map from the plan alone. |
| **Decimals end to end for inputs.** Source values parse to `Decimal`; reconciliation compares exact sums. | Accounting reconciliation to the cent, never float drift. |
| **Unverifiable ≠ verified.** The built-in oracle covers a certified subset; anything else is reported unverifiable and the run cannot be `verified`. | Lack of a calculation backend is never reported as numeric success. |
| **Fuzzy matches are proposals.** | ≥99% precision on accepted bindings beats apparent automation; abstentions are reported, not counted as accuracy. |

## Module map

| Package | Responsibility |
|---|---|
| `adapters/package.py` | Guarded zip/XML access, format sniffing (xls/encrypted/xlsb/ods fail clearly) |
| `adapters/data.py` | CSV/TSV/JSON/XLSX/record tables with line-level provenance |
| `inventory/` | Package parts, content types, relationships, per-sheet features, sparse cell model, capability matrix |
| `formulas/` | References (A1/R1C1), tokenizer, Pratt parser, dependency graph (Tarjan cycles), translation, oracle |
| `infer/` | Region detection (repeating signatures), mirror linking, summaries, roles, periods, semantics, invariants, compiler |
| `ir/` | Typed blueprint / plan / report dataclasses, canonical JSON, bundle format with history |
| `mapping/` | Normalisation (decimal, months, currency, parentheses negatives), table/field binding, record matching |
| `planner/` | Structural + value operations, policies, preconditions, incomplete-output propagation |
| `writer/` | OOXML patcher (rows, formulas, names, CF/DV, merges, tables, charts, drawings, notes), cache refresh, recreate |
| `verify/` | Independent verifier and diff |
| `runtime/` | Python API, CLI, MCP server, IronTrace-compatible events |
| `ui/` | Local three-screen UI (Learn · Recreate · Results), stdlib HTTP server bound to 127.0.0.1 |

## Region model

A region is a maximal run of consecutive rows sharing a key column and a compatible *value signature*.
Each cell collapses to a token: `num`, `text`, `link:<sheet>:<col>:<sign>` (a formula that is a single
reference), or `f:<R1C1 pattern>`. Kinds:

- **records** — inputs (constants) keyed by labels, optionally grouped by a category column (e.g. a trial balance).
- **mirror** — rows that link one-to-one into a records region, filtered by category (e.g. an income-statement section).
  New source records propagate into every matching mirror; removed records take their mirror rows with them.
- **computed** — repeated formula blocks.

Summaries are formulas whose ranges cover exactly a region; they drive membership-aware range extension.
