# Changelog

## 0.4.0 — 2026-12-25

First public release of the IronXL engine.

- **Learn**: guarded OOXML inventory, feature capability matrix, sparse cell model, region/role/period/invariant
  inference with confidence and evidence, versioned `.ixl` blueprint bundles with amend and rollback.
- **Formulas**: lossless tokenizer, parser, A1/R1C1 references, Excel-consistent structural and copy translation,
  region-membership range extension, dependency graph with cycle detection, built-in calculation oracle.
- **Plan**: table/field binding, record matching (rule, exact, alias, corroborated; fuzzy is proposal-only),
  policies for new, absent, null, duplicate and historical data, preconditions, incomplete-output propagation.
- **Recreate**: copy-on-write OOXML patching. Row insert/delete remaps formulas, names, merges, CF/DV, tables,
  charts, drawings and comments. Inline-string values prevent formula injection. Writes are atomic.
- **Verify**: independent re-read with package, feature, cell, value, style, reconciliation, graph, oracle and
  invariant checks. Exit codes 0/2/3/4/5.
- **Interfaces**: Python API, CLI, MCP server (stdio), local three-screen UI, optional redacted trace events.
- Tests (unit, e2e, security, property), the synthetic scale benchmark and the section-10 acceptance example.
