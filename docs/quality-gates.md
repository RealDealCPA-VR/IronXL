# Quality gates — honest status (v0.4.0)

The PRD's thresholds are *release acceptance targets*. This page reports what is measured today, on which fixtures,
and what is not yet measured. Nothing here is a claim beyond the evidence listed.

| Gate | Target | Status today | Evidence |
|---|---|---|---|
| Inventory | 100% of materialised/styled/referenced cells; unknown parts enumerated; zero silent loss | **Met on project fixtures** | `test_inventory_infer.py`, unknown-part fixture, package parity check in every verify |
| Round-trip | 100% parity on unmodified fixtures; source hash unchanged | **Met on project fixtures** | no-op recreate → byte-identical untouched parts; reference sha256 asserted before/after |
| Mapping | ≥99% precision on auto-accepted bindings, ≥90% coverage, 100% records accounted | **Partially measured.** 100% ledger accounting enforced; fuzzy matches never auto-accepted. No held-out benchmark corpus yet, so precision/coverage are *not* claimed | `test_mapping.py` |
| Missing/new data | 100% on zero/null/missing/extra/duplicate/rename | **Met on project fixtures** | `test_mapping.py`, `test_e2e.py` (section-10 scenario) |
| Formulas | expected reference equivalence; zero new `#REF!`; oracle match | **Met on project fixtures** for the certified function subset; other functions reported *unverifiable* | `test_formulas.py` incl. Hypothesis property tests (tokenizer round-trip, translation inverses) |
| Fidelity | unchanged styles in protected regions; new rows match exemplar | **Met on project fixtures** | style parity + exemplar checks in verifier; seeded style mutation test |
| Integrity | opens in certified Excel-compatible backend; verifier catches seeded corruption | **Partially met.** Verifier catches seeded corruption, mapping and formula errors. **No Excel or LibreOffice backend has been run against outputs yet** — outputs are verified by an independent openpyxl re-read and IronXL's own package inspection only | `test_verifier_writer.py` |
| Performance | 100k cells compile ≤30 s; recreate+verify ≤20 s; 1M cells ≤5 min, <4 GB | **100k-class met** (see below). 1M-cell run and peak-RAM measurement not yet done | `benchmarks/bench.py` |
| Reliability/security | no source mutation, no macro/network execution, unsafe input rejected, deterministic replay, green on Win/macOS/Linux | **Met on project fixtures.** Suite and acceptance example green on all 12 CI jobs (Windows, macOS, Linux × Python 3.10–3.13), `.github/workflows/ci.yml` | `test_security.py`, `test_interfaces.py` |

## Benchmarks

Synthetic ledger + linked statement workbook (`python benchmarks/bench.py`). AMD, 24 logical CPUs, Windows 11,
Python 3.13.5. Timings in seconds; built-in calculation oracle; every run ended `verified`.

| Accounts | Relevant cells | learn | plan | recreate | verify |
|---:|---:|---:|---:|---:|---:|
| 1,000 | 5,009 | 0.45 | 0.93 | 0.11 | 0.55 |
| 10,000 | 50,009 | 4.77 | 9.73 | 1.33 | 6.19 |
| 25,000 | 125,009 | 12.54 | 25.16 | 3.42 | 16.67 |

Model time (learn/plan) and recreate+verify are reported separately as the PRD requires. Native recalculation and
render time are not applicable (no native backend was used).

## Known gaps (roadmap)

- Native Excel / LibreOffice calculation and render backends for cross-backend parity and visual snapshots.
- Held-out mapping benchmark corpus with calibrated confidence thresholds.
- Column-axis structural edits (period columns are relabelled and rolled forward, not inserted).
- Pivot tables and data models are kept but never refreshed (they require a certified backend); query tables and slicers block structural edits.
- Sanitised (non-data-bearing) blueprint export.
- Optional semantic (LLM) provider behind explicit consent.
