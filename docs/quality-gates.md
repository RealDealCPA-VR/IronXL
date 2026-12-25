# Quality gates: honest status (v0.5.0)

The PRD's thresholds are *release acceptance targets*. This page reports what is measured today, on which fixtures,
and what is not yet measured. Nothing here is a claim beyond the evidence listed. Per-capability evidence is in
[capability-matrix.md](capability-matrix.md#engine-capabilities-evidence).

| Gate | Target | Status today | Evidence |
|---|---|---|---|
| Inventory | 100% of materialised/styled/referenced cells; unknown parts enumerated; zero silent loss | **Met on project fixtures** | `test_inventory_infer.py`; package parity in every verification |
| Round-trip | 100% parity on unmodified fixtures; source hash unchanged | **Met on project fixtures** | untouched parts byte-identical; reference sha256 asserted before/after |
| Mapping | ≥99% precision on auto-accepted bindings, ≥90% coverage, 100% records accounted | **Precision: 100% measured** (0 wrong in 400 calibration + 400 held-out synthetic cases). **Coverage: 82% auto / 18% review on the held-out split**, below the 90% target: ambiguous sources go to review by design. 100% record and field accounting enforced. The corpus covers value-field header variants and distractors only; it is not a multi-domain corpus | `benchmarks/calibrate.py`, `ironxl/mapping/calibration.json`, `test_mapping_safety.py` |
| Missing/new data | 100% on zero/null/missing/extra/duplicate/rename | **Met on project fixtures** | `test_mapping.py`, `test_e2e.py` (section-10 scenario) |
| Historical periods | comparative data from the labelled period only | **Met on project fixtures** | `test_e2e.py` 2027 reuse; verifier `historical_provenance`; mutations |
| Formulas | reference equivalence; zero new `#REF!`; independent recomputation | **Met on project fixtures** for the supported function set; others are *unverifiable* → review | `test_formulas.py`, `test_formula_functions.py` (hand-computed ground truth + differential vs `formulas`) |
| Fidelity | unchanged styles; new rows match their exemplar; objects point where they should | **Met on project fixtures** | verifier `style_parity`, `objects`; mutations `style_changed`, `chart_series_ref`, `defined_name_ref`, `cf_sqref`, `dv_sqref` |
| Integrity | certified Excel-compatible backend; verifier catches seeded corruption | **Met with LibreOffice and `formulas`; not with Microsoft Excel.** 16 seeded corruptions plus tampered caches are each caught by the named check. LibreOffice headless recomputes the outputs in CI (`native calculation · LibreOffice` job). Microsoft Excel is not driven: no automation without Excel, and Excel is not available on CI runners | `test_verifier_mutations.py`, `.github/workflows/ci.yml` |
| Performance | 100k cells compile ≤30 s; recreate+verify ≤20 s; 1M cells ≤5 min, <4 GB | **Partially met.** 100k compile 10 s (met). 100k recreate+verify 43 s and 1M (≈12 min, 14.4 GiB) **not met**; every run verified | `benchmarks/bench.py`, table below |
| Reliability/security | no source mutation, no macro/network execution, unsafe input rejected, deterministic replay, no unverified publication, green on Win/macOS/Linux | **Met on project fixtures.** CI: Windows, macOS, Linux × Python 3.10–3.13, plus the LibreOffice job | `test_security.py`, `test_p0_safety.py`, `test_interfaces.py`, `test_batch.py`, `test_export.py` |

## Benchmarks

Synthetic ledger + linked statement workbook (`python benchmarks/bench.py --cells 100000 1000000`): records sheet,
a mirror sheet linking every line, totals; the dataset changes every balance and adds an account. AMD, 24 logical
CPUs, Windows 11, Python 3.13.5, single process. `recreate+verify` includes the full independent verification
(staging, recomputation by the `formulas` engine, promotion); `re-verify` is a second standalone verification.

| Accounts | Workbook cells | learn | plan | recreate+verify | re-verify | peak memory | result |
|---:|---:|---:|---:|---:|---:|---:|---|
| 20,000 | 100,006 | 10.0 s | 21.4 s | 42.7 s | 46.2 s | 1.6 GiB | verified |
| 200,000 | 1,000,006 | 99.4 s | 201.2 s | 403.3 s | 380.9 s | 14.4 GiB | verified |

Against the PRD targets: **100k-cell compile (learn) ≤30 s: met (10 s).** 100k-cell recreate+verify ≤20 s: **not met
(43 s)**. Roughly 80% of verification time is the independent engine, the price of not certifying with the writer's
own code. **1M cells ≤5 min: not met** (about 12 min end to end). **<4 GB: not met** (14.4 GiB peak). Both
openpyxl models and the `formulas` engine hold the whole workbook in memory. Streaming readers and a faster
independent engine are the path to the 1M-cell targets. Until then, workbooks of that size verify correctly but slowly.

## Known gaps (roadmap)

- Microsoft Excel as a calculation/render backend (Windows-only automation; not available in CI).
- Column-axis structural edits (insert/delete columns) and partial-row shifts: both fail closed today.
- Multi-row headers, crosstab and transposed regions; standalone input cells outside tables.
- A multi-domain workbook corpus (the calibration corpus covers value-field binding only).
- Client blueprint library; IronTools exception-learning integration; optional consented semantic assist.
- Pivot tables, data models and query tables are preserved but never refreshed.
