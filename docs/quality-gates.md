# Quality gates: honest status (v0.9.0)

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
| Integrity | certified Excel-compatible backend; verifier catches seeded corruption | **Met with `formulas`, LibreOffice and Microsoft Excel.** 16 seeded corruptions plus tampered caches are each caught by the named check. LibreOffice headless recomputes the outputs in CI (`native calculation · LibreOffice` job). Microsoft Excel 16 (Windows desktop, used automatically where installed) certifies correct outputs, catches a tampered cache and fails outputs it refuses to open; the whole suite passes with Excel joining every verification. Results Excel supplies are certified only when a second engine agrees. Excel runs locally only: CI runners have no Office | `test_verifier_mutations.py`, `.github/workflows/ci.yml` |
| Performance | 100k cells compile ≤30 s; recreate+verify ≤20 s; 1M cells ≤5 min, <4 GB | **Met on the benchmark workbook without Excel; with Excel the 100k recreate+verify target is met in most runs, not reliably** (15.5–22.6 s over six v0.9.0 runs, two above 20 s; v0.8.0 18.9–22.0 s alternating with them). 100k: compile 3.6 s, recreate+verify 12.8–13.2 s (15.8–18.9 s with Excel when v0.8.0 was measured). 1M: 203–213 s end to end (216 s with Excel), peak 2,930 MiB main + 638 MiB engine workers (3.48 GiB; 3,169 + 638 MiB with Excel, whose own peak is 289 MiB). Every run verified on all three axes | `benchmarks/bench.py`, table below |
| Reliability/security | no source mutation, no macro/network execution, unsafe input rejected, deterministic replay, no unverified publication, green on Win/macOS/Linux | **Met on project fixtures.** CI: Windows, macOS, Linux × Python 3.10–3.13, plus the LibreOffice job | `test_security.py`, `test_p0_safety.py`, `test_interfaces.py`, `test_batch.py`, `test_export.py` |

## Benchmarks

Synthetic ledger + linked statement workbook (`python benchmarks/bench.py --cells 100000 1000000`): records sheet,
a mirror sheet linking every line, totals; the dataset changes every balance and adds an account. Ryzen 9 7900
(24 logical CPUs), Windows 11, Python 3.13.5, all phases in one process (peak memory is the high-water mark of the
whole run). `recreate+verify` includes the full independent verification (plan re-derivation, staging,
recomputation by the `formulas` engine, promotion); `re-verify` is a second standalone verification. Peak memory
counts the main process and, separately, the summed peaks of the engine worker processes. Two consecutive runs:

| Accounts | Workbook cells | learn | plan | recreate+verify | re-verify | total | peak memory (main + workers) | result |
|---:|---:|---:|---:|---:|---:|---:|---:|---|
| 20,000 | 100,006 | 3.63 / 3.67 s | 2.57 / 2.56 s | 13.23 / 12.77 s | 9.11 / 8.29 s | 19.4 / 19.0 s | 371 + 540 MiB | verified |
| 200,000 | 1,000,006 | 45.80 / 45.92 s | 29.91 / 30.57 s | 127.72 / 136.00 s | 76.75 / 83.59 s | 203.4 / 212.5 s | 2,930 + 638 MiB | verified |

With Microsoft Excel joining every verification (v0.8.0, the default where Excel is installed):

| Accounts | Workbook cells | learn | plan | recreate+verify | re-verify | total | peak memory (main + workers) | result |
|---:|---:|---:|---:|---:|---:|---:|---:|---|
| 20,000 | 100,006 | 3.86 / 5.41 s | 2.74 / 2.71 s | 15.80 / 18.90 s | 13.31 / 11.74 s | 22.4 / 27.0 s | 371 + 539 MiB | verified |
| 200,000 | 1,000,006 | 52.10 s | 29.19 s | 135.07 s | 83.64 s | 216.4 s | 3,169 + 638 MiB | verified |

v0.9.0 (spills), with Excel, a busier day on the same machine:

| Accounts | Workbook cells | learn | plan | recreate+verify | re-verify | total | peak memory (main + workers) | result |
|---:|---:|---:|---:|---:|---:|---:|---:|---|
| 20,000 | 100,006 | 3.62–5.26 s | 2.57–3.65 s | 15.51–22.58 s (6 runs) | 10.87–19.07 s | 21.7–31.3 s | 371 + 541 MiB | verified |
| 200,000 | 1,000,006 | 64.39 s | 41.01 s | 171.08 s | 103.35 s | 276.5 s | 3,172 + 638 MiB | verified |

Alternating 100k runs of v0.8.0 and v0.9.0 the same day: recreate+verify 21.99 / 19.06 / 18.92 s (v0.8.0) against
17.19 / 17.27 / 22.08 s (v0.9.0): no measurable cost from the spill work; the spread is the machine.

Against the PRD targets: **100k-cell compile ≤30 s: met (3.6 s). 100k recreate+verify ≤20 s: met (13 s).
1M cells ≤5 min: met (203–213 s). <4 GB: met (3,568 MiB = 3.48 GiB = 3.74 GB, workers included).** Identical runs on
this machine have differed by up to about 30% (antivirus scanning of multi-hundred-MB files, boost clocks); the
slowest 1M run measured during this work, before the last optimisations, was 324 s.

What got it there (0.5.0 → 0.6.0 at 1M cells: learn+plan+recreate 704 s → 203 s, peak 14.4 GiB → 3.5 GiB):

- Above 20,000 formulas the independent engine checks **local consistency** (each formula recomputed from its
  precedents' cached values, in worker processes) instead of building one graph of the whole workbook. Sound by
  induction over the acyclic graph; the engine's own parse decides what a formula reads, and a formula is certified
  only if every non-empty cell in those ranges was supplied. Not covered → review: cycles, INDIRECT/OFFSET/CELL/INFO,
  data tables, external and 3-D references, precedents without a cached value. Array formulas are always checked
  this way (in every workbook size), whole: each one's result at the size the engine gives it (0.9.0).
- One openpyxl parse per workbook instead of two; style attributes cached per style and shared between cells.
- Blueprint I/O streamed and byte-identical (semantic hashes and plan seals unchanged); history kept compressed
  until a rollback reads it; records with slots and shared strings.
- Cyclic garbage collection kept off the large long-lived structures during a call (not on CPython 3.12, where the
  interpreter fills the permanent generation itself and the scope stands aside; expect 3.12 to be slower).

**Microsoft Excel as the engine** (Excel 16, same machine, same outputs; verification alone):

| Workbook cells | formulas | `formulas` engine | whole verify | Excel engine | whole verify | result |
|---:|---:|---:|---:|---:|---:|---|
| 100,006 | 20,003 | 3.7–4.0 s | 9.6 s | 2.0–4.1 s | 7.8 s | both verified |
| 1,000,006 | 200,003 | 22.7 s | 107.7 s | 4.0–6.3 s (once 64.8 s) | 70.4–70.6 s | both verified |

Excel's time includes starting it, opening the private copy, a full recalculation and reading every formula result
back over COM; its shutdown is awaited in the background. The first 1M run took 64.8 s; four later runs took
4.0–6.3 s, and the cause of the first is not established. Excel's own peak memory at 1M is 289 MiB, outside the
main/worker figures. Running Excel side by side with the `formulas` engine was slower (they compete for the CPU),
so engines run one after the other.

Limits of this evidence: one synthetic workbook shape (a ledger and a linked statement), one machine. Workbooks
dominated by large ranges read by many formulas, or by features local-consistency mode does not cover, will be
slower or go to review; they are not benchmarked here.

## Known gaps (roadmap)

- Microsoft Excel in CI (runners have no Office) and on macOS; Excel as a render check (charts, layout).
- Column-axis structural edits (insert/delete columns) and partial-row shifts: both fail closed today.
- Multi-row headers, crosstab and transposed regions; standalone input cells outside tables.
- A multi-domain workbook corpus (the calibration corpus covers value-field binding only).
- Client blueprint library; IronTools exception-learning integration; optional consented semantic assist.
- Pivot tables, data models and query tables are preserved but never refreshed.
