# Quality gates: honest status (v0.15.0)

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
| Performance | 100k cells compile ≤30 s; recreate+verify ≤20 s; 1M cells ≤5 min, <4 GB | **Time: met, with and without Excel (v0.13.0). Memory: under 4 GiB in every run; in decimal units 3.87–4.12 GB, up to 3% over 4 GB, as the main process's peak varies between runs.** 100k: compile 4.0–4.2 s, recreate+verify 15.4 s (16.8–17.1 s with Excel). 1M: 260 s end to end (262 s with Excel), peak 3,034–3,264 + 658 MiB (3.61–3.83 GiB). Planning includes a dry run of the writer (about 2 s at 100k, 25 s at 1M). Every run verified on all three axes | `benchmarks/bench.py`, table below |
| Reliability/security | no source mutation, no macro/network execution, unsafe input rejected, deterministic replay, no unverified publication, green on Win/macOS/Linux | **Met on project fixtures.** CI: Windows, macOS, Linux × Python 3.10–3.13, plus the LibreOffice job | `test_security.py`, `test_p0_safety.py`, `test_interfaces.py`, `test_batch.py`, `test_export.py` |

## Benchmarks

Synthetic ledger + linked statement workbook (`python benchmarks/bench.py --cells 100000 1000000`): records sheet,
a mirror sheet linking every line, totals; the dataset changes every balance and adds an account. Ryzen 9 7900
(24 logical CPUs), Windows 11, Python 3.13.5, all phases in one process (peak memory is the high-water mark of the
whole run). `recreate+verify` includes the full independent verification (plan re-derivation, staging,
recomputation by the `formulas` engine, promotion); `re-verify` is a second standalone verification. Peak memory
counts the main process and, separately, the summed peaks of the engine worker processes.

v0.13.0, without and with Microsoft Excel joining every verification:

| Accounts | Workbook cells | learn | plan | recreate+verify | re-verify | total | peak memory (main + workers) | result |
|---:|---:|---:|---:|---:|---:|---:|---:|---|
| 20,000 | 100,006 | 4.02–4.18 s | 4.64–4.77 s | 15.38–15.41 s | 9.96–10.25 s | 24.0–24.4 s | 388 + 569 MiB | verified |
| 200,000 | 1,000,006 | 49.92 s | 56.51 s | 153.50 s | 89.64 s | 259.9 s | 3,034 + 658 MiB | verified |
| 20,000 (Excel) | 100,006 | 3.91–4.04 s | 4.66–4.79 s | 16.81–17.07 s | 12.00–12.04 s | 25.5–25.8 s | 389 + 568 MiB | verified |
| 200,000 (Excel) | 1,000,006 | 48.97 s | 56.12 s | 156.72 s | 94.04 s | 261.8 s | 3,264 + 659 MiB | verified |

v0.14.0 was timed against v0.13.0 at 100k cells, alternating runs on the same machine while other applications kept
it 40–75% busy. Both versions slowed equally:

| Version | recreate+verify | total |
|---|---:|---:|
| v0.14.0 | 21.3–24.3 s | 35.4–37.6 s |
| v0.13.0 | 21.5–22.0 s | 34.7–37.0 s |

v0.15.0 was timed against v0.14.0 the same way, alternating runs while other applications kept the machine busy
(v0.14.0's 1M total ran 349–414 s here, against 260 s for v0.13.0 on a quiet machine):

| Version | 100k recreate+verify | 1M recreate+verify | 1M re-verify | 1M total |
|---|---:|---:|---:|---:|
| v0.15.0 | 20.3–20.8 s | 182.9–211.3 s | 137.9–147.5 s | 294.3–324.2 s |
| v0.14.0 | 21.1–21.5 s | 183.9–245.5 s | 118.0–139.4 s | 348.8–413.6 s |

The new by-name, period and points-or-fractions checks make a standalone verification about 10% slower at 1M; faster
learning and planning more than make up for it end to end. Peak memory is unchanged (3,282 + 675 MiB at 1M).

The v0.13.0 table at the top holds the quiet-machine figures.

Releasing the Excel worker's sheet objects before ending its COM session, tried in v0.13.0, cost about 2 s per
verification with Excel (recreate+verify 19.5–19.6 s at 100k in three runs, against 16.9–19.0 s for v0.12.0 the
same hour): Excel is already quitting, and each release waits on it. It was not kept.

v0.12.0, without and with Microsoft Excel joining every verification:

| Accounts | Workbook cells | learn | plan | recreate+verify | re-verify | total | peak memory (main + workers) | result |
|---:|---:|---:|---:|---:|---:|---:|---:|---|
| 20,000 | 100,006 | 3.96–4.13 s | 4.62–4.72 s | 14.91–15.25 s | 9.79–9.99 s | 23.7–23.9 s | 388 + 564 MiB | verified |
| 200,000 | 1,000,006 | 49.74 s | 54.81 s | 151.34 s | 88.22 s | 255.9 s | 3,264 + 653 MiB | verified |
| 20,000 (Excel) | 100,006 | 3.93–3.96 s | 4.63–4.67 s | 16.96–17.44 s | 11.79–12.22 s | 25.5–26.1 s | 388 + 562 MiB | verified |
| 200,000 (Excel) | 1,000,006 | 49.98 s | 54.43 s | 157.29 s | 93.96 s | 261.7 s | 3,265 + 653 MiB | verified |

An identical 1M run without Excel, minutes earlier, took 290.8 s (plan 66.8 s, recreate+verify 174.4 s): the
same code a few minutes apart, so the difference is the machine, not the code.

v0.11.0, without and with Microsoft Excel joining every verification:

| Accounts | Workbook cells | learn | plan | recreate+verify | re-verify | total | peak memory (main + workers) | result |
|---:|---:|---:|---:|---:|---:|---:|---:|---|
| 20,000 | 100,006 | 3.91–4.08 s | 4.49–4.58 s | 15.02–15.32 s | 10.03–10.16 s | 23.4–24.0 s | 388 + 561 MiB | verified |
| 200,000 | 1,000,006 | 49.60 s | 54.14 s | 148.42 s | 87.10 s | 252.2 s | 3,274 + 651 MiB | verified |
| 20,000 (Excel) | 100,006 | 3.92–4.03 s | 4.49–4.56 s | 16.84–19.25 s | 12.12–14.13 s | 25.4–27.7 s | 388 + 560 MiB | verified |
| 200,000 (Excel) | 1,000,006 | 49.55 s | 54.18 s | 152.85 s | 91.28 s | 256.6 s | 3,035 + 653 MiB | verified |

v0.10.0, the same day, without and with Microsoft Excel joining every verification:

| Accounts | Workbook cells | learn | plan | recreate+verify | re-verify | total | peak memory (main + workers) | result |
|---:|---:|---:|---:|---:|---:|---:|---:|---|
| 20,000 | 100,006 | 3.73–3.94 s | 4.27–4.58 s | 14.42–14.94 s | 9.78–9.96 s | 22.6–23.4 s | 382 + 557 MiB | verified |
| 200,000 | 1,000,006 | 47.10–47.30 s | 54.86–55.22 s | 146.52–146.64 s | 84.51–84.61 s | 248.6–249.0 s | 3,007 + 645 MiB | verified |
| 20,000 (Excel) | 100,006 | 3.74–3.79 s | 4.49–4.58 s | 16.67–16.95 s (77.67 s once) | 11.80–14.11 s | 24.9–25.2 s (86.0 s) | 382 + 558 MiB | verified |
| 200,000 (Excel) | 1,000,006 | 47.16–47.28 s | 54.77–55.03 s | 150.10–150.59 s | 91.02–91.64 s | 252.0–252.9 s | 3,247 + 648 MiB | verified |

Main-process peak memory at 1M is set while the verifier holds the reference and the output models together; it is
the same when recreate runs in its own process (3,245 MiB), as the CLI runs it.

v0.10.0 checks more than v0.9.0 (plan-independent placement, coverage and period checks; the writer's dry run at
plan time). HEAD v0.9.0 measured on the same day: 1M plan 28.9 s, recreate+verify 125.7 s, total 198.6 s,
3,168 + 638 MiB.

Earlier releases, two consecutive runs:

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

Against the PRD targets (v0.13.0): **100k-cell compile ≤30 s: met (4 s). 100k recreate+verify ≤20 s: met (15.4 s; 16.8–17.1 s with Excel). 1M cells ≤5 min: met (260–262 s). Memory, workers included: 3.61–3.83 GiB (3.87–4.11 GB): under 4 GiB, and up to 3% over 4 GB in decimal units.** The main process's peak at 1M has ranged over 3,007–3,274 MiB in identical runs since v0.10.0. Identical runs on this machine have differed by up to about 30% in time (antivirus scanning of multi-hundred-MB files, boost clocks, other load).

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
