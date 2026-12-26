<p align="center">
  <img src="docs/assets/hero.svg" width="100%" alt="IronXL — Semantic Workbook Compiler. Learn once. Recreate repeatedly. Verify every result.">
</p>

<p align="center">
  <a href="https://github.com/RealDealCPA-VR/IronXL/actions/workflows/ci.yml"><img alt="CI" src="https://github.com/RealDealCPA-VR/IronXL/actions/workflows/ci.yml/badge.svg"></a>
  <img alt="Python" src="https://img.shields.io/badge/python-3.10%20%7C%203.11%20%7C%203.12%20%7C%203.13-3776AB?logo=python&logoColor=white">
  <img alt="Local first" src="https://img.shields.io/badge/local--first-offline%20core-0f766e">
  <img alt="No LLM required" src="https://img.shields.io/badge/LLM-not%20required-6d28d9">
  <img alt="Exit codes" src="https://img.shields.io/badge/exit%20codes-0%20%C2%B7%202%20%C2%B7%203%20%C2%B7%204%20%C2%B7%205-334155">
  <a href="LICENSE"><img alt="License: MIT" src="https://img.shields.io/badge/license-MIT-16a34a"></a>
</p>

<p align="center">
  <b>Your reporting workbook already encodes the logic. IronXL learns it, compiles it, and rebuilds the workbook with next period's data,<br>then proves the result against the source data, the formulas, and the original layout.</b>
</p>

<p align="center">
  <a href="#-quickstart">Quickstart</a> ·
  <a href="#-how-it-works">How it works</a> ·
  <a href="#-the-acceptance-scenario">Walkthrough</a> ·
  <a href="#-what-verified-means">Verification</a> ·
  <a href="docs/capability-matrix.md">Capability matrix</a> ·
  <a href="docs/api.md">API</a> ·
  <a href="docs/security.md">Security</a>
</p>

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ Why IronXL

Every close, board pack and management report is a workbook someone rebuilds by hand: paste the new trial balance,
insert the new account, fix the `SUM` that didn't grow, chase the `#REF!`, hope the chart still points at the right range.
Generic AI spreadsheet tools *generate* a new workbook. IronXL does the opposite:

| | Generic generation | **IronXL** |
|---|---|---|
| Starting point | A prompt | **Your approved reference workbook** |
| Output | A plausible new file | **Your file, surgically patched** (untouched parts byte-identical) |
| New/missing accounts | Guessed | **Explicit policy** per region; missing data is never silently zero or carried forward |
| Formulas | Rewritten as text | **Parsed, translated with Excel semantics, recomputed by an independent engine** |
| Charts, CF, validation, names, comments | Often lost | **Inventoried and remapped**, or the edit is blocked |
| "Done" means | It opened | **`VERIFIED`**: structurally, semantically *and* numerically, by checks that share no code with the writer. Evidence attached |
| Network / model | Required | **Neither.** Offline, deterministic, replayable |

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ How it works

<p align="center">
  <img src="docs/assets/pipeline.svg" width="100%" alt="Pipeline: Learn → Blueprint → Plan → Recreate → Verify">
</p>

```mermaid
flowchart LR
    R[(reference.xlsx)] -->|guarded zip + XML| L[Learn<br/>inventory · regions · roles<br/>periods · invariants]
    L --> B[[Blueprint .ixl<br/>versioned · hashed]]
    C[/approved corrections/] -->|amend| B
    D[(new data<br/>CSV · TSV · JSON · XLSX)] --> P
    B --> P[Plan<br/>bind · match · policies<br/>dry-run operations]
    P -->|review| Q{{exception queue}}
    Q -->|rules| C
    P -->|ready| W[Recreate<br/>copy-on-write OOXML patch]
    W --> S[(staging file)]
    S --> V[Verify<br/>structural · semantic · numerical<br/>independent reader · translator · engine]
    V -->|verified| O[(workbook + report.json<br/>exit 0)]
    V -->|review / failed| X[(quarantine<br/>exit 2 / 4)]
```

1. **Learn** inventories every package part and feature, builds a sparse cell model, parses every formula, and infers
   *regions*: input record blocks (a trial balance), *mirror* sections that link into them (income-statement lines),
   summaries, period labels and control cells. Each inference carries a confidence, a reason and its evidence.
2. **Blueprint** is a versioned, content-hashed IR saved as a `.ixl` bundle. Corrections are *rules* (aliases, bindings,
   policies, role overrides) that make a new version. Nothing is retrained and everything can be rolled back.
3. **Plan** binds new tables to regions, matches records (rule › exact › alias › corroborated; fuzzy matches are only
   *proposed*), applies policies for new, absent, null and duplicate records, and emits an immutable, replayable list of operations.
4. **Recreate** patches the original OOXML: inserts and deletes rows bottom-up, remaps every formula, defined name,
   merged range, CF/DV range, table, chart series and drawing anchor, and writes values as typed numbers or inline strings.
5. **Verify** runs on a staging copy *before* anything is published. It re-reads the output with a different
   reader, re-derives every expectation with its own formula translator, re-reads the source files itself and
   recomputes every formula with an independent engine. Only a run that is verified structurally, semantically and
   numerically is renamed into place. Anything else is quarantined with its evidence.

<p align="center">
  <img src="docs/assets/transform.svg" width="100%" alt="Reference 2025 transformed into recreated 2026 through the blueprint">
</p>

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ Quickstart

```bash
git clone https://github.com/RealDealCPA-VR/IronXL.git
cd IronXL
pip install -e ".[dev]"          # Python 3.10+; deps: openpyxl, lxml, formulas (independent calc engine)
python examples/annual_report/run_example.py
```

```bash
ironxl learn    reference.xlsx --out report.ixl
ironxl inspect  report.ixl --cell "TB!C5"           # why is this cell an input?
ironxl amend    report.ixl --rules rules.json        # approved corrections → blueprint v2
ironxl plan     report.ixl --data tb_2026_full.csv monthly_2026.csv --period 2026 --out plan.json
ironxl recreate plan.json --out recreated_2026.xlsx     # verified before it is published
ironxl export   report.ixl --out template.ixl            # data-free template (leak-scanned)
ironxl batch    close-2026.json                          # many clients: isolated, resumable, routed
```

```python
import ironxl

bp     = ironxl.learn("reference.xlsx", out="report.ixl")
ironxl.amend("report.ixl", "rules.json")             # approved aliases / policies
plan   = ironxl.plan("report.ixl", data=["tb_2026_full.csv", "monthly_2026.csv"], period="2026")
result = ironxl.recreate(plan, output="recreated_2026.xlsx")   # raises if verification fails
report = result.report
assert report.status == "verified"
print(report.statuses)   # {'structural': 'verified', 'semantic': 'verified', 'numerical': 'verified'}
```

<p align="center">
  <img src="docs/assets/terminal.svg" width="88%" alt="Animated CLI session (illustrative)">
  <br><sub>Animated session, illustrative. The real output from the bundled example is below.</sub>
</p>

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ The acceptance scenario

`examples/annual_report/` is the PRD's section-10 scenario, end to end. The 2025 reference has a trial balance, an
income statement whose lines link into it, 12 months of metrics with a chart, named ranges and a hidden control sheet.
The 2026 data reorders its columns, renames *Rent* to *Office Rent*, adds a *Software* account, omits *Insurance*,
carries an explicit zero, and has 9 months instead of 12.

<details open>
<summary><b>1 · Learn</b>: 5 regions, every feature classified</summary>

```text
$ ironxl learn reference.xlsx --out report.ixl
blueprint bp-23478da4df8a4a04 v1  (reference.xlsx)
  sheets 4 | relevant cells 136 | formulas 34 | regions 5 | period 2025
  - tb-amounts-in-usd-4-86b4d24f: records on TB rows 4-11 (8 records, confidence 0.99)
  - income-statement-revenue-6-02b5e00f: mirror on Income Statement rows 6-7 (2 records, confidence 0.99)
  - income-statement-cost-of-sales-11-6a3f8dbc: mirror on Income Statement rows 11-11 (1 records, confidence 0.93)
  - income-statement-operating-expenses-16-e05fca0e: mirror on Income Statement rows 16-20 (5 records, confidence 0.99)
  - monthly-monthly-metrics-4-accad814: records on Monthly rows 4-15 (12 records, confidence 0.99)
  * charts x1: editable
  * comments x1: editable
  * conditional_formats x1: editable
  * data_validations x1: editable
  * defined_names x3: editable
  * hidden_sheets x1: preserve-only
  ...
```
</details>

<details open>
<summary><b>2 · Plan with Insurance missing</b>: review, not a silent zero (exit 2)</summary>

```text
$ ironxl amend report.ixl --rules rules.json   # approve: alias Office Rent→Rent, TB expansion, drop absent months, roll comparatives
blueprint bp-23478da4df8a4a04 -> v2 (report.ixl)

$ ironxl plan report.ixl --data tb_2026.csv monthly_2026.csv --period 2026 --out plan.json
plan plan-21563b9a3a68f893  status: REVIEW
  records: mapped 16, new 1
  operations: delete_rows 1, insert_rows 2, link_formula 1, set_value 43
  [review] incomplete_output: 6 dependent output(s) are incomplete because inputs are missing
  [review] missing_input: 'Insurance' (TB) is absent from the new data: marked unknown, old value not reused
  [info] inserted: new record 'Software' inserted into TB at row 12
  [info] no_comparative: no FY2025 comparative for new line 'Software' in reference column FY2025 (FY2025); left blank
```

`ironxl recreate plan.json --allow-partial` writes a draft that is marked incomplete. It can never be certified.
</details>

<details open>
<summary><b>3 · Insurance supplied</b>: recreated and <code>VERIFIED</code> (exit 0)</summary>

```text
$ ironxl plan report.ixl --data tb_2026_full.csv monthly_2026.csv --period 2026 --out plan.json
plan plan-dcb445b043851034  status: READY

$ ironxl recreate plan.json --out recreated_2026.xlsx
IronXL verification: VERIFIED
  structural verified | semantic verified | numerical verified
  mapped 17 | inserted 1 | missing 0 | quarantined 0 | conflicts 0
  formulas changed 10 | rows inserted 2 | rows removed 3
  calculation: verified via formulas (32 evaluated, 0 unverifiable)
  [ok  ] Plan sealed and bound to this blueprint: seal dcb445b043851034 verified
  [ok  ] Package integrity: 19 parts readable; relationships resolve
  [ok  ] Package parity (no silent feature loss): 13 parts byte-identical, 6 edited
  [ok  ] Feature inventory parity: 16 feature instances preserved
  [ok  ] Only explicitly authorised cells deleted: 12 data-bearing cells removed, all authorised by approved rules
  [ok  ] Untouched cells identical; only planned deltas: 124 reference cells traced through the row map (independent translator); 44 planned edits
  [ok  ] Planned values written exactly (decimal): 43 planned cells checked
  [ok  ] Generated formulas exactly as derived independently: 1 generated formulas checked
  [ok  ] Every statement line links to its own record: 9 mirror links checked
  [ok  ] Styles preserved; new rows match their planned exemplar: 0 style differences in existing cells, 0 on new rows
  [ok  ] Names, tables, charts, validation, formats, merges, notes point exactly where expected: 9 positional objects compared
  [ok  ] Independent source-to-output reconciliation: 18 source records re-read independently; 27 values landed exactly
  [ok  ] Comparative columns hold data for the period they are labelled with: 8 comparative values checked
  [ok  ] Formula/reference graph consistent: 32 formulas; no new #REF!, cycles or dangling names; 10 reference formulas remapped
  [ok  ] Cached results consistent with the built-in engine (self-check): 32 formulas; 0 inconsistent
  [ok  ] Calculation equivalence (independent engine): 32 formulas recomputed by formulas; 0 mismatches
  [ok  ] No new Excel errors: 0 formulas newly evaluate to an error
  [ok  ] Business invariants / controls: 2 invariants; 0 broken (confirmed), 0 need review
```
</details>

What changed inside the workbook: *Software* was inserted into the trial balance **and** into the operating-expense
section of the income statement (`=TB!C12`). `=SUM(C4:C11)` grew to `=SUM(C4:C12)` because the blueprint knows the range
covers the region (Excel alone would not have grown it). The `TB_Balances` and `Months` names, the chart series, the data
validation and the conditional format all moved with their rows. The three surplus month rows were removed, and the
hidden control cells recalculated to `0`. The reference file's hash is unchanged.

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ What "verified" means

A run is `verified` only when it is verified on **all three** axes, by checks that share no code with the writer.
Anything not independently established is `review_required`; anything contradicted is `failed`. Failed output is
never published: it is quarantined next to its evidence.

| Axis | Check | Catches |
|---|---|---|
| structural | Plan integrity | a modified, malformed, forged or out-of-workspace plan |
| structural | Package integrity and parity | unreadable parts, broken relationships, **any part silently dropped** |
| structural | Authorised deletions | any deleted cell that no approved rule listed, or a record the source still contains |
| structural | Cell parity (independent translator) | any unplanned edit; formulas compared **exactly**, whitespace and literals included |
| structural | Positional objects | names, tables, chart series, validations, conditional formats, merges, notes pointing one row off |
| structural | Styles | lost formats; new rows that don't match their *planned* exemplar |
| semantic | Planned values (exact `Decimal`) | float drift, wrong cell, formula injection (`=…` text stays text) |
| semantic | Generated formulas and links | a new line whose formula, or link target record, isn't the one it must be |
| semantic | Source reconciliation (independent re-read) | dropped, duplicated, invented or stale values; unused source columns |
| semantic | Period provenance | FY2025 data under an FY2026 label |
| numerical | Independent engine (`formulas`, LibreOffice, Microsoft Excel) | cached results that don't recompute; new Excel errors. No engine → never `verified` |

Every check is proven by a seeded mutation in `tests/test_verifier_mutations.py`.

**Microsoft Excel takes part automatically** wherever it is installed (Windows desktop; `pip install ironxl[excel]`
adds `pywin32`; set `IRONXL_EXCEL=0` to leave it out). It runs a separate hidden Excel on a private read-only copy
with macros off, and refuses workbooks that could reach the network or run code (those formulas go to review).
With Excel present:

- **The file must open in Excel.** An output Excel refuses to open (it would offer to repair it) fails; if Excel
  refuses the reference too, the output goes to review instead.
- **Excel supplies results IronXL's own engine cannot compute** (LET, LAMBDA, newer functions) and refreshes
  TODAY/NOW/RAND results. Excel can't also certify what it supplied: a second engine (`formulas` or LibreOffice)
  must agree, or the cell goes to review.

Without Excel, nothing changes except that such results are left for review. Either way, formulas built on
TODAY/NOW/RAND/CELL/INFO are not compared with their stored result (two correct calculations on different days
differ); the formulas themselves are checked exactly.

**Spills and array formulas.** When the data feeding a spill (FILTER, UNIQUE, SORT, …) or a legacy array formula
changes, Excel supplies the whole result: every cell, and for a spill its new size. A spill that shrinks leaves
its old cells empty, one that grows never lands on other content, and anything that reads the spilled cells is
recomputed. The `formulas` engine must then compute the same whole result itself, at the size of its own result,
or the array goes to review: FILTER, UNIQUE, SORTBY, TRANSPOSE, TAKE/DROP and array arithmetic can be certified;
SEQUENCE and some SORT forms cannot. Without Excel, the stale results are removed and the array goes to review.
Details: [docs/security.md](docs/security.md).

Exit codes: **0** verified · **2** review · **3** unsupported or unsafe · **4** verification failure · **5** I/O or invalid input.

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ Missing, new and changed data

| Situation | Default | Never |
|---|---|---|
| Record present, value `0` | writes `0` | treated as missing |
| Record present, value blank | field null policy (default **flag**) | silently `0` |
| Record absent | region absence policy (default **flag** → review, cell marked unknown) | old value carried forward |
| New record | inserted only where expansion is **authorised**, otherwise quarantined | dropped |
| Renamed record | exact or approved alias auto-maps; fuzzy match is **proposed** | auto-accepted on similarity alone |
| Duplicate key | conflict (or `sum` if the policy says so) | last-one-wins |
| Prior-period column | rolled by the period delta and filled **only with data for the labelled period** (reference column of that year, or a `history` dataset); otherwise review and blank | another year's data under the label |
| Ambiguous column | two plausible source columns for one field → review | the "best" one silently chosen |

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ Interfaces

| | |
|---|---|
| **Python** | `ironxl.learn · inspect · explain_cell · plan · recreate · verify · diff · amend · rollback`, `export_sanitized`, `run_batch` |
| **CLI** | `ironxl learn · inspect · plan · recreate · verify · diff · amend · rollback · export · batch · capabilities · ui · mcp` |
| **MCP** | `ironxl mcp`: JSON-RPC over stdio, tools `ironxl_learn/inspect/plan/recreate/verify/diff/amend`, every path (including those inside a plan) confined to `IRONXL_WORKSPACE` |
| **UI** | `ironxl ui`: local **Learn → Recreate → Results** app on `127.0.0.1`, one isolated job directory per plan, nothing overwritten |
| **Batch** | `ironxl batch manifest.json`: worker processes, idempotent resume from an fsync'd journal, routing to `verified/ review/ rejected/`, optional all-or-nothing |

```json
{ "mcpServers": { "ironxl": { "command": "ironxl", "args": ["mcp"], "env": { "IRONXL_WORKSPACE": "/path/to/close" } } } }
```

Full reference: [docs/api.md](docs/api.md) · IR: [docs/blueprint-schema.md](docs/blueprint-schema.md) · Design: [docs/architecture.md](docs/architecture.md)

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ Security posture

- **Offline core.** No network, telemetry or account. No optional model provider is enabled.
- **Nothing executes.** No macros, query refresh, external-link refresh or shell commands. VBA is preserved byte-for-byte.
- **Hostile-file guards.** Zip traversal, zip bombs, oversize parts, DTD/entity (XXE) payloads and out-of-package
  relationships are all rejected before parsing.
- **No formula injection.** Source text is written as inline strings.
- **Protection is respected.** Writes to locked cells are blocked, and signed workbooks need explicit consent.
- **The reference is never mutated.** Outputs are written atomically, with inputs re-hashed immediately before writing.
- **Plans are sealed.** A plan is hashed, schema-checked and re-derived before it runs; a tampered or forged plan is refused.
- **Nothing unverified is published.** Verification runs on a staging file; failures go to quarantine.
- **Shareable templates without client data.** `ironxl export` scrubs and re-learns, then a leak scan refuses the export if any original value survives.

Details: [docs/security.md](docs/security.md)

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ Benchmarks

Synthetic ledger + linked statement (`python benchmarks/bench.py --cells 100000 1000000`). Ryzen 9 7900 (24 logical
CPUs), Windows 11, Python 3.13.5. `recreate+verify` includes independent recomputation of every formula. Every run
ended `verified` (structural, semantic and numerical). v0.10.0, without Excel:

| Workbook cells | learn | plan | recreate+verify | total | peak memory (main + engine workers) |
|---:|---:|---:|---:|---:|---:|
| 100,006 | 3.7–3.9 s | 4.3–4.6 s | 14.4–14.9 s | 22.6–23.4 s | 382 + 557 MiB |
| 1,000,006 | 47.1–47.3 s | 54.9–55.2 s | 146.5–146.6 s | 248.6–249.0 s | 3,007 + 645 MiB (3.57 GiB) |

With Microsoft Excel joining every verification (the default where it is installed): 100k recreate+verify
16.7–17.0 s (one run in four took 77.7 s; such one-off stalls with Excel have been seen before, cause not established), total about 25 s; 1M recreate+verify
150.1–150.6 s, total 252–253 s, 3,247 + 648 MiB (3.80 GiB). Planning ends with a dry run of the writer, so a plan
the writer would refuse is blocked at plan time; that costs about 2 s at 100k and 25 s at 1M.

The PRD time targets are met on this machine, with and without Excel: 100k-cell compile ≤30 s, 100k recreate+verify
≤20 s, a million cells in under 5 minutes. Peak memory at a million cells, engine workers included, is under 4 GiB;
in decimal units it is 3.83 GB without Excel and 4.08 GB with it, 2% over a 4 GB target (v0.9.0 measured 3.99 GB the
same day). Identical runs here have differed by up to about 30%. Details in
[docs/quality-gates.md](docs/quality-gates.md#benchmarks).

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ Status, honestly

IronXL **v0.10.0** passes **678 tests** (unit, golden, end-to-end, adversarial, mutation, differential and Hypothesis
property tests) on Windows, macOS and Linux × Python 3.10–3.13, plus a CI job that recomputes outputs in
**LibreOffice**, and the whole suite also passes on a Windows desktop with **Microsoft Excel** joining every
verification. The design goal is that IronXL never produces a confidently wrong workbook: what it cannot establish
independently, it sends to review.

- **Verified independently:** every output is recomputed by the `formulas` engine (and by LibreOffice or Microsoft Excel where installed),
  re-read by a different XML reader, re-translated by a second formula translator, and reconciled against a second
  reading of the source files. 16 kinds of seeded corruption are each caught.
- **Measured:** mapping precision is 100% on 800 synthetic cases (0 wrong bindings; 18% of held-out cases go to review).
- **Not done:** Microsoft Excel is tested on a Windows desktop only (CI runners have no Office; Mac Excel untested).
  Spills only Excel computes (SEQUENCE, some SORT forms) go to review, and rows are not inserted or deleted on a
  sheet holding a spill. Column insertion and partial-row shifts fail closed.
  Crosstab, transposed and multi-row-header regions are not detected. There is no client blueprint library or
  semantic assist.

Every capability, with its status and evidence: [docs/capability-matrix.md](docs/capability-matrix.md#engine-capabilities-evidence)
· gate-by-gate status: [docs/quality-gates.md](docs/quality-gates.md).

## ✦ Repository layout

```
ironxl/
  adapters/   guarded package access · data sources
  inventory/  parts · features · capability matrix · cell model
  formulas/   tokenizer · parser · references · translation · graph · built-in engine (~70 functions)
  infer/      regions · roles · periods · invariants · compiler
  ir/         blueprint / plan / report schemas · .ixl bundle · plan sealing
  mapping/    normalisation · optimal binding · record matching · calibration.json
  planner/    operations · policies · occupancy/collision analysis
  writer/     OOXML patcher · recreate
  verify/     verifier · independent translator (shadow) · source re-reader · reconciliation ·
              positional objects · calculation backends (formulas, LibreOffice, Excel) · diff
  runtime/    API · CLI · MCP · batch · sanitised export · trace
  ui/         local three-screen app
tests/        fixtures (synthetic generator with ground truth) · unit · e2e · security · property
benchmarks/   scale benchmark · mapping calibration corpus
examples/     annual_report: the acceptance scenario
docs/         architecture · schema · security · API · capability matrix · quality gates
```

<p align="center">
  <img src="docs/assets/divider.svg" width="100%" alt="">
  <br>
  <sub>MIT licensed · built for the people who close the books</sub>
</p>
