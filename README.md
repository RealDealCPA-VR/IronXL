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
| Formulas | Rewritten as text | **Parsed, translated with Excel semantics, re-checked by an independent oracle** |
| Charts, CF, validation, names, comments | Often lost | **Inventoried and remapped**, or the edit is blocked |
| "Done" means | It opened | **`VERIFIED`**: reconciled to the cent, graph clean, styles preserved, evidence attached |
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
    W --> V[Verify<br/>independent re-read<br/>parity · reconciliation · oracle]
    V --> O[(workbook + report.json<br/>exit 0 / 2 / 4)]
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
5. **Verify** re-reads the output with a *different* reader and certifies the run only when every check passes.

<p align="center">
  <img src="docs/assets/transform.svg" width="100%" alt="Reference 2025 transformed into recreated 2026 through the blueprint">
</p>

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ Quickstart

```bash
git clone https://github.com/RealDealCPA-VR/IronXL.git
cd IronXL
pip install -e ".[dev]"          # Python 3.10+; deps: openpyxl (pinned), lxml
python examples/annual_report/run_example.py
```

```bash
ironxl learn    reference.xlsx --out report.ixl
ironxl inspect  report.ixl --cell "TB!C5"           # why is this cell an input?
ironxl amend    report.ixl --rules rules.json        # approved corrections → blueprint v2
ironxl plan     report.ixl --data tb_2026_full.csv monthly_2026.csv --period 2026 --out plan.json
ironxl recreate plan.json --out recreated_2026.xlsx --verify
```

```python
import ironxl

bp     = ironxl.learn("reference.xlsx", out="report.ixl")
ironxl.amend("report.ixl", "rules.json")             # approved aliases / policies
plan   = ironxl.plan("report.ixl", data=["tb_2026_full.csv", "monthly_2026.csv"], period="2026")
result = ironxl.recreate(plan, output="recreated_2026.xlsx")
report = ironxl.verify(result)
assert report.status == "verified"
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
blueprint bp-34e9d91e0d8d71da v1  (reference.xlsx)
  sheets 4 | relevant cells 136 | formulas 34 | regions 5 | period 2025
  - tb-amounts-in-usd-4-86b4d24f: records on TB rows 4-11 (8 records, confidence 0.99)
  - income-statement-revenue-6-02b5e00f: mirror on Income Statement rows 6-7 (2 records, confidence 0.99)
  - income-statement-cost-of-sales-11-6a3f8dbc: mirror on Income Statement rows 11-11 (1 records, confidence 0.93)
  - income-statement-operating-expenses-16-e05fca0e: mirror on Income Statement rows 16-20 (5 records, confidence 0.99)
  - monthly-monthly-metrics-4-accad814: records on Monthly rows 4-15 (12 records, confidence 0.99)
  * charts x1: editable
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
blueprint bp-34e9d91e0d8d71da -> v2 (report.ixl)

$ ironxl plan report.ixl --data tb_2026.csv monthly_2026.csv --period 2026 --out plan.json
plan plan-7879cf987efceba7  status: REVIEW
  records: mapped 16, new 1
  operations: delete_rows 1, insert_rows 2, link_formula 1, set_value 43
  [review] incomplete_output: 6 dependent output(s) are incomplete because inputs are missing
  [review] missing_input: 'Insurance' (TB) is absent from the new data: marked unknown, old value not reused
  [info] inserted: new record 'Software' inserted into TB at row 12
  [info] no_comparative: no prior-period comparative for new line 'Software' (prior-period column); left blank
```

`ironxl recreate plan.json --allow-partial` writes a draft that is marked incomplete. It can never be certified.
</details>

<details open>
<summary><b>3 · Insurance supplied</b>: recreated and <code>VERIFIED</code> (exit 0)</summary>

```text
$ ironxl plan report.ixl --data tb_2026_full.csv monthly_2026.csv --period 2026 --out plan.json
plan plan-0790a2163a8866f2  status: READY

$ ironxl recreate plan.json --out recreated_2026.xlsx --verify
IronXL verification: VERIFIED
  mapped 17 | inserted 1 | missing 0 | quarantined 0 | conflicts 0
  formulas changed 10 | rows inserted 2 | rows removed 3
  calculation: verified via ironxl-builtin/1.0 (32 evaluated, 0 unverifiable)
  [ok  ] Package integrity: 19 parts readable; relationships resolve
  [ok  ] Package parity (no silent feature loss): 13 parts byte-identical, 6 edited
  [ok  ] Feature inventory parity: 16 feature instances preserved
  [ok  ] Untouched cells identical; only planned deltas: 124 reference cells traced through the row map; 44 planned edits
  [ok  ] Planned values written exactly (decimal): 44 planned cells checked
  [ok  ] Styles/layout preserved; new rows inherit exemplar style
  [ok  ] Every source record accounted for; totals reconcile exactly: region totals reconcile to the cent
  [ok  ] Formula/reference graph consistent: no new #REF!, cycles or dangling names; 10 reference formulas remapped
  [ok  ] Calculation equivalence (independent oracle): 32 formulas evaluated, 0 mismatches, 0 unverifiable
  [ok  ] Business invariants / controls: 2 invariants; 0 broken
```
</details>

What changed inside the workbook: *Software* was inserted into the trial balance **and** into the operating-expense
section of the income statement (`=TB!C12`). `=SUM(C4:C11)` grew to `=SUM(C4:C12)` because the blueprint knows the range
covers the region (Excel alone would not have grown it). The `TB_Balances` and `Months` names, the chart series, the data
validation and the conditional format all moved with their rows. The three surplus month rows were removed, and the
hidden control cells recalculated to `0`. The reference file's hash is unchanged.

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ What "verified" means

A run is `verified` only when **every** check passes. Anything uncertain is `review_required`, and anything wrong is `failed`.

| Check | Catches |
|---|---|
| Package integrity and parity | unreadable parts, broken relationships, **any part silently dropped** |
| Feature inventory parity | lost charts, names, CF, DV, comments, drawings, tables |
| Cell parity through the row map | any edit that the plan did not authorise |
| Planned values (exact `Decimal`) | float drift, wrong cell, formula injection (`=…` text stays text) |
| Style parity | lost formats in protected cells; new rows that don't match their exemplar |
| Source reconciliation | dropped, duplicated or invented records; totals off by a cent |
| Formula graph | new `#REF!`, cycles, dangling names, wrong reference translation |
| Calculation oracle | cached values that don't match an independent evaluation (unsupported functions → *unverifiable*, never "verified") |
| Invariants | broken controls such as "TB nets to zero" or "check cell = 0" |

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
| Prior-period column | roll forward / retain / clear by approved policy, otherwise review | guessed |

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ Interfaces

| | |
|---|---|
| **Python** | `ironxl.learn · inspect · explain_cell · plan · recreate · verify · diff · amend · rollback` |
| **CLI** | `ironxl learn · inspect · plan · recreate · verify · diff · amend · rollback · capabilities · ui · mcp` |
| **MCP** | `ironxl mcp`: JSON-RPC over stdio, tools `ironxl_learn/inspect/plan/recreate/verify/diff/amend`, paths confined to `IRONXL_WORKSPACE` |
| **UI** | `ironxl ui`: local **Learn → Recreate → Results** app on `127.0.0.1` with an exception queue and evidence download |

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

Details: [docs/security.md](docs/security.md)

<img src="docs/assets/divider.svg" width="100%" alt="">

## ✦ Benchmarks

Synthetic ledger + linked statement (`python benchmarks/bench.py`). Windows 11, 24 logical CPUs, Python 3.13.
Every run ended `verified`.

| Accounts | Relevant cells | learn | plan | recreate | verify |
|---:|---:|---:|---:|---:|---:|
| 1,000 | 5,009 | 0.45 s | 0.93 s | 0.11 s | 0.55 s |
| 10,000 | 50,009 | 4.77 s | 9.73 s | 1.33 s | 6.19 s |
| 25,000 | 125,009 | 12.54 s | 25.16 s | 3.42 s | 16.67 s |

## ✦ Status, honestly

IronXL **v0.4.0** passes **74 tests**: unit, golden, end-to-end, adversarial and Hypothesis property tests.
The tests cover the tokenizer round-trip, structural translation, mapping policies, the writer, the verifier and every interface.
Outputs are checked by an independent openpyxl re-read and IronXL's own package inspection. **They have not yet been
opened in Microsoft Excel or LibreOffice by the test suite.** A native calculation and render backend is on the roadmap.
Gate-by-gate status, including what is *not* yet measured: [docs/quality-gates.md](docs/quality-gates.md).

**Roadmap:** native Excel/LibreOffice backend · held-out mapping benchmark · column-axis structural edits ·
sanitised blueprint export · optional consented semantic assist.

## ✦ Repository layout

```
ironxl/
  adapters/   guarded package access · data sources
  inventory/  parts · features · capability matrix · cell model
  formulas/   tokenizer · parser · references · translation · graph · oracle
  infer/      regions · roles · periods · invariants · compiler
  ir/         blueprint / plan / report schemas · .ixl bundle
  mapping/    normalisation · binding · record matching
  planner/    operations · policies · preconditions
  writer/     OOXML patcher · recreate
  verify/     independent verifier · diff
  runtime/    API · CLI · MCP · trace
  ui/         local three-screen app
tests/        fixtures (synthetic generator with ground truth) · unit · e2e · security · property
benchmarks/   synthetic scale benchmark
examples/     annual_report: the acceptance scenario
docs/         architecture · schema · security · API · capability matrix · quality gates
```

<p align="center">
  <img src="docs/assets/divider.svg" width="100%" alt="">
  <br>
  <sub>MIT licensed · built for the people who close the books</sub>
</p>
