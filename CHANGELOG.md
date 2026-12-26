# Changelog

## 0.15.0 — 2026-12-26

Round fifteen. An adversarial reviewer built 13 new attacks on quarter and month periods, names, codes and dates; a
second reviewer looked for code to remove. Every wrong output that verified is now caught. Each fix has a test that
fails without it.

**One reading of periods, on both sides.** Labels, file names and `--period` are read by one grammar on each side:
years, FY/CY years, split years ("2025-26", one year, the second), quarters ("Q1 FY26", "2026Q1", "Q1/2026"), month
names ("Dec. 2026") and numeric months with two month digits ("2026-03", "03/2026", "202603", "tb_03_2026").
- A label with a period form the grammar does not read ("H2 2025", "P12", "Week 52", "Dezember", "Q4 2025-26",
  "Version 2026-1") is never rolled: it is review. Before, "Bilanz Dezember 2025" became "Bilanz Dezember 2026".
- A file named "tb_202603" is March's, not this period's when the plan is for January.
- `tests/test_rule_agreement.py` feeds 150 period strings, labels, keys and formulas through the planner's and the
  verifier's own implementations and requires the same answer. Two rules that had drifted apart caused several of
  this round's findings.

**Names read anywhere in a formula.** A column compared with a name is read by name wherever the comparison sits:
`SUMPRODUCT((A2:A9="Sales")*B2:B9)`, `FILTER`, `XMATCH`, `LOOKUP`, DSUM and GETPIVOTDATA as well as SUMIFS and
VLOOKUP. Renaming, respelling or dropping such a record is review, and a new category needs a line wherever SUMPRODUCT
breaks every category down. Before, a renamed record read through SUMPRODUCT verified with a total that had silently
lost it.

**Comparatives under a month or quarter roll.** A month-on-month sheet's "Dec 2025" column, rolled for January 2026,
binds to December's data, and the verifier checks the column against its header's month, not the plan's year. A sheet
per month (Jan/Feb/Mar) rolled to Q2 binds Jan to April's file, by the rolled title.

**Codes and fractions.**
- "6000.1" and "202603" are account codes, never months. Excel shows the code 6000.10 as "6000.1", and folding
  202503 and 202603 together as March would land one account's value on another's row.
- A column of whole numbers (35.2) fed fractions (0.352), or the reverse, is review; nothing from it is written.

**Dates** (also in df464b0).
- Dates in the data are read when unambiguous: native dates, ISO, month names, or a numeric order the table itself
  settles (a day above 12). Otherwise approve `region_policies.<region>.date_order` (`dmy` or `mdy`).
- A full date in a period label rolls ("as at 31 December 2025" becomes "31 January 2026" for a January plan); a
  month-end stays a month-end.
- Any other typed date of the reference year outside every region is review, unless approved as `period_date` (it
  rolls) or `assumption` (it is kept). Before, only 1 January and 31 December were looked at.

**Formulas.**
- DATEDIF is computed in both engines, matched to Excel on 3,990 cases. The 305 "YD" cases that cross February are
  refused and left for review.
- Without Excel, defined names that hold formulas are evaluated as in whole-workbook mode. A name whose formula fails
  leaves its readers unchecked, where it used to give `#REF!`.

**Less duplication.** The reader lists, period parsers and lookup regexes that each side kept in several places are now
one per side, and the second reviewer's removals are applied. The new rules still add about 360 lines net.

## 0.14.0 — 2026-12-26

Round fourteen. One reviewer forged plans; another built 13 new month-end workbooks (fixed assets, payroll,
commission, prepayments, intercompany, a 13-week cash flow, aged payables, fund accounts, a monthly pack, Excel
Tables, named ranges, two-row headers, drafts). Every wrong output that verified is now caught, and several dead ends
now offer a way on. Each fix has a test that fails without it.

**Quarters and months.** `--period` takes a quarter or a month as well as a year: `2026`, `FY26`, `Q1 2026`,
`2026-Q1`, `Q1-26`, `Dec 2026`, `December 2026`, `Dec2026`, `Dec-26`, `2026-12`, `12/2026`.

- A label names the new period at its own grain: "Sales commission Q4 2025" becomes "Q1 2026" for `--period
  "Q1 2026"`. Before, only years rolled, and it became "Q4 2026", which verified.
- A label finer than the period given (a quarter label with `--period 2026`) is left as it was, for review: give the
  period as a quarter.
- Labels that form a series (Jan/Feb/Mar sheets, Q1–Q4 columns, "Jul 2024 - Jun 2025") move by the period's step in
  their own unit: with `--period "Q1 2026"`, "Sales Q4 2025" / "Compared with Q3 2025" become "Q1 2026" / "Q4 2025".
  Under a year period they keep their quarter or month. A series that cannot move exactly is review.
- A roll within a year (Q1 to Q2) is a roll: typed values under the rolled label, dated headers and an opening
  balance that nothing feeds are review.
- A data file named for another quarter or month is not this period's.

**Binding by name.** Sheets with the same layout (one per month, one per entity) bind by what the file names say
("tb_jan_2026", "uk_ltd_dec2026"), never by order; the verifier flags a table named for one sheet that feeds
another. A field headed by a date is never fed from a column headed by another date.

**Errors in drafts and in data.** An error the new data itself produces (a negative attainment below a tier table's
first bound gives #N/A, as in Excel) is review, naming the cells; it used to fail. Errors over inputs a draft
declares missing are review too. Any error the second engine does not compute the same way still fails.

**Excel Tables and double negation.** The second engine computes structured references (`Orders[Qty]`, `[@Qty]`,
`[[#This Row],[Qty]]`, `#All`/`#Data`/`#Headers`/`#Totals`, column ranges) from the workbook's own table
definitions, and the writer fills their cached values. `--(x)` is computed correctly: the engine used to cancel it, so
`SUMPRODUCT(--(Revenue<Costs))` gave 0 and a wrong cached 0 could verify.

**Dead ends with a way on.**
- A rate column mixing "20%" and bare numbers: only the ambiguous values are invalid, a bare 0 is 0, and a column
  that cannot be read at all gives one review saying why.
- A CSV saved by Excel as Windows-1252 is read, with a note.
- An abbreviated name ("Mgmt Fee" for "Management Fee") is proposed as an alias.
- A block of fixed parameters that no data file could feed is proposed `source: none`.
- The absence proposal lists its options.
- When history was given but a comparative is a formula total, the message says so instead of asking for history
  again.

**Names read by formulas.**
- A source name written in the workbook's spelling ("Harbor Co." as "Harbor Co", folding case, punctuation and
  "&"/"and") is said in an info item. Where a formula looks that column up by name, it is review: the record would be
  counted under the workbook's name. Approve it with `reclassify` (a category) or `aliases` (a key). The verifier
  checks it independently.
- A new category waits for a line only where the formulas break down every existing category by name. A single
  `SUMIFS(…,"Harbor Co")` leaves other categories without lines too, so a new customer is placed. A complete
  breakdown without a line for the new category is now caught by the verifier too; before, it passed.
- Excel Table references (`Orders[Customer]`) count as reading a column by name, exactly as their A1 ranges do.

**Names, units and forged plans.**

- **A renamed name that formulas look up** (`SUMIF(…,"Sales",…)`): kept, with a review saying the formulas must
  change; the verifier fails an output where the looked-up name is gone. A promotion that leaves the old grade on
  other rows is still data.
- **Units and currencies in other words:** kEUR, TEUR, Tsd., Mio., Mrd. and any ISO 4217 code (SEK, CAD…), and named
  currencies such as "Canadian dollars", are read wherever a source states them; English words that are also codes
  (ALL, TOP, TRY) are not.
- **Last period's number typed as a formula** (`=12*6250`) under a rolled label is review, as a typed number is.
- **A literal "%" in a number format** (`0.00"%"`) is text: the field holds points.
- **The same data as last period** is questioned again when a record came or went, if its values are distinctive.
- **A source with no records** needs `region_policies.<region>.empty: "allowed"`.
- **Forged plans:** labels written where no data feeds them, inputs relabelled to hide a deletion, unknown input
  roles, and a bundle other than the plan's are refused.

## 0.13.0 — 2026-12-26

A thirteenth review round. One reviewer forged plans, one ran new end-to-end workbooks (VAT returns, bank
reconciliations, headcount, loan and lease schedules, quarterly packs, budget against actual, batch over several
entities, the browser UI), one looked for code to remove. Six wrong outputs they got through, four of them without
forging anything, are now caught, and each fix has a test that fails without it. 817 tests (from 779); timings
and memory unchanged (docs/quality-gates.md).

**No longer verified:**
- **Last period's numbers under this period's label:** a typed value outside every region (a one-line Overheads or
  Tax between subtotals, a lease's commencement date) kept unchanged under a period label rolled to the new year
  goes to review, in the plan and in the verifier, unless approved as an assumption (`role_overrides`). A schedule's
  own numbering (Year 1, 2, 3…) is not such a value.
- **Units stated outside the columns:** a scale or currency a source states in a title line, its file name or its
  JSON metadata ("USD thousands", `tb_2026_in_thousands.csv`, `{"currency": "EUR"}`) now applies to every column
  that states none of its own; a mismatch with the workbook is review, never converted.
- **"%"-headed source columns:** a column headed "Margin (%)" holding 0.8 was written as 80%. Values without "%"
  signs are read as points only when every one is above 1; otherwise review.
- **Formulas written anywhere:** a forged plan could overwrite a total or add a stray formula. A generated formula
  may only land where the reference repeats one: a new row's formula column or a region row's own pattern.
- **A second input file dropped:** every current input must be bound, or its records are unresolved; a record
  deleted while any current input holds it fails.
- **An ignored column the workbook reads:** ignoring "Grade" to silence a promotion verified a stale grade. A
  column headed like a field must agree with the output on every matched row.
- A plan made for other blueprint bytes fails verification.

**Dead ends removed:**
- **Lists replaced each period** (VAT returns, deposits in transit): every old row removed and new rows inserted,
  formula columns included (the formulas are copied from the old row before it is deleted). A list left with no rows
  is one review proposing absence `zero`; a header-only CSV is a valid source of no records.
- **Changed names and grades:** a bound label of a known record (a promotion from G1 to G2, a renamed account) is
  written like any value; a change of group or category still needs `reclassify`.
- **Codes with a year in them:** `INV26-0001` is never a rename of `INV25-0001`, and several new keys are never
  proposed as aliases of one old key.
- **Parameter tables:** "7.25%" in one row no longer makes "250000" in another unreadable; each value is read against
  its own row's format, and a date among numbers is that record's question only.
- **"Same data as last period?"** asked only when nothing changed at all.
- **Expansions** are proposed only where the writer could add the row.
- **Batch:** a missing input rejects only its own job; the batch exits 2 when jobs only need review, 4 when one
  failed. **UI:** malformed requests get 400, not 500; `/api/plan` accepts `history`.

## 0.12.0 — 2026-12-26

A twelfth review round. One reviewer forged plans in new ways, one built new accounting workbooks (cash flow,
fixed assets, receivables ageing, consolidation, monthly columns, messy CSVs). The 12 wrong outputs they got through,
one of them reachable by approving IronXL's own proposals, are now caught, and each fix has a test that fails without
it.

**No longer verified:**
- **Long-format sources:** a long-format source (one row per account and month) bound to Jan..Dec columns put the
  annual total in every month. Such sources are now not bound (review). One column may feed only one field: amend
  refuses it, the planner never proposes it, and the verifier fails it.
- **Values the plan asserted, now checked by the verifier itself:**
  - the period the data is for (from file names, year columns and headers);
  - that duplicates were summed only under an approved `sum`;
  - currencies, from number formats and the region as well as headers;
  - that a history file is not the current file and is for its declared year;
  - that every source column plays the role it is listed under.
- **Signs:** a new statement line linked with a sign its group does not use fails, or goes to review where the
  group mixes signs. A comparative's sign comes from the workbook, never from the plan.
- **Retained comparatives** must equal the reference, and period labels may change only in their years.
- **New rows** take planned values only in their data columns.
- **Absent records:** an absent record left blank, or a row the approved `remove` policy should have deleted, is never
  verified.

**Dead ends removed:**
- **Invoice-level keys:** composite keys (customer + invoice) bind, remove paid invoices, and never propose an alias
  of a key to itself.
- **Next period's file:** found by its name with the years set aside, so an approved `NL01_tb_2026` carries to
  `NL01_tb_2027`.
- **Messy CSVs:** decimal-comma columns, title lines above the header, and trailing total rows (with an `ignore_keys`
  proposal) are read.
- **Ambiguous bindings:** entity files named after their sheets, and side-by-side blocks whose headers match exactly,
  bind without approval.
- **Year-to-date data:** months the data does not report follow an approved `null_policy`, which the plan now
  proposes.
- **Rules:** contradictory rules, and rules naming an unknown region or field, are refused instead of being ignored.
  Proposals no longer contradict each other.

## 0.11.0 — 2026-12-26

An eleventh review round: one reviewer used IronXL end to end as an accountant would, one forged plans and
corrupted outputs to make the verifier accept wrong workbooks, one looked for code that could go. Each of the 21
wrong outputs it got through is now caught, and each fix has a test that fails without it.

**The verifier now checks, independently of the plan:**
- **Where values go:** a planned value may land only on an input or comparative cell of a record row, a recorded
  period label, or a new row. Totals, links, labels and titles overwritten with numbers fail.
- **Whose comparative it is:** a comparative must come from the same record's row of the reference or of the
  history file, not just from the right column or period.
- **Statement lines:** a line deleted while its record is still in the source fails.
- **Every way a region is totalled:** one-row group blocks, totals over the header or spacer rows, and totals written
  as a chain of cells (`=B4+B5+…`, `SUM(B4,B5,…)`) must all read the new rows.
- **Statements that look records up by name** (VLOOKUP, INDEX/MATCH, SUMIF): a record with no line, or a line whose
  record is gone, goes to review.
- **Carried and unsourced rows:** a carried-forward value must equal the reference's own, and every row of a records
  region must be a source record or a record of the reference.
- **Column bindings:** a source column bound to a field whose header it does not match (Budget into Actual) fails
  unless that binding was approved; a currency or scale column cannot be hidden as a label.
- **New records:** whether a record is new is decided by the reference, not by the plan, so a category change always
  needs an approved reclassification.

**Planning:**
- **Held for review:** a new record in a one-person group block, and records added to or removed from a region
  that other lines look up by name, go to review instead of being written without their line.
- **Chain totals:** the writer refuses to translate a chain of single cells into which a row is inserted, so the
  plan is blocked instead of silently leaving the row out.
- **Percentages:** a column headed "%" that holds percentage points takes "7.5%" as 7.5; bare fractions sent to it
  go to review.
- **Period-stamped headers:** "Actual 2026" binds to "Actual FY2025" when the years are the plan's and the
  reference's, so a budget-vs-actual sheet rolls forward year after year, its prior-year column from the column
  headed like it.
- **Balanced totals:** a total that is exactly zero in the reference (a balanced trial balance) must stay zero, so a
  sign-flipped export goes to review.
- **Proposals:** conflict, expansion and null-value exceptions now carry `amend`-format proposals, and every
  section sharing a header row is asked about its comparative column in the first plan, not one per round.
- **Lookups as parameters:** one cell reading a record by name (a rate, a parameter) no longer holds a new record
  for review; only lines that look records up one by one do.

**Fixes:**
- **Uncalculated formulas:** a formula the reference never calculated (a workbook saved by a library) gets its
  result in the output.
- **Blank tokens:** "N/A" reads as blank in any case.
- **Diff:** added and removed formulas are shown with their "=".
- **Batch:** a job verified after an earlier rejection no longer leaves its rejected copy behind.
- **CLI:**
  - `python -m ironxl` works;
  - `inspect --cell` without a sheet is an input error;
  - a history period not before the plan period is refused.
- **Lint:** ruff's rules are pinned, so a newer ruff cannot fail CI.

**Less code:** a separate review found no dead subsystem; its duplicate helpers, unused parameters and fields, and
stale comments were removed. With the new checks the package grew by 331 lines net (+749 / −418); the tests by
495 (731 tests).

## 0.10.0 — 2026-12-26

A full code review in ten independent rounds, each finding reproduced before it was fixed and covered by a test
that fails without the fix. Expected values for the formula engine were checked against Microsoft Excel itself.

**Verification can no longer be fooled by:**
- **Package and objects:** an edit anywhere in the package. Comparison is now default-deny: every part must equal
  the reference except the edits the plan predicts, translated in place. This covers:
  - content types, relationships, workbook settings (date1904, calcPr, views), sheet views, page setup, columns
    and row attributes;
  - extension rules, chart series order (chartsheets and chartEx too), table settings, rich text and notes.
  Workbooks whose rows or cells are stored out of order, twice, or beyond the stored used range fail.
- **Values:** a cached FALSE where a number belongs, constants changed within a rounding tolerance, planned text
  stored as a number, or a styled blank cell deleted.
- **Plans and links:**
  - a plan that was edited and re-sealed: verify now re-derives it, as recreate does;
  - an external link or macro part stored under another name: it is detected by relationship and content type,
    and the engines never follow it.

**Never a confidently wrong value:**
- **Source parsing:**
  - '1,5', '1.234,56', a dot-thousands '1.100' in a decimal-comma or undecided column, a currency other than the
    region's, a column mixing currencies or '%' with bare numbers, and numbers beyond Excel's range are unreadable
    (review), never misread;
  - stale XLSX dimensions no longer drop source rows;
  - duplicate XLSX headers are refused.
- **Periods:**
  - month, quarter and week keys keep their year, two-digit years included;
  - data from another year is quarantined, never written under the new label;
  - fiscal axes are recognised only when they wrap from December to January;
  - the reference year comes from titles and headers, not from notes.
- **Formula engine:** dozens of Excel semantics fixed or refused instead of guessed:
  - blank comparisons, criteria (`<>`, wildcards, booleans), errors inside conditional sums, and range shapes
    beyond the used area;
  - 15-digit text and rounding, empty arguments, implicit intersection, and INDEX/XLOOKUP returning references;
  - relative and unknown names, and characters outside the basic plane;
  - approximate VLOOKUP/HLOOKUP/MATCH on cleanly sorted tables, and IPMT/PPMT, both checked against Excel;
    unsorted or mixed lookup vectors are refused.
  - ranges that end in the sheet's last row or column, which the `formulas` engine misreads, are reported as
    not covered instead of failing.
  Crashes on overflow, complex results and malformed input are gone.
- **Dependency graph:** INDIRECT, OFFSET, table names and computed ranges now count as reading everything, so
  their caches are recomputed instead of kept stale.

**Verification that does not trust the plan:** the verifier now checks, from the blueprint, the approved rules and the
re-read sources alone, that:
- every row of a records region keeps its formula pattern (a running total that skips or reads a new row fails);
- a range, name, chart series, validation or format that read all rows of a region, a section or one group's block
  reads exactly those rows in the output;
- a new statement line sits in a section that its group filter, an approved `sections` rule or the only candidate
  section allows, and no record is linked twice;
- a comparative column comes from data supplied for that period, and current-period labels and titles name the new
  period;
- categories change only by an approved reclassification, to a category the region has;
- cached results agree to one part in 10^12 (was 10^9, which allowed whole units on ledgers in the billions).

**Records that change between periods:**
- **Leavers, joiners and transfers:** a new row takes its formulas from the nearest row that survives, and the
  verifier independently requires every new row to carry them. A record that moves to another group is held, never
  deleted; `region_policies.<region>.reclassify` approves the move.
- **Keys:** names that differ only by accents go to review with an alias proposal; keys that normalise alike
  (AA+, AA, AA-) fall back to their exact text; FY25, split years (FY2025/26), year-stamped file names and
  quarter/week labels fold to one period.
- **Bindings:** approved bindings are checked for scale, unit, currency and period like automatic ones, and the
  verifier checks scale independently. Fixed tables (rates, tiers) can be approved with
  `region_policies.<region>.source = "none"`; their values must then stay unchanged.
- **Subtotals and accounting:** reclassified, renamed, subtotal, malformed and historical-conflict records go to
  review; every record and field is accounted for on both sides.
- **No failure at recreate:** planning ends with a dry run of the writer on the planned operations, so a plan the
  writer would refuse is blocked at plan time, not at recreate.

**Writer:**
- **Row insert/delete:** these are remapped as Excel does or refused:
  - hyperlink targets, table formulas and sorts, CF and validation formulas;
  - drawing anchors (including AlternateContent and move-but-don't-size objects), VML notes and merges.
  Threaded comments, pivot tables, partial array formulas, and deleting a table's header or all its data rows
  are refused.
- **Shared formulas:** they are expanded before a cell in their group is edited or recalculated.
- **Many edits at once:** a run of row deletions is applied in one pass, and a formula moved by several edits keeps
  an up-to-date cached value.
- **Formulas inside a growing region:** a running balance (`SUM($B$4:B6)`) stays on its own row, a range ending at
  the region's absolute last row grows, array formula ranges never grow, and anything else is refused.
- **Caches after row edits:** results that depend on position (`SUM(A:A)`, `INDEX`, `ROW()`) are recomputed or
  cleared, never left stale.
- **Escapes and numbers:** text Excel would decode as an escape (`_x0041_`) and non-finite numbers are refused.
- **calcChain and used range:** calcChain is dropped whenever anything changes, and the used range is updated.

**Safety:**
- **Engines and paths:**
  - the local engine no longer rounds formula results it is fed;
  - hidden defined names no longer break the `formulas` engine;
  - learn, plan, recreate and verify refuse to write over any of their inputs;
  - workspace confinement now checks the path that is actually loaded.
- **Sanitized export:** it removes numbers inside formulas and names, headers and footers, ISO dates, numeric custom
  properties and the thumbnail. Small whole numbers in formulas (below 100) are kept as structure.
- **UI, MCP and timeouts:**
  - the UI rejects a missing or negative Content-Length;
  - the MCP server survives malformed requests;
  - engine workers time out, and Excel's private copy and LibreOffice's processes are always cleaned up.

**Less code where it could go:** dead functions, duplicate helpers and unused parameters were removed, and ruff now
runs in CI. The package grew by about 2,200 lines net (+3,988 / −1,798), almost all of it in checks that refuse or
verify; the tests grew by about 3,900 lines (678 tests, from 259).

## 0.9.0 — 2026-12-25

Spills and array formulas are recalculated and checked whole (0.8.0 sent every multi-cell array to review).

- **Excel supplies the whole array result.** When the data feeding a spill (FILTER, UNIQUE, SORT, …) or a legacy
  array formula changes, Excel computes it on a private draft and IronXL stores every cell of the result, resizing
  a spill to the size Excel gave it. A spill that shrinks leaves its old cells empty; a spill is never written over
  other content (Excel reports #SPILL! there, and verification fails). Formulas that read the spilled cells are
  recomputed, including ones reading cells a spill only reaches after it grew.
- **A second engine checks it.** The `formulas` engine recomputes each array formula from its precedents, at the
  size of its own result, and every cell and the spill size must match. Excel alone never certifies an array
  result (it supplied it): spills `formulas` cannot compute (SEQUENCE, SORT with an omitted argument) go to review.
  Array formulas that read their own result are never certified this way.
- **New verifier rules:** a stored result left outside its formula's range fails (`cell_parity`), as does a spill
  laid over other content; a legacy array formula's range may not change size; a spill of the wrong size or with
  a wrong cell fails (`calculation`). Where the `formulas` engine returns an error and Excel a result (a function
  it does not support), that is no longer a mismatch: it is not evidence either way.
- **Without Excel**, the stale results of a recalculated array are removed (never left in place) and the array,
  and what reads it, go to review.
- **Fixed (also affected 0.8.0's fill):** errors Excel cannot store as plain codes (#SPILL!, #CALC!, #FIELD!, …)
  were written as such, producing a file Excel refuses to open. They are now left for Excel to compute on open.
- Cells a spill grows into keep the grid's format (row or column style).

## 0.8.0 — 2026-12-25

Excel is the primary target. Found by running workbooks saved by Excel itself through IronXL:

- **Fixed: TODAY/NOW/RAND failed verification.** A workbook saved on one day failed the next, because the
  stored date no longer matched. Results of TODAY, NOW, RAND, RANDBETWEEN, RANDARRAY, CELL and INFO (and
  everything computed from them) are no longer compared with their stored values; their formulas are still
  checked exactly, and wrong results next to them are still caught.
- **Fixed: LET and LAMBDA formulas failed as "references to undefined names"** (Excel stores their parameters
  as `_xlpm.` names).
- **New check: the output must open in Microsoft Excel.** IronXL's own reader accepted files Excel refuses
  (the same cell written twice, rows out of order). Such an output now fails; if Excel refuses the reference
  as well, it goes to review instead.
- **Excel supplies results IronXL's own engine cannot compute** (LET, LAMBDA, newer functions; TODAY/NOW/RAND
  are refreshed), on a private draft before verification. Excel never certifies a result it may have supplied:
  `formulas` or LibreOffice must agree, otherwise the cell goes to review. Without Excel such results are left
  blank and go to review, as before.
- **Excel takes part automatically** wherever it is installed (`IRONXL_EXCEL=0` leaves it out). The test suite
  runs without it unless `IRONXL_EXCEL=1`.
- **Tightened: array formulas that fill several cells** (legacy CSE arrays and spills such as SORT or FILTER)
  are never certified: only their first cell is recomputed, so the rest of the range and its size are not
  checked.
- Excel's shutdown is awaited in the background (an instance that has not exited within 30 s is ended; a hung one
  at once), and its peak memory is reported. With Excel on: 100k recreate+verify 15.8–18.9 s, 1M end to end
  216 s; Excel returns all 200,003 results of the 1M workbook in 4–6 s at 289 MiB.

## 0.7.0 — 2026-12-25

- **Microsoft Excel as an independent calculation backend** (Windows desktop, opt-in: `--backend excel` or
  `IRONXL_EXCEL=1`; `pip install ironxl[excel]` adds `pywin32`). A separate hidden Excel instance in a worker
  process opens a private read-only copy with macros forced off and links never updated, recalculates it fully
  (`CalculateFullRebuild`), returns every formula result and closes without saving; on a timeout only that Excel
  process is ended. Workbooks that could make Excel reach the network or run code (external links, connections,
  data types, data models, VBA, macro sheets, ActiveX, embedded objects, web/cloud/RTD/CALL functions) are refused
  before Excel starts → review.
- Tested against real Excel 16: values and error codes, certification of a correct output, a tampered cache caught,
  refusals never start Excel, no process left behind; the whole suite also passes with Excel joining every
  verification. Fake-worker tests cover hangs, crashes and garbled replies (nothing certified) on every platform.
  CI runners have no Office, so Excel is exercised locally only.
- 1M cells: Excel recomputes 200,003 formulas in 65 s (the bundled engine: 23 s); 100k: 1.9 s (3.9 s).

## 0.6.0 — 2026-12-25

Scale release: the million-cell targets, without weakening verification.

- **Calculation check that scales.** Above 20,000 formulas the `formulas` engine recomputes each formula from its
  precedents' cached values (local-consistency mode) instead of building one whole-workbook graph. Sound by
  induction over the acyclic dependency graph: every cached value agrees with its formula, so all agree with a full
  recalculation. Independence is kept: the engine's own parse decides which ranges a formula reads, and a formula is
  certified only if every non-empty cell in those ranges was supplied. Cycles, INDIRECT/OFFSET/CELL/INFO, arrays,
  data tables, external and 3-D references and precedents without a cached value are *not covered* → review. Runs
  in dedicated worker processes (`python -m ironxl.verify.engine_local`), not `multiprocessing`. Differential tests
  against whole-workbook mode; tampered caches caught in both.
- **One-pass workbook reader.** The two openpyxl loads (formulas, then cached values) are one parse; style
  attributes are cached per style. Field-by-field equivalence tests against the old two-load reader on edge,
  1904-epoch, random, fixture and example workbooks.
- **Blueprint I/O without the dict tree.** Canonical JSON is streamed (bundle part and semantic hash), byte-identical
  to the previous output so existing bundles, hashes and plan seals stay valid. Decoding is cached per class,
  records use slots and share repeated strings. Previous versions stay compressed until a rollback reads them;
  `amend` on a path no longer copies the whole blueprint.
- **Less memory per cell.** Cell models keep their ten style attributes in one tuple shared by every cell with
  that style; openpyxl's cell graph is released as soon as the model is built; package parts over 1 MiB are not
  held for the whole call.
- **Garbage collection during bulk work.** Inside a public API call, large structures that live for the whole call
  are built without cyclic collections and then excluded from them (`gc.freeze`), undone when the call returns;
  a host that uses `gc.freeze` itself, or has disabled the collector, is left alone. On CPython 3.12 the
  interpreter fills the permanent generation itself, so this rarely engages there (correct, somewhat slower).
- **Faster hot paths, same output.** Canonical JSON written record by record (Hypothesis- and mutation-tested
  against the previous encoder), key normalisation memoised, sheet feature scan without a `QName` per element,
  single-cell and per-job memoised coverage checks in local-consistency mode.
- **Measured memory.** Benchmarks report peak RSS of the main process and of every engine worker.

## 0.5.0 — 2026-12-25

Safety release: closes the review of 0.4.0 (false verification, silent data loss, wrong-period carryforward,
unsafe mappings, destructive structural edits). Behaviour changes are deliberate and fail closed.

- **Independent verification, three statuses.** `structural`, `semantic` and `numerical` are reported separately;
  a run is `verified` only if all three are. Numerical certification now requires an engine the writer does not use
  (the `formulas` package, bundled; LibreOffice headless, optional and exercised in CI); the built-in engine is a
  self-check only. Exact formula comparison through an independent translator (whitespace and literals preserved),
  generated formulas derived independently, mirror links checked against the record they must point to, styles
  checked against the *planned* exemplar, positional objects (names, tables, charts, validations, formats, merges,
  notes) compared exactly, unauthorised deletions, new Excel errors. Mutation suite of 16 seeded corruptions.
- **Plan integrity and promotion.** Sealed plans (content hash, strict schema), re-derivation before execution,
  workspace containment of the paths inside a plan, verification in a staging file and atomic promotion; failed
  output quarantined. `recreate` always verifies (`--verify` is implied).
- **Period-indexed comparatives.** A comparative column is rolled by the period delta and filled only with data for
  the period on its label: from the reference column of that period or a `history` dataset; otherwise
  `historical_unavailable` and blank. Value provenance is recorded and verified.
- **Non-destructive structure.** 2-D column blocks split side-by-side tables; row insert/delete is preflighted
  against an occupancy map (foreign cells, merges, tables); every deleted cell is listed and authorised.
- **Safe mapping.** Globally optimal assignment with "unassigned" option, unit/currency/scale/period/type
  compatibility, competing candidates → review (rivals now come from raw scores: a higher threshold can no longer
  hide them), composite identities for repeated keys, duplicate targets never filled, no remaining-column fallback.
  Thresholds calibrated on a 400-case synthetic corpus and confirmed on 400 held-out cases: 0 wrong bindings
  (the 0.4.0 defaults made 24/400).
- **Field-level reconciliation.** Column dispositions and value accounting, unconsumed columns, malformed records
  and incomplete aggregates surface as review; the verifier re-reads every source independently and reconciles
  each value to the cell it landed in.
- **Formula engine.** SUBTOTAL hidden/filtered/nested semantics fixed; XLOOKUP/XMATCH (exact), COUNTIFS,
  AVERAGEIF(S), MAXIFS/MINIFS, HLOOKUP, IFS, SWITCH, IS*, DATE/YEAR/MONTH/DAY/EDATE/EOMONTH, PMT/PV/FV/NPV, PRODUCT,
  MEDIAN, SQRT, POWER, LN, EXP, LOG10, SIGN, MID, SUBSTITUTE, EXACT. Unparseable syntax is unverifiable, never a crash.
- **Sanitised export** (`ironxl export`), **batch execution** (`ironxl batch`), **per-job UI isolation**,
  `--history` / `--workspace` / `--backend` options, MCP `history` and workspace confinement of plan internals.
- New dependency: `formulas==1.3.4` (see `docs/security.md`).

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
