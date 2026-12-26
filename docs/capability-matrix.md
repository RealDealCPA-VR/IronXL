# Capability matrix

Generated from `ironxl/inventory/capability.py` (`ironxl capabilities`). Backend: `ironxl-ooxml-patch/1`.

Status meanings: **editable** = changed and remapped under structural edits with certified semantics; **preserve-only** = kept byte-identical when untouched, edits that would affect it are blocked; **unsupported** = affected operations fail closed; **requires-backend** = needs an external certified engine.

| Feature | Status | Structural edits on same sheet | Notes |
|---|---|---|---|
| `activex` | **preserve-only** | blocked | kept; anchors not remapped |
| `array_formulas` | **editable** | allowed | ranges translated; edits splitting an array are blocked; results recalculated by Excel and checked whole by a second engine |
| `auto_filters` | **editable** | allowed | range translated |
| `calc_chain` | **editable** | allowed | dropped after structural edits (a cache Excel rebuilds); planned delta |
| `cell_metadata` | **preserve-only** | allowed | kept |
| `chart_user_shapes` | **preserve-only** | allowed | kept |
| `charts` | **editable** | allowed | series/category references translated; caches marked stale |
| `chartsheets` | **preserve-only** | allowed | kept; chart references translated |
| `col_breaks` | **preserve-only** | allowed | row edits do not affect column breaks |
| `column_insertion` | **unsupported** | allowed | horizontal expansion is not yet certified |
| `comments` | **editable** | allowed | note anchors shifted in comments and VML parts |
| `conditional_formats` | **editable** | allowed | sqref and rule formulas translated |
| `connections` | **preserve-only** | allowed | kept; never refreshed |
| `controls` | **preserve-only** | blocked | kept; anchors not remapped |
| `custom_xml` | **preserve-only** | allowed | kept byte-identical |
| `data_model` | **requires-backend** | allowed | Power Pivot model kept; never refreshed |
| `data_table_formulas` | **preserve-only** | blocked | what-if data tables cannot be remapped safely |
| `data_validations` | **editable** | allowed | sqref and list/formula references translated |
| `defined_names` | **editable** | allowed | references translated under structural edits |
| `dialogsheets` | **preserve-only** | allowed | kept |
| `drawing_refs` | **editable** | allowed | drawing anchors shifted with rows |
| `drawings` | **editable** | allowed | two/one-cell anchors shifted; absolute anchors untouched |
| `dynamic_array_formulas` | **preserve-only** | blocked | spills recalculated by Excel (every cell and the spill size) and checked by a second engine; rows are not inserted or deleted on their sheet |
| `embedded_objects` | **preserve-only** | allowed | kept byte-identical |
| `external_links` | **preserve-only** | allowed | kept; never refreshed |
| `external_relationships` | **preserve-only** | allowed | kept; never fetched |
| `file_sharing` | **preserve-only** | allowed | kept |
| `form_controls` | **preserve-only** | blocked | kept; anchors not remapped |
| `header_footer` | **preserve-only** | allowed | kept verbatim |
| `hidden_sheets` | **preserve-only** | allowed | visibility state preserved |
| `hyperlinks` | **editable** | allowed | cell anchors shifted |
| `legacy_drawing_refs` | **editable** | allowed | see vml_drawings |
| `media` | **preserve-only** | allowed | images kept byte-identical |
| `merged_cells` | **editable** | allowed | shifted; exemplar-row merges replicated on inserted rows |
| `ole_objects` | **preserve-only** | blocked | kept; anchors not remapped |
| `page_setup` | **preserve-only** | allowed | kept verbatim; print areas live in defined names |
| `persons` | **preserve-only** | allowed | kept |
| `pivot_cache_records` | **preserve-only** | allowed | kept |
| `pivot_caches` | **requires-backend** | allowed | edits inside a pivot source range are blocked |
| `pivot_tables` | **requires-backend** | allowed | kept; refresh needs a certified backend; caches flagged stale |
| `print_options` | **preserve-only** | allowed | kept verbatim |
| `protected_ranges` | **preserve-only** | blocked | kept verbatim |
| `query_tables` | **preserve-only** | blocked | Power Query / query tables are not refreshed |
| `recalculation` | **requires-backend** | allowed | caches refreshed by the built-in engine (~70 functions); certification needs an independent engine: `formulas` package (bundled), LibreOffice headless, or Microsoft Excel (used automatically where installed; `IRONXL_EXCEL=0` leaves it out). Results the built-in engine cannot compute are supplied by Excel and certified only when a second engine agrees |
| `row_breaks` | **editable** | allowed | page breaks shifted |
| `shared_formulas` | **editable** | allowed | de-shared into equivalent individual formulas before edits |
| `sheet_protection` | **preserve-only** | allowed | never bypassed; locked cells are not edited |
| `signatures` | **unsupported** | allowed | any edit invalidates a digital signature; blocked unless policy allows |
| `slicers` | **preserve-only** | blocked | kept |
| `sort_states` | **preserve-only** | allowed | kept |
| `sparklines` | **preserve-only** | blocked | sparkline ranges are not remapped |
| `table_parts` | **editable** | allowed | see tables |
| `tables` | **editable** | allowed | table ranges translated; structured references are name-based |
| `threaded_comments` | **preserve-only** | blocked | modern threaded comments are not remapped |
| `timelines` | **preserve-only** | blocked | kept |
| `unknown_parts` | **preserve-only** | allowed | unrecognised parts kept byte-identical |
| `vba` | **preserve-only** | allowed | macro binary kept, never executed; structural edits blocked (macros may address cells) |
| `very_hidden_sheets` | **preserve-only** | allowed | visibility state preserved |
| `vml_drawings` | **editable** | allowed | note shape anchors shifted |
| `workbook_protection` | **preserve-only** | allowed | kept verbatim |
| `worksheets` | **editable** | allowed | cells, values, formulas, styles by reference |
| `x14_conditional_formats` | **preserve-only** | blocked | extension-list rules are not remapped |
| `x14_data_validations` | **preserve-only** | blocked | extension-list validations are not remapped |
## Engine capabilities: evidence

Every row names the tests or measurements that establish it. "Fails closed" means the engine detects the
situation and produces a blocking or review exception instead of an output that could be certified.

| # | Capability | Status | Evidence |
|---:|---|---|---|
| 1 | Period-indexed comparatives (rollforward by year delta; FY*n* data only under an FY*n* label; multi-period history datasets) | **Supported** | `test_e2e.py::test_reuse_blueprint_with_new_dataset_no_manual_mapping` (2027: unavailable → `historical_unavailable` + blank; with `history={"2026": …}` → verified, provenance FY2026); verifier `historical_provenance`; mutations `comparative_relabelled`, `comparative_value_altered` |
| 2 | Non-destructive structural edits (2-D occupancy, collision preflight, per-cell deletion authorisation, foreign regions intact) | **Supported for full-row insert/delete.** Partial-row (scoped) shifts: **fails closed** (`structural_collision`) | `test_p0_safety.py` (delete/insert collisions blocked, below-layout verified with `authorized_cells`); verifier `deletions`, `cell_parity`; mutation `foreign_cell_deleted` |
| 3 | Independent verification: separate structural / semantic / numerical statuses; numerical certified only by an engine the writer does not use | **Supported** with `formulas` (bundled), LibreOffice headless (CI job `native calculation · LibreOffice`) and **Microsoft Excel** (Windows desktop with Excel and pywin32, used automatically where installed, `IRONXL_EXCEL=0` to leave it out; tested locally, not on CI runners, which have no Office). An output Excel refuses to open fails (review if Excel refuses the reference too). Excel never certifies a result it may have supplied. TODAY/NOW/RAND/CELL/INFO results are not compared with stored values. Array results (spills and legacy array formulas): Excel supplies every cell and, for a spill, its size; the `formulas` engine must compute the same whole result itself (from the formula's precedents, at the size of its own result) or the array goes to review. A spill that shrinks leaves its old cells empty; one never lands on other content; errors Excel cannot store as codes (#SPILL!, #CALC!, …) are never written. Workbooks that could make Excel reach the network or run code are refused → review | `test_verifier_mutations.py` (16 seeded corruptions, tampered cache caught by both engines, no engine → never verified); `test_formula_functions.py` differential test; `test_excel_backend.py` (real Excel: values and error codes, certifies a correct output, catches a tampered cache, refusals never start Excel, no process left behind; the full suite also passes with Excel joining every verification); `test_excel_semantics.py` (TODAY saved long ago, LET/LAMBDA parameters, Excel-supplied results confirmed or caught by a second engine and never certified by Excel alone, files Excel refuses, problems inherited from the reference; each rule mutation-checked; real-Excel versions of the key cases); `test_spills.py` (spills that grow and shrink, what reads them, wrong cells, wrong size, stale results left behind, content in the way, blocked spills, legacy arrays, spills only Excel computes, without Excel; 11 rule mutations each caught; real Excel: FILTER/UNIQUE/TRANSPOSE/arithmetic verified, SORT/SEQUENCE → review, damaged spills fail, blocked spill fails); large workbooks (>20,000 formulas): `test_engine_local.py` (local-consistency mode vs whole-workbook mode, tampered caches caught at their origin, incomplete precedent supply never certified, cycles and dead workers → not covered) |
| 4 | Safe mapping: global optimal assignment, unit/currency/scale/period/type compatibility, competing candidates → review, calibrated thresholds, composite identities, no silent overwrite on duplicate keys | **Supported** | `test_mapping_safety.py` (incl. Hypothesis optimality, rival regression at any threshold); `ironxl/mapping/calibration.json`: 400 + 400 held-out cases, **0 wrong bindings** (the previous defaults made 24/400) |
| 5 | Plan integrity: content seal, strict schema, re-derivation before execution, workspace containment (API, CLI, UI, MCP), staged verification + atomic promotion, quarantine | **Supported** | `test_p0_safety.py` (tampered, malformed, resealed-forgery, outside-workspace, unverified-never-published) |
| 6 | Field-level reconciliation: record and field identities, consumed/excluded/unresolved accounting, discarded columns, malformed records, incomplete aggregates, no surviving prior-period values | **Supported** | verifier `source_reconciliation` (independent re-reader `verify/sources.py`); mutation `source_value_altered`; planner `unconsumed_column`, `malformed_record`, `incomplete_aggregate` |
| 7 | Exact verification of formulas (whitespace and literals preserved), styles against the planned exemplar, chart/table/name/validation/format/merge/note references | **Supported** | independent translator `verify/shadow.py`; `verify/objects.py`; mutations `formula_whitespace`, `total_range_truncated`, `chart_series_ref`, `defined_name_ref`, `cf_sqref`, `dv_sqref`, `style_changed`, `text_became_formula`, `unplanned_content` |
| 8 | Horizontal structural engine (insert/delete columns) | **Unsupported: fails closed** (`column_insertion` in the matrix above) | n/a |
| 9 | Region detection | **Partial**: header-row tables, side-by-side and stacked tables (2-D column blocks), mirror statements, totals. Not: multi-row headers, crosstabs, transposed tables | `test_inventory_infer.py`, `test_p0_safety.py` side-by-side layouts |
| 10 | Standalone input cells outside tables | **Unsupported**: preserved byte-identical, never mapped | cell parity |
| 11 | Data types | **Partial**: exact decimals, text, booleans, month/period keys. Dates as values are read but not mapped into regions | `test_mapping.py` |
| 12 | Schema evolution | **Partial**: new/removed *records* under approved policies; new source *columns* → `unconsumed_column` review; missing columns → `missing_field` review | `test_mapping_safety.py` |
| 13 | Multi-source mapping | **Partial**: several tables to several regions; two tables competing for one region → review; one table feeding two regions (e.g. a sectioned P&L from one trial balance) → review, even with an approved `table_bindings`; no joins | `test_mapping_safety.py::test_two_tables…` |
| 14 | Multi-example learning | **Partial**: constant-vs-input roles from period examples | `test_inventory_infer.py` |
| 15 | Period intelligence | **Partial**: fiscal years (FY2025, FY25, FY2025/26), months, quarters and weeks keep their year (two-digit years only as Jan-25 / Jan'25); a fiscal month axis only when it wraps December→January; consecutive comparative years shift together; data, keys, source sheet or file names of another year are quarantined or sent to review; a source column of years filters records by year (a column of year-like codes with a year-like header stays a period filter even when ignored → review). Unclear label years → `period-unclear` review, nothing relabelled or rolled forward. Custom 4-4-5 calendars and dates as keys not modelled | `test_e2e.py`, `test_source_semantics.py` |
| 16 | Optional local semantic AI | **Unsupported** (not shipped) | n/a |
| 17 | Drift detection | **Partial**: reference/blueprint/input hashes re-checked before writing; schema drift surfaces as missing/unconsumed field review | `test_p0_safety.py` |
| 18 | Formula intelligence | **Partial**: ~70 functions incl. XLOOKUP/XMATCH (exact), VLOOKUP/HLOOKUP/MATCH (exact, and approximate on cleanly sorted vectors), COUNTIFS/AVERAGEIFS/MAXIFS/MINIFS, IFS/SWITCH, DATE/EDATE/EOMONTH, PMT/PV/FV/NPV/IPMT/PPMT, SUBTOTAL with exact hidden/filtered/nested semantics (certified only by LibreOffice or Excel: the bundled `formulas` engine cannot compute SUBTOTAL or AGGREGATE; it computes Excel Table structured references, translated from the workbook's own table definitions, and the built-in evaluator only cross-checks). Array results are computed by Excel and checked by `formulas` where it computes the function (FILTER, UNIQUE, SORTBY, TRANSPOSE, TAKE/DROP, HSTACK, TOCOL, TEXTSPLIT, array arithmetic, legacy array formulas; not SEQUENCE, nor SORT with an omitted argument). **Unverifiable → review**: arrays no second engine computes, LET/LAMBDA, INDIRECT/OFFSET, approximate or wildcard lookups, iterative calculation, 1904 dates, IRR, relative and unknown defined names, sums that cancel to rounding noise (Excel may store 0), text results over 32,767 characters, text functions over characters outside the basic plane, criteria over 255 characters, empty arguments where Excel's treatment differs | `test_formula_functions.py` (hand-computed ground truth + differential vs `formulas`) |
| 19 | Pivots, Power Query, data models, external links, macros | **Preserve-only / fails closed** (matrix above); sanitised export refuses them | capability matrix |
| 20 | Client blueprint library | **Unsupported** (per-bundle versioning, amend and rollback only) | `test_mapping.py` amend/rollback |
| 21 | Production UI isolation (per-job directories, no overwrites, contained downloads) | **Supported** | `test_interfaces.py::test_ui_server…` |
| 22 | Exception learning | **Partial**: an exception an approved rule can settle carries a rule proposal in `amend` format; no proposal (needs a source or workbook change): `subtotal`, `missing_input` for a new record without a value, `unbound_table`, `period`, `incomplete_output`; IronTools integration not implemented | `test_e2e.py` |
| 23 | Sanitised blueprint export (`values` / `labels`), re-learned template, independent leak scan, refuses unsanitisable parts | **Supported** | `test_export.py` (no client numbers or labels survive; template still recreates and verifies new data; simulated miss refused) |
| 24 | Batch execution: isolation, idempotent resume, fsync'd checkpoints, routing, atomic rollback, process workers | **Supported** | `test_batch.py` |
| 25 | Synthetic corpus, metrics, calibration, scale benchmark | **Partial**: mapping corpus + calibration (above); scale benchmark in `docs/quality-gates.md`. No multi-domain workbook corpus yet | `benchmarks/calibrate.py`, `benchmarks/bench.py` |
| 26 | One-pass workbook reader (formulas and cached values from a single parse) and streamed canonical blueprint I/O | **Supported** | `test_reader_equivalence.py` (every cell field equal to the previous two-load reader: edge, 1904, 12 random, fixture and example workbooks); `test_scale_io.py` (streamed JSON byte-identical to the previous form incl. Hypothesis trees, semantic hashes and plan seals unchanged, history stored exactly, rollback exact) |
| 27 | Records joining, leaving and moving between groups (departments, statement sections) | **Partial**: joiners take formulas from the nearest surviving row and re-link running totals; a new record that several sections could take, a transfer, a category the region lacks, and a joiner in a group whose rows another formula, name, chart, validation or format reads by position go to review (`sections` / `reclassify` approvals; rows are never moved between group blocks). A new category goes to review only where formulas break down every existing category by name; a source name written in the workbook's spelling is review where formulas look it up by name (`reclassify` / `aliases`). Any text column with repeated values is read as a group, so changes to a status column need approval; a new record whose amount equals the sum of its category's other records is held as a possible subtotal, with no approval path yet. The verifier independently checks formula patterns, group-block coverage and single linking (`placement`) | `test_source_semantics.py`, `test_verifier_integrity.py` |
| 28 | Totals and statements that read a region in other ways | **Partial**: chains of cells (`=B4+B5+…`) are refused when a row is inserted into them (plan blocked); statement lines that look records up by name (VLOOKUP, INDEX/MATCH, SUMIF) are not extended: a new or removed record goes to review; one-row group blocks and totals over header or spacer rows are extended and independently checked. Percentage-point columns (headed "%", not %-formatted) take "7.5%" as 7.5. Headers that differ only in their year bind when the years are the plan's and the reference's (not split years such as 2025-26) | `test_source_semantics.py`, `test_verifier_integrity.py`, `test_writer_integrity.py` |
| 29 | Source shapes | **Partial**: wide tables (one row per record, one column per field) only; long-format sources (one row per record and month) are not bound and go to review. Composite keys (customer + invoice) through `key_fields`; decimal-comma columns when every value is written that way; title lines above a CSV header; trailing total rows (`ignore_keys`); next period's file found by its name with the years set aside; a field the data does not report through an approved `null_policy`; units and currency stated in a title line, file name or JSON metadata; "%"-headed columns (points only when every value is above 1); a header-only file as a source of no records; parameter tables read row by row against each row's format; Windows-1252 CSVs; rate columns mixing "20%" and bare numbers (only the ambiguous values are invalid); sheets of one layout bound by the words, months and quarters in file names, never by order. Dates are not written into regions; a prior-year column inside the current file is not used as the comparative's source (supply it with `--history`) | `test_source_matching.py`, `test_source_semantics.py` |
| 30 | Values outside regions when the period rolls | **Partial**: a typed number or date outside every region, under a period label rolled to the new year, goes to review unless approved as an assumption (`role_overrides`); a schedule's numbering is exempt. One-line inputs between subtotals (Overheads, Tax) are not learned as records: data for them goes to review, not into the workbook | `test_source_semantics.py`, `test_verifier_integrity.py` |
| 31 | Lists replaced each period | **Supported**: every old row removed and new rows inserted, formula columns included; names and grades of known records updated from the data. A list left with no rows is review (absence `zero` keeps its rows at 0) | `test_source_semantics.py`, `test_verifier_integrity.py`, `test_writer_integrity.py` |
| 32 | Quarter and month periods | **Supported**: `--period` as a year, quarter or month; labels named at their own grain, a series moved by the period's step in its own unit, a roll within a year treated as a roll. **Review**: a label finer than the period given, a series that cannot move exactly (no year beside its quarter or month, quarters under a month period), comparative columns under a quarter or month period | `test_source_semantics.py`, `test_verifier_integrity.py` |
| 33 | Errors in the output | **Review**: an error the new data itself produces and the second engine computes the same way (a lookup below a table's first bound), and errors over inputs a draft declares missing. **Fails**: any other new error | `test_verifier_integrity.py` |
