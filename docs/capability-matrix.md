# Capability matrix

Generated from `ironxl/inventory/capability.py` (`ironxl capabilities`). Backend: `ironxl-ooxml-patch/1`.

Status meanings: **editable** = changed and remapped under structural edits with certified semantics; **preserve-only** = kept byte-identical when untouched, edits that would affect it are blocked; **unsupported** = affected operations fail closed; **requires-backend** = needs an external certified engine.

| Feature | Status | Structural edits on same sheet | Notes |
|---|---|---|---|
| `activex` | **preserve-only** | blocked | kept; anchors not remapped |
| `array_formulas` | **editable** | allowed | ranges translated; edits splitting an array are blocked |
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
| `dynamic_array_formulas` | **preserve-only** | blocked | spill behaviour needs a certified backend to remap |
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
| `recalculation` | **requires-backend** | allowed | built-in oracle covers a certified function subset; others need Excel/LibreOffice backend |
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
