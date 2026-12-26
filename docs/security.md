# Security, privacy and operational constraints

IronXL treats every workbook, data file, formula, link, macro and model output as **untrusted**.

## Parsing
- **Zip**: path-traversal names (`..`, absolute, backslashes, drive letters), duplicate names, entry count, per-part and
  total decompressed size, and per-part compression ratio (zip bombs) are checked before any part is read
  (`adapters/package.py`, limits in `ironxl/limits.py`, overridable via `IRONXL_LIMITS_JSON`).
- **XML**: any part declaring a DTD or entity is rejected *before* a parser sees it. lxml runs with
  `resolve_entities=False, no_network=True, huge_tree=False`. The same scan runs before openpyxl loads a package.
- **Relationships** that resolve outside the package are rejected.
- **Formats**: OLE compound files (legacy `.xls`, encrypted or rights-managed OOXML), `.xlsb` and ODS fail with a typed
  error (exit 3). Nothing is converted or decrypted silently.

## Execution
- No macro execution, external-link refresh, query refresh, network access or shell invocation, ever.
- VBA projects are preserved byte-identical; structural edits on macro workbooks are blocked unless
  `allow_macro_structural` is set after review (macros may address cells by position).
- Digitally signed workbooks: any edit is blocked unless `allow_signature_invalidation` is set.
- **Formula injection**: values from data sources are always written as numbers or inline *strings*
  (`t="inlineStr"`); a value such as `=HYPERLINK(...)` stays text. The verifier fails a run where planned text became a formula.
- Protection is never bypassed: writes to locked cells on protected sheets are blocking exceptions.

## Files
- The reference is never mutated; outputs go to a fresh file via temp-file + fsync + atomic rename, and an existing
  output is never overwritten without `overwrite`.
- Plans revalidate the reference, blueprint bundle and every input hash immediately before writing.
- **Plan integrity.** A plan is sealed with a SHA-256 over its canonical content and validated against a strict
  schema (operation whitelist, per-operation field whitelist) on load. Before execution the plan is re-derived from
  the bundle and freshly re-read inputs; a plan that differs from what the planner derives (a forged or resealed
  plan) is refused. Execution never trusts a plan file alone.
- **Workspace containment.** `workspace=` (API), `--workspace` (CLI), the UI and the MCP server confine the plan,
  the blueprint and input paths *recorded inside the plan*, and the output.
- **Staged promotion.** Output is written to a private staging file, verified there, and atomically renamed into
  place only if verified (or `review_required` with `allow_partial`, never certified). Anything else is moved to
  `.ironxl-quarantine/` with its evidence and the call raises (exit 4 / 2). An unverified workbook is never
  published under the requested name.

## Privacy
- Fully offline core; no account, telemetry or network.
- Blueprints are **data-bearing** by default (reference package, cell values, cached results) and marked
  `exportable: false`.
- **Sanitised export** (`ironxl export --level values|labels`) re-learns a template from a scrubbed copy of the
  reference (numbers zeroed, including numeric literals in formulas, defined names, conditional formats and table
  columns; cached results and chart caches cleared; comments, document properties, headers and footers, validation
  messages and external link targets redacted; with `labels`, text replaced by per-export keyed pseudonyms). Whole
  numbers below 100 inside formulas are kept, because they are almost always structure (`ROUND(x,2)`, a lookup
  column index) and zeroing them would break the template. An independent leak scan then
  checks every exported part and the blueprint against the original's confidential values; any hit refuses the
  export. Pivot caches, external links, VBA, embedded objects, query connections and custom XML are refused
  outright.
- Optional trace events (`IRONXL_TRACE=path.jsonl`) carry ids, statuses and counts only, filtered through an allowlist.
- No optional semantic (LLM) provider ships enabled. The interface is designed for minimal, sanitised structural context
  with explicit consent; the deterministic engine remains the final authority.

## Local UI / MCP
- The UI binds to `127.0.0.1`, rejects non-local `Host`/`Origin` headers (DNS-rebinding defence), sets a strict CSP,
  and confines uploads and downloads to a private workspace directory. Every plan runs in its own job directory;
  uploads, blueprints and results are never overwritten (a name collision gets a new name).
- The MCP server resolves every path inside `IRONXL_WORKSPACE` and refuses paths that escape it.

## Dependencies
Pinned and justified in `pyproject.toml`:

| Dependency | Why |
|---|---|
| `openpyxl==3.1.5` | Mature pure-Python OOXML reader used for the *independent* verification path and cell inventory. |
| `lxml>=5.2,<7` | Prefix- and declaration-preserving XML round-trip for surgical patching (stdlib ElementTree rewrites prefixes and drops `mc:Ignorable` declarations, which corrupts workbooks). |
| `formulas==1.3.4` | Independent Excel calculation engine (different authors, no shared code with IronXL's writer). Numerical verification is certified only by an engine the writer does not use. It is never given a workbook with external links (it would open the linked files), and its import and evaluation are serialised because it is not thread-safe. For workbooks above 20,000 formulas it runs in local-consistency mode in worker processes: these are the same Python interpreter running `python -m ironxl.verify.engine_local`, started without a shell, with the same environment, and they exchange length-prefixed pickles over their own pipes with the parent only (never with files or other processes). They do not import the caller's script (Python's `multiprocessing` spawn would). A worker that dies leaves its formulas not covered, which means review. Pulls `numpy`, `scipy`, `schedula`, `regex`, `python-dateutil`, `numpy-financial`, `click`, `tqdm`. |

Optional, not a Python dependency: **LibreOffice** (`soffice` on `PATH` or `IRONXL_SOFFICE`). It runs headless with a
throw-away profile that forces "always recalculate" on load, on a private copy of the output, with a timeout. It is
installed from the distribution's package manager in CI only.

Optional, Windows desktop only: **Microsoft Excel** through COM (`pywin32`), used automatically wherever it is
installed (`IRONXL_EXCEL=0` leaves it out; `--backend` names engines explicitly). It is started twice at most per
run: once, only if needed, to compute results IronXL's own engine cannot (on a private draft, before
verification), and once to verify. Each run starts a separate hidden Excel
instance (`DispatchEx`, never the user's running Excel) in a worker process (`python -m ironxl.verify.excel_worker`),
opens a private copy read-only with macros forced off (`AutomationSecurity` = force disable), events, alerts and
link updates off, recalculates it fully and closes it without saving. The worker reports the Excel process id; on a
timeout the parent ends that process only, after checking it is still `EXCEL.EXE`. Excel is not sandboxed the way
LibreOffice's throw-away profile is, so workbooks that could make it reach the network or run code are refused
before Excel starts (their formulas go to review): external links, data connections, query tables, linked data
types, data models, VBA, Excel 4 macro sheets, ActiveX, embedded objects, and `WEBSERVICE`, `RTD`, `CALL`,
`REGISTER`, `IMAGE`, `STOCKHISTORY`, `TRANSLATE`, `DETECTLANGUAGE`, `PY`, `COPILOT` and `CUBE*` functions.
Microsoft does not support unattended server-side Office automation; this backend is for desktops.

Dev-only: `pytest`, `hypothesis`.
