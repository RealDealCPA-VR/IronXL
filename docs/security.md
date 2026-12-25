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

## Privacy
- Fully offline core; no account, telemetry or network.
- Blueprints are **data-bearing** by default (reference package, cell values, cached results) and marked
  `exportable: false`. Sanitised portable export is not yet certified and is therefore not offered.
- Optional trace events (`IRONXL_TRACE=path.jsonl`) carry ids, statuses and counts only, filtered through an allowlist.
- No optional semantic (LLM) provider ships enabled. The interface is designed for minimal, sanitised structural context
  with explicit consent; the deterministic engine remains the final authority.

## Local UI / MCP
- The UI binds to `127.0.0.1`, rejects non-local `Host`/`Origin` headers (DNS-rebinding defence), sets a strict CSP,
  and confines uploads and downloads to a private workspace directory.
- The MCP server resolves every path inside `IRONXL_WORKSPACE` and refuses paths that escape it.

## Dependencies
Pinned and justified in `pyproject.toml`:

| Dependency | Why |
|---|---|
| `openpyxl==3.1.5` | Mature pure-Python OOXML reader used for the *independent* verification path and cell inventory. |
| `lxml>=5.2,<7` | Prefix- and declaration-preserving XML round-trip for surgical patching (stdlib ElementTree rewrites prefixes and drops `mc:Ignorable` declarations, which corrupts workbooks). |

Dev-only: `pytest`, `hypothesis`.
