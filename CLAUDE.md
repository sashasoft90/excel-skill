# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A CLI that exports an Excel workbook (`.xlsm`/`.xlsx`) into a folder of diff-friendly files so workbook changes show up as normal file diffs in Git, plus an `import-vba` command that writes VBA source from a snapshot back into a workbook.

Two parallel implementations exist:
- `main.py` — the reference Python implementation (single module, packaged as console script `excel-vba-export`).
- `rust_cli/` — a Rust port that is now feature-complete for both `export` and `import-vba`, including native COM automation. It does **not** shell out to Python (the README still claims a Python fallback — that claim is stale).

The project is Windows-only: it requires Microsoft Excel installed and **Trust access to the VBA project object model** enabled in Excel's Trust Center for anything touching VBA.

## Commands

A `Taskfile.yml` exists — prefer `task` over raw commands.

```powershell
task sync                                                  # uv sync
task export WORKBOOK=.\MyWorkbook.xlsm OUTPUT=.\snapshot
task rust-test
task rust-export WORKBOOK=.\MyWorkbook.xlsm OUTPUT=.\snapshot_rs
task rust-import-vba WORKBOOK=.\MyWorkbook.xlsm INPUT=.\snapshot
```

Underlying invocations:

```powershell
uv run excel-vba-export export .\MyWorkbook.xlsm --output .\snapshot
uv run excel-vba-export import-vba .\MyWorkbook.xlsm --input .\snapshot
uv run python -m compileall .\main.py                      # syntax check; there is no Python test suite

cargo test --manifest-path .\rust_cli\Cargo.toml
cargo test --manifest-path .\rust_cli\Cargo.toml strips_vba_export_headers   # single test by name
```

Rust tests are unit tests inside `#[cfg(test)] mod tests` in `main.rs` and `excel.rs`; they cover pure helpers only (filename sanitizing, column letters, defined-name regex, VBA header stripping) and never touch Excel. Anything COM-related must be verified manually against a real workbook.

## Architecture

### Two-source-of-truth export

Both implementations split the export by *what can read the data*, not by feature area:

1. **File-level reader** — Python uses `openpyxl` (`load_workbook(data_only=False, keep_vba=True, keep_links=True)`), Rust uses `umya-spreadsheet`. This produces workbook structure, defined names, worksheet metadata, tables, and free cells. No Excel process involved.
2. **COM automation** — needed for VBA components and Power Query, which neither library can read. Python uses `win32com.client`; Rust implements late-bound `IDispatch` by hand in `rust_cli/src/com.rs` (`get_property` / `put_property` / `call_method` / `call_get`), used by `rust_cli/src/excel.rs`.

`workbook.json` is the manifest tying the two phases together: worksheet list plus the exported `vba_components` and `power_queries` entries. `import-vba` reads that manifest to know which files map to which components.

### Snapshot layout

```text
snapshot\
  workbook.json               # manifest: worksheets, vba_components, power_queries
  defined_names\data.json
  macros\<Component>.bas|.cls|.frm(+.frx)
  power_query\<Query>.pq
  worksheets\<SheetName>\
    sheet.json                # metadata: state, dimensions, max_row/col, tables, pivot_ranges
    tables.json               # table content + calculated-column references + overrides
    data.json                 # populated cells outside any table
    <TableName>\<Column>.txt  # one calculated-column formula per file
```

The output directory is **recreated on every run** (`recreate_directory`) — that is deliberate, so items deleted in Excel disappear from Git too. Don't change it to a merge/update strategy.

### VBA import semantics

`import-vba` behaves differently per component type, and this asymmetry matters:
- `document_module` (type 100: `ThisWorkbook`, sheet modules) **cannot** be removed/re-added. Its code is replaced in place via `CodeModule.DeleteLines` + `AddFromString`, after `strip_vba_export_metadata()` removes the `VERSION`/`BEGIN…END`/`Attribute VB_*` header that `Export` wrote.
- All other types are removed from `VBComponents` and re-`Import`ed from file.
- Replacing an existing document module with a non-document type is a hard error.
- If the target workbook is already open in Excel, the import goes into that live instance and does not close it (`GetActiveObject` + `FullName` match); otherwise a private Excel instance is created, the file opened read-write, saved, and closed.

## Conventions

- Keep exports deterministic and diff-friendly. Reuse the existing naming helpers — `build_unique_names()`, `uniquify_filename()`, `make_safe_filename()` — instead of inventing new sanitizing logic. Uniqueness is tracked case-insensitively because the target filesystem is Windows.
- All artifacts go through `write_json()` / `write_text()`, which force UTF-8, LF newlines, and a trailing newline. Do not write files directly.
- Worksheet data is split by semantic type. Keep VBA, Power Query, defined names, sheet metadata, table content, and free cells as separate artifacts rather than merging them.
- Table calculated-column formulas live in separate `.txt` files referenced from `tables.json`; non-formula cells inside such a column are recorded under `overrides`.
- Any change to export output must be mirrored in **both** `main.py` and `rust_cli/` so the two implementations stay comparable — the practical check is running both exports on the same workbook and diffing the output folders.
- Prefer extending the single-module Python CLI over splitting it; packaging (`[tool.setuptools] py-modules = ["main"]`) expects `main.py`.
- Both invocation styles must keep working: `uv run excel-vba-export ...` and `task ...`.
- Use Windows-style paths in commands, docs, and examples.
- Python: `>=3.13` (`.python-version` pins 3.14), always via `uv`. Rust: edition 2024.
