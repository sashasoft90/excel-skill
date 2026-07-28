# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A CLI that exports an Excel workbook (`.xlsm`/`.xlsx`) into a folder of diff-friendly files so workbook changes show up as normal file diffs in Git, plus an `import-vba` command that writes VBA source from a snapshot back into a workbook.

Two parallel implementations exist:
- `main.py` — the reference Python implementation (single module, packaged as console script `excel-vba-export`).
- `rust_cli/` — a Rust port of both `export` and `import-vba`, including native COM automation. It does **not** shell out to Python.

The two produce byte-identical snapshots, so diffing their output on the same
workbook is the regression test for any change to either one. The only expected
difference is UserForm `.frx` resources, which Excel itself writes
nondeterministically — exclude them (`diff -r -x "*.frx"`).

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
- If the target workbook is already open in Excel, the import goes into that live instance and leaves it running; otherwise a private Excel instance is created, the file opened read-write, saved, and closed.
- Finding that live workbook goes through the **Running Object Table**, not `GetActiveObject`. Excel registers every open workbook in the ROT under its full path, so enumerating it finds the workbook whichever instance holds it. `GetActiveObject` returns whichever instance registered first, so with several Excel processes — easily caused by a stray hidden one from crashed automation — it misses the workbook and the import silently falls back to the copy on disk. Do not "simplify" this back.
- Either way the import calls `Workbook.Save`, so importing into an open workbook also commits whatever unsaved edits the user had in it.

## Traps

Each of these cost real debugging time; none is discoverable from the API surface.

**Excel COM rejects `\\?\` paths.** `Path::canonicalize` adds that prefix on
Windows, and `Workbooks.Open` then fails with nothing but "the Open method of the
Workbooks object could not be executed". Paths handed to Excel must be absolute
(Excel resolves relative ones against *its* working directory, not yours) and
free of the prefix — see `excel_path_string` in `rust_cli/src/excel.rs`.

**`Workbooks.Open` needs its filename positional.** Passing `Filename` as a named
COM argument fails; the optional flags must be named. Hence
`call_method_with_args`, which takes both.

**openpyxl mutates the worksheet while you read it.** `sheet["A1"]` and
`sheet.iter_rows(...)` *create* the cells they touch, so `max_row`,
`max_column` and `calculate_dimension()` change depending on what the exporter
already read. Hence `capture_used_range()`, called before anything reads a cell,
and `export_sheet_free_cells` walking `sheet._cells` instead of `iter_rows()` —
openpyxl offers no public non-mutating iteration for a normal worksheet. Keep new
code away from `iter_rows()` unless the inflation does not matter.

**Sheet-scoped defined names hide on the worksheet.** openpyxl puts them in
`ws.defined_names`, not `Workbook.defined_names`, so reading only the workbook
loses them silently.

**umya-spreadsheet surprises**, all verified against 2.3.3. The last three are
worked around by reading the xlsx package directly in `rust_cli/src/package.rs`;
the others are handled inline:
- `Worksheet::get_sheet_state()` returns a field the reader never fills — always
  empty. The real value is `get_state()`, an enum needing `EnumTrait` in scope.
- Defined names are split: sheet-scoped ones and ones whose address names a sheet
  live on that `Worksheet`, only the rest on the `Spreadsheet`. Reading just
  `Spreadsheet::get_defined_names()` loses most of them.
- `Worksheet::get_pivot_tables()` is `pub(crate)`, so pivot ranges are
  unreachable from outside the crate.
- A cell holding an empty shared string decays to `CellRawValue::Empty`,
  indistinguishable from a blank cell.
- `calculate_worksheet_dimension()` always anchors at A1; openpyxl spans the
  populated cells instead.
- `helper::date::excel_to_date_time_object` treats a serial below 1 as a *Unix*
  timestamp, so sub-day values must be formatted by hand.

**Normalize newlines from XML, never from COM.** XML parsers must collapse CRLF,
which openpyxl gets for free and quick-xml (under umya) does not — multi-line
formulas arrive with CRLF and need `normalize_newlines`. Power Query text comes
from COM, where Python does *not* normalize, so normalizing it would create a
new divergence.

**`.frx` exports are not reproducible.** Excel's `VBComponent.Export` writes
different bytes for UserForm resources on every run; two consecutive runs of the
*same* CLI differ. Exclude them when comparing snapshots. The cause is an export
timestamp plus unzeroed string padding — investigated in full in `docs/TODO.md`,
including what has already been ruled out. Read that before touching `.frx`.

**Importing VBA reorders `VBComponents`.** Non-document components are removed
and re-imported, so they land at the end and `workbook.json`'s
`vba_components` order churns after every `import-vba`. Nothing is lost.

**A localized Excel rejects English formula strings.** COM calls that take a
formula (`Names.Add`, `Range.Formula`) expect the argument separators and decimal
mark of the Office UI language — on a German install `=0.19` is refused while
`=19` is accepted. Excel's COM error messages come back localized too, so don't
match on their text. Keep test fixtures free of decimal separators, or build
formulas via `FormulaR1C1`.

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
