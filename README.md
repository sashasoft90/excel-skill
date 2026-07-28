# Excel VBA exporter

CLI for exporting an Excel workbook into diff-friendly files so workbook changes are visible in Git.

## What it exports

- VBA components into separate files under `macros\`
- Power Query queries into separate `.pq` files under `power_query\`
- Defined names into `defined_names\data.json` with scope, formula/reference, and destinations
- Per worksheet:
  - `sheet.json` with structural metadata
  - `tables.json` with table data and calculated-column formulas
  - `data.json` with populated non-table cells

This is aimed at `.xlsm` workbooks on Windows with Microsoft Excel installed.

## Requirements

- Windows
- Microsoft Excel
- In Excel: enable **Trust access to the VBA project object model**

## Install

```powershell
uv sync
```

## Task runner

```powershell
task sync
task export WORKBOOK=.\MyWorkbook.xlsm OUTPUT=.\excel_snapshot
```

## Usage

```powershell
uv run excel-vba-export export .\MyWorkbook.xlsm --output .\excel_snapshot
```

or

```powershell
uv run python .\main.py export .\MyWorkbook.xlsm --output .\excel_snapshot
```

## Experimental Rust CLI

The repository now also contains an experimental Rust implementation under `.\rust_cli\`.

Run its tests:

```powershell
cargo test --manifest-path .\rust_cli\Cargo.toml
```

Run the Rust export:

```powershell
cargo run --manifest-path .\rust_cli\Cargo.toml -- export .\MyWorkbook.xlsm --output .\excel_snapshot_rs
```

Run `import-vba` through the Rust CLI:

```powershell
cargo run --manifest-path .\rust_cli\Cargo.toml -- import-vba .\MyWorkbook.xlsm --input .\excel_snapshot
```

Current migration status:

Both `export` and `import-vba` are implemented natively in Rust, including the
Excel automation for VBA and Power Query — nothing calls back into Python.

The two implementations produce **byte-identical snapshots**, verified on a large
production workbook — dozens of VBA components, tables, Power Query queries and
well over a hundred defined names — and on a fixture covering dates, durations,
booleans, empty strings, calculated columns and every kind of defined name.
Repeated runs are also byte-identical to each other.

The one exception is UserForm `.frx` resources, and it is not an implementation
difference: Excel's own `VBComponent.Export` writes different bytes on every
run, so two consecutive runs of the *same* CLI disagree. Those files are noise
in Git for any workbook containing forms.

Because `umya-spreadsheet` does not expose everything the snapshot needs, the
Rust exporter also reads the xlsx package directly (`rust_cli/src/package.rs`)
for defined-name attributes, pivot table ranges, and which cells hold an empty
string.

To import VBA changes from an exported snapshot back into a workbook:

```powershell
uv run excel-vba-export import-vba .\MyWorkbook.xlsm --input .\excel_snapshot
```

If the target workbook is already open in Excel, the command imports directly into
that open workbook and leaves Excel running — you do not have to close it first.
Otherwise it opens the workbook from disk, imports the VBA project, and saves it
back to the same file path.

Either way the workbook is saved afterwards, so an import into an open workbook
also commits any unsaved edits you had in it.

After export, commit the snapshot folder to Git and review workbook changes as normal file diffs.

## Output example

```text
excel_snapshot\
  workbook.json
  defined_names\
    data.json
  macros\
    Module1.bas
    ThisWorkbook.cls
    UserForm1.frm
    UserForm1.frx
  power_query\
    Query1.pq
  worksheets\
    Settings\
      sheet.json
      tables.json
      data.json
```

## Notes

- The exporter recreates the output folder on each run so deleted Excel items disappear from Git too.
- Table columns with calculated formulas are stored as separate `.txt` files and manual overrides are written into `tables.json`.
