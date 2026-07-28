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

Verified against a real workbook (39 VBA components, 19 tables, 166 defined
names, 12 Power Query queries): macros, `.pq` queries, worksheet data and table
content are byte-identical to the Python snapshot. Known remaining differences:

- **Rust exports more.** Sheet-scoped defined names are missing from the Python
  snapshot, because openpyxl keeps them on the worksheet rather than in
  `Workbook.defined_names`.
- **Rust reports the used range correctly.** Python's `max_row`, `max_column`
  and `dimensions` are inflated by openpyxl materializing cells as the exporter
  reads them.
- **Table order.** Rust sorts tables by name; Python emits them in read order.
- **Empty-string cells are lost in Rust.** `umya-spreadsheet` collapses a cell
  holding an empty shared string into a blank cell, so those entries do not
  reach `data.json` — and in a table column the remaining values shift up.
- **`pivot_ranges` is always empty in Rust.** `umya-spreadsheet` parses pivot
  tables but does not expose them outside the crate.
- **`defined_names` carries fewer fields in Rust** (`comment`, `function`,
  `vb_procedure`, `xlm` and friends), which `umya-spreadsheet` does not parse.

Unrelated to the implementation split, exported UserForm `.frx` resources are
not reproducible: Excel's own `VBComponent.Export` writes different bytes on
every run, so those files show up as noise in Git no matter which CLI ran.

To import VBA changes from an exported snapshot back into a workbook:

```powershell
uv run excel-vba-export import-vba .\MyWorkbook.xlsm --input .\excel_snapshot
```

If the target workbook is already open in Excel, the command imports directly into that open workbook. Otherwise it opens the workbook from disk, imports the VBA project, and saves it back to the same file path.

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
