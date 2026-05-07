# Copilot instructions for this repository

## Commands

```powershell
uv sync
task sync
```

```powershell
uv run excel-vba-export export .\MyWorkbook.xlsm --output .\excel_snapshot
task export WORKBOOK=.\MyWorkbook.xlsm OUTPUT=.\excel_snapshot
```

```powershell
uv run excel-vba-export --help
uv run excel-vba-export export --help
uv run python -m compileall .\main.py
```

## Architecture

This repository is a single-module Python CLI for exporting Excel workbooks into Git-friendly snapshots.

- `main.py` owns both the CLI entrypoint and all export logic.
- `export_workbook()` is the top-level orchestration function. It performs the export in two phases:
  1. `openpyxl` reads workbook structure, defined names, worksheet tables, and populated non-table cells.
  2. Excel COM (`win32com.client`) is used for VBA components and Power Query because those parts are not available through `openpyxl`.
- `workbook.json` is the manifest that ties the export together. It records worksheet paths plus exported VBA and Power Query artifacts.

Per worksheet, the exporter writes a stable folder under `worksheets\...` with:

- `sheet.json` for worksheet metadata
- `tables.json` for table content and calculated-column references
- `data.json` for populated cells outside Excel tables

The project is intentionally Windows-specific: it expects Microsoft Excel to be installed and requires **Trust access to the VBA project object model** for VBA export.

## Key conventions

- Preserve the snapshot-oriented design. The output directory is recreated on every run so removals in Excel show up as deletions in Git.
- Keep exports diff-friendly and deterministic. Reuse `build_unique_names()`, `uniquify_filename()`, and `make_safe_filename()` instead of inventing new naming logic.
- Worksheet data is split by semantic type, not dumped into one file. Keep VBA, Power Query, defined names, worksheet metadata, table content, and free cells as separate artifacts.
- For Excel tables, calculated-column formulas are stored as separate `.txt` files and referenced from `tables.json`; manual non-formula cell overrides stay in `tables.json`.
- Use `write_json()` and `write_text()` for exported artifacts so encoding and newline handling stay consistent.
- Prefer extending the current single-file CLI unless there is clear complexity pressure to split modules; the current packaging expects `main.py` as the exported module.
- When changing runtime behavior, keep both invocation styles working: `uv run excel-vba-export ...` and `task export ...`.
- Use Windows-style paths in commands and examples throughout the repo.
