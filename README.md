# Excel VBA exporter

A CLI that exports an Excel workbook into diff-friendly files, so workbook changes
show up as normal file diffs in Git — and imports VBA source from such a snapshot
back into a workbook.

## What it exports

- VBA components into separate files under `macros\`
- Power Query queries into separate `.pq` files under `power_query\`
- Defined names into `defined_names\data.json` with scope, formula, destinations and
  the rest of their attributes
- Per worksheet:
  - `sheet.json` with structural metadata, including pivot table ranges
  - `tables.json` with table content and calculated-column formulas
  - `data.json` with populated non-table cells

This targets `.xlsm` and `.xlsx` workbooks on Windows.

## Requirements

- Windows
- Microsoft Excel
- In Excel: enable **Trust access to the VBA project object model**
  (Trust Center → Macro Settings), needed for anything touching VBA

## Install

```powershell
irm https://github.com/sashasoft90/excel-skill/releases/latest/download/install.ps1 | iex
```

The same command installs and updates. It puts a single self-contained executable in
`%LOCALAPPDATA%\Programs\excel-skill-cli`, adds it to your PATH, and verifies the
download against the published SHA256 — all per-user, no administrator rights needed.

Add `-InstallSkill` to also drop the AI agent skill into the current repository:

```powershell
& ([scriptblock]::Create((irm https://github.com/sashasoft90/excel-skill/releases/latest/download/install.ps1))) -InstallSkill
```

Or grab `excel-skill-cli.exe` from the [latest
release](https://github.com/sashasoft90/excel-skill/releases/latest) and put it on your
PATH yourself.

### Building from source

```powershell
cargo build --release
```

The result is `target\release\excel-skill-cli.exe`.

## Usage

```powershell
excel-skill-cli export .\MyWorkbook.xlsm --output .\excel_snapshot
excel-skill-cli import-vba .\MyWorkbook.xlsm --input .\excel_snapshot
```

Or through the task runner:

```powershell
task export WORKBOOK=.\MyWorkbook.xlsm OUTPUT=.\excel_snapshot
task import-vba WORKBOOK=.\MyWorkbook.xlsm INPUT=.\excel_snapshot
```

After exporting, commit the snapshot folder and review workbook changes as ordinary
file diffs.

### Importing into an open workbook

You do not have to close Excel. If the target workbook is already open, `import-vba`
writes into that open workbook and leaves Excel running; it locates the workbook
through the Running Object Table, so it works no matter how many Excel instances are
running. Otherwise it opens the workbook from disk, imports, and saves it back.

Either way the workbook is saved afterwards, so importing into an open workbook also
commits any unsaved edits you had in it.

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

- The exporter recreates the output folder on every run, so items deleted in Excel
  disappear from Git too.
- Table columns with calculated formulas are stored as separate `.txt` files;
  non-formula cells inside such a column are recorded as `overrides` in
  `tables.json`.
- Values in a table column are positional, so a blank inside the data becomes `null`
  and keeps every later value on its own row. A trailing run of blanks is dropped
  rather than padding the file, since tables are routinely sized well beyond their
  content.
- Dates are written as ISO-8601, and an elapsed-time format (`[h]:mm`) as seconds.
- **UserForm `.frx` resources are not reproducible.** Excel's own exporter stamps a
  timestamp into them and leaves string padding uninitialized, so they differ on
  every export even when nothing changed. Workbooks with forms will show those files
  as modified in Git; see [`docs/TODO.md`](docs/TODO.md).

## Using it with an AI coding agent

The tool ships a skill for AI agents that support them (Claude Code and compatible
tools). It teaches the agent the commands, how to read a snapshot, and the rules that
are easy to get wrong — above all that **only `macros\` is imported back**, so editing
`data.json` to "change a value" does nothing.

The binary carries the skill and writes it out itself:

```powershell
excel-skill-cli skill            # into .\.claude\skills of this project
excel-skill-cli skill --global   # into %USERPROFILE%\.claude\skills, for every project
excel-skill-cli skill --print    # to stdout, to inspect or pipe somewhere else
```

Agents discover skills when they start, so restart yours afterwards.

**Prefer `--global` unless your team wants the skill pinned in a repository.** A
project-local copy is versioned by that project's Git, which means every project you
install it into needs refreshing after a tool update — a global copy is one command.

Because the skill lives inside the binary, the copy it writes always matches the
installed version. Re-running `skill` replaces the previous copy and removes one left
under an earlier name. Each installed file carries the version that wrote it, so a
stale copy is visible rather than silent, and the skill tells the agent to refresh
when it no longer matches `--version`.

The source of that file is [`skills/excel-cli/SKILL.md`](skills/excel-cli/SKILL.md);
it is embedded at build time.

## Development

```powershell
task test         # unit tests plus the golden snapshot comparison (needs Excel)
task test-unit    # only the fast unit tests, no Excel
task lint         # cargo fmt --check and clippy
```

`tests\golden.rs` exports `tests\fixture.xlsm` and compares the result byte for byte
against the committed snapshot in `tests\expected`. That fixture covers tables with
calculated columns, pivot tables, Power Query, defined names, and every VBA component
type. When a format change is intended, regenerate the snapshot with
`task accept-snapshot` and review the diff.
