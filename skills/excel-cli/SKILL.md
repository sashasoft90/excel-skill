---
name: excel-cli
description: |
  Work with Excel workbooks (.xlsm/.xlsx) under version control using the
  `excel-skill-cli` tool. Use when: (1) the user asks what changed in a workbook or
  wants workbook changes reviewable in Git, (2) a repository contains a snapshot
  folder with `workbook.json`, `macros\`, `power_query\` and `worksheets\`,
  (3) the user wants to read, review or edit VBA macros as files in the repository
  and push them back into the workbook, (4) a `.xlsm` shows up as an unreviewable
  binary diff, (5) the user asks to inspect a workbook's tables, defined names,
  pivot ranges or Power Query without opening Excel, on Windows or Linux. Covers the export/import
  commands, the crucial one-way rule (only VBA imports back), how values are encoded
  in the snapshot, and which diffs are meaningless noise.
---

# Excel workbooks in Git with `excel-skill-cli`

## First: check this file is current

The tool carries its own copy of this skill, so an installed copy can fall behind the
binary. Near the top of this file is a line naming the version that wrote it:

```
<!-- Installed by excel-skill-cli X.Y.Z. ... -->
```

Compare it with `excel-skill-cli --version`. If they differ, the file may describe
commands or a snapshot format the installed tool no longer has — refresh it and start a
new session:

```powershell
excel-skill-cli skill            # into .claude/skills of this project
excel-skill-cli skill --global   # into .claude/skills of the home directory
```

Re-running replaces the previous copy and removes any earlier-named one.

## What the tool does

`excel-skill-cli export` turns a workbook into a folder of text files that diff
cleanly. `excel-skill-cli import-vba` writes VBA source from such a folder back into
a workbook.

```powershell
excel-skill-cli export .\MyWorkbook.xlsm --output .\excel_snapshot
excel-skill-cli import-vba .\MyWorkbook.xlsm --input .\excel_snapshot
```

| | Windows with Excel | Linux |
|---|---|---|
| `export` | everything | everything; of UserForms only the code, as text |
| `import-vba` | yes | no: stops with an error, changes nothing |

Paths here are written the Windows way; on Linux use `/`.

## Working on Linux

Edit the text files on Linux, import on Windows:

1. Edit `macros/<Module>.bas` or `.cls` in the snapshot.
2. Commit and push.
3. Ask the user to pull on a Windows machine with Excel and to run `import-vba` there.
   Say plainly that the workbook is unchanged until that has happened.

Do not run `export` between steps 1 and 3: it recreates the folder from the workbook and
the edits are gone.

Rules for the edited files:

- **A new module needs its entry in `workbook.json`**, or `import-vba` ignores it. Add to
  `vba_components`, with `type` `standard_module` for `.bas` or `class_module` for `.cls`:

  ```json
  { "name": "Module2", "type": "standard_module", "path": "macros/Module2.bas" }
  ```

  The file starts like its neighbours: `Attribute VB_Name = "Module2"`, for a class also
  the `VERSION 1.0 CLASS` block. A `document_module` cannot be added this way, it belongs
  to a sheet that exists.
- **Encoding:** the export writes the code page of the workbook, Windows-1252 for Western
  European ones. Saving as UTF-8 is fine there: `import-vba` converts it. A character that
  Windows-1252 does not have, such as `→` or an emoji, is an error in a module, class or
  form and may be lost in `ThisWorkbook` or a sheet module, so do not add one. For
  another code page (Cyrillic, Greek, Japanese) keep the encoding of the file.
- **Line endings do not matter.** `import-vba` gives Excel CRLF in any case.
- **Forms cannot be edited in a snapshot from Linux.** Their code is in `forms/`, only to
  read; the export names them on stderr. Never copy it to `macros/`, never write a `.frm`
  by hand or add a form to `workbook.json`: without its `.frx` the import fails after the
  old form was removed. If the snapshot has `.frm`/`.frx` files from
  Windows, the export refuses to replace it: export into another folder to look at it.

## The one-way rule — read this before editing anything

**Only `macros\` is imported back into the workbook.** Everything else is export
only:

| In the snapshot | Editing it changes the workbook? |
|---|---|
| `macros\*.bas` `*.cls` `*.frm` | **Yes** — via `import-vba` |
| `power_query\*.pq` | No |
| `forms\*.vba`, `vba_project.json` | No |
| `worksheets\*\*.json`, `ribbon\*.xml` | No |
| `defined_names\data.json`, `connections.json` | No |
| `workbook.json` | No — it is the manifest; it lists which files `import-vba` reads |

So a request like "change this value in the workbook" is **not** done by editing
`data.json`. Editing it silently accomplishes nothing, and the next export throws
the edit away. Say so and change the workbook in Excel instead — or use the snapshot
only to *find* what needs changing.

Two more consequences:

- `export` recreates the output folder from scratch every run. Never keep anything
  of your own in it. A folder that contains the workbook, or that has content but no
  `workbook.json`, is refused; a failed export leaves the old snapshot unchanged.
- `export` reads the workbook **from disk**, so unsaved changes in an open Excel are
  not captured. Ask the user to save first.

## Reading a snapshot

```text
excel_snapshot\
  workbook.json               # manifest: worksheets, vba_components, power_queries
  defined_names\data.json     # name, scope, formula, destinations, flags
  connections.json            # data sources, commands, links to other workbooks; only if there are any
  macros\<Component>.bas|.cls|.frm(+.frx)
  vba_project.json            # references, compile constants, properties of each UserForm
  forms\<Form>.vba            # the code of a UserForm, a copy to read; edit macros\<Form>.frm
  power_query\<Query>.pq      # the M source
  worksheets\<SheetName>\
    sheet.json                # state, dimensions, tables, pivot_ranges
    tables.json               # table content
    data.json                 # populated cells outside any table
    <TableName>\<Column>.txt  # one calculated-column formula per file
    # these only when there is something in them:
    layout.json               # hidden rows/columns, merged cells, frozen panes, filters, protection
    conditional_formats.json  # in the order Excel applies them
    validations.json          # what a cell accepts; "reports_errors": false accepts everything
    number_formats.json       # format -> ranges
    cells.json                # see "How values are encoded"
    pivot_tables.json         # how each is built; its values are in data.json
    charts.json               # type, series (as cell ranges), titles, axes
    links.json  comments.json
    shapes.json               # buttons, controls, shapes, pictures; `macro` is what a click runs
  ribbon\*.xml                # buttons the workbook adds to the ribbon
```

To find out what a macro is called from, search `shapes.json` and `ribbon\` for its name:
renaming or deleting a macro in `macros\` leaves such a button without one. `protection`
lists what is *allowed* on a protected sheet; `"password": true` says there is a password,
which is not shown.

How values are encoded — knowing this avoids misreading a diff:

- A formula is the string with its leading `=`; a plain value is a JSON number,
  string, boolean or `null`.
- Dates are ISO-8601 (`"2023-03-15T00:00:00"`, or `"12:00:00"` for a time-only
  value). An elapsed-time format such as `[h]:mm` becomes **seconds** as a float.
- A table column whose cells are a calculated formula is stored as a path to a
  `.txt` file holding that one formula; non-formula cells in the same column appear
  under `overrides`.
- Other table columns are **positional** lists: a blank inside the data is `null` so
  every later value stays on its row. A trailing run of blanks is dropped, so a
  column may be shorter than the table.
- A string in `data.json` that reads like a formula, an error or a date is one, **unless**
  `cells.json` lists the cell as text. It also lists array formulas, numbers stored as text
  (in `data.json` they have quotes) and the exact text where it has spaces around it.
- `scope` on a defined name is `"workbook"` or the worksheet name.

## Passwords and tokens

`<saved, not shown>` in `connections.json` means that a password or token is saved in the
workbook at that place; `<not shown>` is a value the tool does not know to be harmless.
Never try to find the value and write it anywhere. When the export warns about one, tell
the user: the workbook itself still holds it, and committing the workbook publishes it. A
password written into a `.pq` file or a macro is **not** hidden: point it out before a
commit.

## Common workflows

**Review what changed in a workbook.** Export into the existing snapshot folder and
read the diff:

```powershell
excel-skill-cli export .\MyWorkbook.xlsm --output .\excel_snapshot
git diff -- .\excel_snapshot
```

**Edit a macro as a file.** Edit `macros\<Module>.bas`, then push it back:

```powershell
excel-skill-cli import-vba .\MyWorkbook.xlsm --input .\excel_snapshot
```

The workbook does **not** have to be closed. If it is open, the import goes into
that open workbook and leaves Excel running. Note this also saves the workbook, so
any unsaved edits the user had get committed to disk as well — mention that before
running it on a workbook someone is working in.

**Restore macros from Git.** Check out the snapshot folder at the desired revision,
then `import-vba`. Only VBA is restored; sheet contents are not.

## Diffs that are noise, not change

- **`macros\*.frx`** (UserForm binary resources) of an unchanged form stay the same since
  1.2.0. The first export after the update changes them once. Forms with a control from
  another library (TreeView, ListView, …) can still differ after every export; if only the
  `.frx` changed and not its `.frm`, say that it may be noise.
- **`vba_components` order in `workbook.json`** churns after an `import-vba`,
  because re-imported components land at the end of Excel's collection. Nothing is
  lost.

## Errors and what they actually mean

- *"Unable to access the VBA project…"* — Excel's Trust Center setting **Trust
  access to the VBA project object model** is off. It must be enabled by the user;
  it cannot be set from the CLI.
- *"Excel is busy and refused the call…"* — a dialog is open in Excel, a cell is being
  edited, or Excel is still starting. The CLI has already tried again for 30 seconds. Ask
  the user to finish that in Excel, then run the command again. The Trust Center setting
  has nothing to do with it.
- *"import-vba works only on Windows…"* — this is not Windows. Nothing was changed; the
  import has to be run on a machine with Excel.
- *"the project is protected with a password"* / *"is encrypted with a password"* (Linux)
  — the user has to remove the protection in Excel; there is no way around it here.
- *"Snapshot manifest not found"* — the `--input` folder is not an export (no
  `workbook.json`).
- *"property OleObjectBlob … invalid file reference"* on import — a `.frm` is
  present without its matching `.frx`. Both files are required for a UserForm.

Errors that come from Excel are **localized to the Office UI language**, so match on
what the message is about rather than its exact wording.

## Notes

- Sheet folder names are sanitized for Windows and de-duplicated, so a folder name
  may not equal the sheet name exactly — `sheet.json` and `workbook.json` carry the
  real `name`.
- A workbook with no Power Query simply gets an empty `power_query\` folder.
- The tool never modifies the workbook during `export`; it opens it read-only.
- For a workbook without macros Excel on Windows exports empty modules it makes up for
  the workbook and its sheets; on Linux `macros/` is empty. Not a change.
