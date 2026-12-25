# Excel Skill Cli

Put Excel workbooks under version control. `export` writes a workbook out as
diff-friendly files, so changes show up as ordinary Git diffs instead of an
unreviewable binary blob; `import-vba` writes VBA source from such a snapshot back
into the workbook.

## What it exports

- VBA components into separate files under `macros\`
- References, compile constants and the code of UserForms into `vba_project.json` and
  `forms\`, to read and compare
- Power Query queries into separate `.pq` files under `power_query\`
- Defined names into `defined_names\data.json` with scope, formula, destinations and
  the rest of their attributes
- Data connections and links to other workbooks into `connections.json`: where the data
  comes from, the command, when it is refreshed. A saved password or token is **never**
  written; see [Passwords and tokens](#passwords-and-tokens)
- Per worksheet:
  - `sheet.json` with structural metadata, including pivot table ranges
  - `tables.json` with table content and calculated-column formulas
  - `data.json` with populated non-table cells
  - `layout.json`: hidden rows and columns, merged cells, frozen panes, filters, protection
    and which cells it leaves unlocked
  - `links.json` and `comments.json`, threads included
  - `conditional_formats.json` in the order in which Excel applies them, and
    `validations.json`
  - `number_formats.json`: the cells of each number format
  - `cells.json` for what looks the same in `data.json`: a text `#N/A` and the error, a text
    `=A1` and the formula, a number stored as text, array formulas, spaces around a text
  - `pivot_tables.json`: source, rows, columns, filters, values, hidden items
  - `charts.json`: type, series with their cells, titles, axes
  - `shapes.json`: buttons, controls, shapes and pictures, with **the macro behind each**
- Buttons the workbook adds to the ribbon into `ribbon\`

A file is written only when there is something to say: no comments, no `comments.json`.

This targets `.xlsm` and `.xlsx` workbooks.

## What works where

| | Windows with Excel | Linux |
|---|---|---|
| `export`: sheets, tables, names, pivot ranges | yes | yes |
| `export`: VBA modules, classes, document modules | yes | yes, read from the file |
| `export`: Power Query | yes | yes, read from the file |
| `export`: connections, layout, links, comments, shapes, formats, rules, pivot tables, charts | yes | yes, the same bytes |
| `export`: references, code of UserForms as text | yes | yes, the same bytes |
| `export`: UserForms that can be imported | yes | **no** — reported on stderr |
| `import-vba` | yes | **no** — stops with an error, changes nothing |
| `skill` | yes | yes |

Commit the snapshot from either system: for the same workbook both write the same
content. [Exporting on Linux](#exporting-on-linux) lists the exceptions.

## Requirements

On Windows:

- Microsoft Excel
- In Excel: enable **Trust access to the VBA project object model**
  (Trust Center → Macro Settings), needed for anything touching VBA

On Linux: nothing but an x86_64 machine. The binary is static and runs on old
distributions too.

## Install

### Linux

```sh
curl -fsSL https://github.com/sashasoft90/excel-skill/releases/latest/download/install.sh | sh
```

The same command installs and updates. It puts one executable in `~/.local/bin` and
verifies the download against the published SHA256; no root needed. Add options after
`sh -s --`: `--skill` also installs the AI agent skill into the current project,
`--dir <path>` installs somewhere else.

### Windows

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

The result is `target\release\excel-skill-cli.exe`, or `target/release/excel-skill-cli`
on Linux.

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

### Exporting on Linux

There is no Excel to ask, so VBA and Power Query are read from the workbook file. What
that means:

- **UserForms cannot be imported from it.** A form needs its binary `.frx`, which only Excel
  can write, and a `.frm` without it breaks the form on import. So the snapshot has the code
  of a form only as text in `forms/`, where `import-vba` does not look, and the export names
  these forms. `import-vba` does not touch them, so the workbook keeps them. A snapshot from
  Windows that holds the files of forms is not replaced: export into another folder.
- **A project locked with a password is refused**, as it is on Windows. So are workbooks
  that need a password to open, and damaged ones. The previous snapshot stays in place.
- **A workbook without macros gets an empty `macros/`.** Excel on Windows invents an empty
  module for the workbook and for each sheet of such a file, named in the language of the
  installation; the file itself contains none.
- **A very long name in a non-Latin script is refused.** Linux allows 255 bytes for a file
  name, which is about 125 Cyrillic letters; Windows allows more. The error names the
  column or query.
- **Macro files are in the code page of the workbook**, not UTF-8 — on both systems. For
  Western European text you may save them as UTF-8 too; otherwise keep the encoding.

### Passwords and tokens

A connection can hold a password, and a snapshot is made to be pushed. So:

- `connections.json` says `<saved, not shown>` where a password or token is, and the export
  names the connection on stderr. Everybody who has the workbook can still read it there.
- Of a connection string only known, harmless settings show their value. Any other one is
  `<not shown>`, and so is text that looks like a key. A change of such a value is not
  visible in Git.
- The name of the computer in an ODBC connection is left out: it changes with every person
  who saves.
- What people wrote themselves is exported as it is: VBA, Power Query, the ribbon, cells,
  comments, the text on shapes and the arguments of a macro behind a button. The export
  warns when a password or token seems to be written into a query or the ribbon; for the
  rest it does not.
- It recognizes a secret by its name (`password`, `token`, `key` ..., also in German and a
  few other languages) or its look. Where the end of one is unclear, the rest of the line is
  hidden too. One
  passed to a stored procedure by position, `EXEC Report 'summer'`, has neither.

### What is not exported

A change of these does not show in the diff:

- fonts, fills, borders and column widths, print settings
- how a chart looks, beyond its type, series, titles and axes
- slicers and timelines, the data model with its relationships and measures, what-if
  scenarios, the pictures themselves
- on Linux, the controls of a UserForm; its code and its own properties are there

### Encoding and line endings of macro files

Excel writes `.bas`, `.cls` and `.frm` in the code page of the workbook and with CRLF. The
Linux export keeps the code page and writes LF, Git may change the line endings, and many
editors save UTF-8. `import-vba` accepts all of it: when a file is not fit for Excel, it
imports a temporary copy with CRLF and with UTF-8 converted to Windows-1252. The snapshot
is not changed. All files are checked first, and an error names the module and leaves the
workbook as it was:

- Modules, classes and forms: a character that Windows-1252 does not have is an error.
- `ThisWorkbook` and sheet modules: the code goes to Excel as Unicode and is not checked
  for that. Excel keeps what the code page of the machine has.
- UTF-16, and a form whose `.frx` is missing, are errors.

One limit: a file counts as UTF-8 when all of it is valid UTF-8. A short text in a Thai,
Chinese or Korean code page can be that by chance. `import-vba` names every file it
converts; import such a module by hand.

If Git shows whole macro files as changed after a change of machine, add `*.bas text`,
`*.cls text`, `*.frm text` and `*.frx binary` to the `.gitattributes` of that repository.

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
  connections.json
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
      layout.json
      shapes.json
```

## Notes

- The exporter recreates the output folder on every run, so items deleted in Excel
  disappear from Git too. The new snapshot takes the place of the old one only when it
  is complete, so a failed export changes nothing.
- An export that is killed (Ctrl-C, power loss) leaves a folder `.xlsnap-…` beside the
  snapshot. Git ignores it. An export names it at the end; delete it when no export is running.
  If a snapshot is missing because of that, it is in that folder, and the message has the
  command that brings it back.
- An output folder that contains the workbook, or that has content but no `workbook.json`,
  is refused, because replacing it would delete your files.
- Table columns with calculated formulas are stored as separate `.txt` files;
  non-formula cells inside such a column are recorded as `overrides` in
  `tables.json`.
- Values in a table column are positional, so a blank inside the data becomes `null`
  and keeps every later value on its own row. A trailing run of blanks is dropped
  rather than padding the file, since tables are routinely sized well beyond their
  content.
- Dates are written as ISO-8601, and an elapsed-time format (`[h]:mm`) as seconds.
- **The `.frx` of an unchanged form stays the same.** Excel stamps the time of the export
  into it and leaves scraps of memory between the values; the export sets both to zero. Two
  cases remain: a control from another library, such as a TreeView, keeps data of its own
  that can change, and a `.frx` that cannot be read completely stays as Excel wrote it,
  with a warning.
- **While Excel is busy**, with an open dialog or a cell being edited, it refuses every
  call. The tool tries again for 30 seconds and then says so.

## Compatibility

Two things are versioned here, on purpose, and they move independently.

### The tool follows semantic versioning

`MAJOR.MINOR.PATCH`, covering the **command line surface**: subcommand names, their
arguments and flags. Removing or renaming any of them is a major release.

### The snapshot format has its own version

`workbook.json` carries `format_version`. That is the number to reason about when a
snapshot is committed to a repository:

- A tool reads any snapshot whose `format_version` is **at or below** its own.
- It **refuses** a newer one, with a message telling you to update — it never guesses
  at a format it does not know.
- `workbook.json` also records `generated_by`, so the producing version is visible in
  the diff.

So **upgrading is always safe**. Downgrading is not: an older build refuses a newer
snapshot, and you re-export with the older build to go back.

A change to the exported files bumps `format_version` and ships as a **minor**
release, not a major one. That is a deliberate choice: older snapshots keep being
readable, and the only failure mode — an old tool meeting a new snapshot — is an
explicit refusal rather than silent corruption. When a re-export crosses a format
version, the tool says so up front, because the resulting diff looks like the whole
workbook changed when nothing did.

### What is not promised

- **Byte-for-byte stability of the export between versions.** A minor release may
  change the snapshot; that is exactly what `format_version` is for. Pin the version
  if you need identical output over time.
- **Reproducible `.frx` in every case.** Controls from other libraries can write different
  data on every run; see [Notes](#notes).
- **The order of `vba_components` in `workbook.json` after an `import-vba`.** Excel
  moves re-imported components to the end of its collection. Nothing is lost.
- **A library API.** This is a binary, not a crate to depend on. The Rust modules are
  internal and change freely.
- **UserForms and `import-vba` without Windows and Excel.** See
  [What works where](#what-works-where).
- **An identical `macros/` for a workbook without macros.** Excel makes up modules that
  the file does not contain; see [Exporting on Linux](#exporting-on-linux).

## Using it with an AI coding agent

The tool ships a skill for AI agents that support them (Claude Code and compatible
tools). It teaches the agent the commands, how to read a snapshot, and the rules that
are easy to get wrong — above all that **only `macros\` is imported back**, so editing
`data.json` to "change a value" does nothing.

The binary carries the skill and writes it out itself:

```powershell
excel-skill-cli skill            # into .claude/skills of this project
excel-skill-cli skill --global   # into .claude/skills of your home directory, for every project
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
task test         # unit tests plus the golden snapshot comparison (on Windows needs Excel)
task test-unit    # only the fast unit tests, no Excel
task lint         # cargo fmt --check and clippy
```

`tests\golden.rs` exports `tests\fixture.xlsm` and compares the result byte for byte
against the committed snapshot in `tests\expected`. That fixture covers tables with
calculated columns, pivot tables, Power Query, defined names, and every VBA component
type. When a format change is intended, regenerate the snapshot with
`task accept-snapshot` and review the diff.
