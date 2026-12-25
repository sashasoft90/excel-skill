# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A CLI that exports an Excel workbook (`.xlsm`/`.xlsx`) into a folder of diff-friendly files so workbook changes show up as normal file diffs in Git, plus an `import-vba` command that writes VBA source from a snapshot back into a workbook.

A single Rust binary, `excel-skill-cli`, with the crate at the repository root
(`src/`). It used to be a Python CLI plus a Rust port; the Python implementation was
removed once the two produced byte-identical snapshots and that output was frozen as
the golden test. Git history before that point contains `main.py` and `rust_cli/`.

`export` runs on Windows and Linux, `import-vba` on Windows only. On Windows the tool
drives Microsoft Excel and needs **Trust access to the VBA project object model** enabled
in Excel's Trust Center for anything touching VBA. On Linux there is no Excel: VBA and
Power Query are read from the workbook file. **Both must write the same snapshot**, so a
change of machine makes no diff; `tests/golden.rs` compares against the same
`tests/expected` on both.

`skills/excel-cli/SKILL.md` is a shipped artifact, not documentation about this
repository: it is the skill *users* install so their agent can drive the CLI against
their own workbooks. Any change to the CLI surface or the snapshot format has to be
reflected there too — especially the one-way rule that only `macros\` imports back,
which is the mistake it exists to prevent.

It is **embedded into the binary** with `include_str!` (`src/skill.rs`) and written out
by `excel-skill-cli skill`, so the installed tool and its skill cannot drift. Do not
ship it as a loose file in the release archive as well — one copy, one source of truth.
`skill` also deletes copies left under `SUPERSEDED_NAMES`, but only after confirming
their front matter identifies them as ours; extend that list rather than renaming
silently. Installed files get a version stamp so a stale copy is visible; there is
deliberately **no registry of install locations**, because rewriting skills inside
project repositories the user is not working in would produce commits they never asked
for.

## Commands

A `Taskfile.yml` exists — prefer `task` over raw commands.

```powershell
task build
task test         # unit tests plus the golden snapshot comparison (on Windows needs Excel)
task test-unit    # only the fast unit tests, no Excel
task lint         # cargo fmt --check and clippy
task export WORKBOOK=.\MyWorkbook.xlsm OUTPUT=.\snapshot
task import-vba WORKBOOK=.\MyWorkbook.xlsm INPUT=.\snapshot
task accept-snapshot   # regenerate tests\expected after an intended format change
```

Single test by name: `cargo test every_line_ends_with_crlf`.

### Testing strategy

Two layers, and the split matters:

- **Unit tests** in `#[cfg(test)] mod tests` inside each module cover pure helpers —
  filename sanitizing, column letters, date-format classification, XML parsing. They
  never touch Excel and run in milliseconds.
- **`tests/golden.rs`** runs the real binary over `tests/fixture.xlsm` and compares
  the whole snapshot byte for byte against `tests/expected`. This is the test that
  catches actual regressions; every bug this exporter has had (path handling, lost
  defined names, sheet metadata, cell typing, line endings, ordering) shows up only
  in the finished snapshot, not in a helper. On Windows it needs Excel and takes a few
  seconds; on Linux it needs nothing.
- **`tests/details.xlsx`** is a second workbook, written by `tests/make_details.py`, for
  what `src/details` exports. A unit test compares those files on both systems without
  Excel; the golden test compares its whole export, on Linux only.
- **`tests/without_excel.rs`** (not on Windows) runs the binary on workbooks made in the
  test: forms, locked and damaged projects, other code pages, several queries.
- **`tests/install.sh`** runs `install.sh` against a local fake release.

The fixture has no UserForms yet: `src/frx.rs` makes `.frx` comparable, but that has to be
confirmed with Excel first (`docs/TODO.md`).

When you intend to change the output format, regenerate the snapshot with
`task accept-snapshot` and **review that diff carefully** — it is the only thing
standing between a deliberate format change and a silent regression.

## The compatibility contract

`README.md` has a **Compatibility** section that is a promise to users, not a
description. Before changing anything user-visible, check it still holds:

- The **CLI surface** — subcommand names, arguments, flags — follows semver. Renaming
  or removing one is a major release.
- The **snapshot format** is versioned separately by `format_version`. Changing the
  exported files means bumping `SNAPSHOT_FORMAT_VERSION` and shipping a **minor**
  release. That is only defensible because an older build *refuses* a newer snapshot
  instead of misreading it — keep that check working (`import_vba_project`), and keep
  reading older formats.
- Byte-for-byte export stability across versions is explicitly **not** promised, so a
  deliberate format change is allowed. Silent format changes are not: bump the version
  and let `warn_on_format_change` fire.

If a change cannot fit those rules, the honest move is a major release, not quietly
widening what the README claims.

## Releasing

Distribution is GitHub Releases only — no package manager. `.github/workflows/release.yml`
runs on a `v*` tag and publishes the Windows binary and `.zip`, the static Linux binary
(musl) and `.tar.gz`, `install.ps1`, `install.sh`, and one `SHA256SUMS` over all of them.
The asset names are fixed: both installers fetch by name from `releases/latest`.

Steps for a release:

1. Bump `version` in `Cargo.toml`. A candidate has its own, `1.1.0-rc.1`; the release is a
   commit that sets `1.1.0`. The workflow stops when tag and version differ.
2. **Regenerate the golden snapshot** — `task accept-snapshot`. The version string
   lands in `workbook.json` as `generated_by`, so a bump makes `tests/golden.rs` fail
   until the snapshot is refreshed. The diff should be exactly that one line; if it is
   not, something else changed and needs review.
3. Commit, tag `vX.Y.Z`, push the tag. A tag with a hyphen (`v1.1.0-rc.1`) becomes a
   GitHub pre-release: people can try its assets, the installers keep serving the last
   full release.

Things the workflow deliberately does:

- **Each binary is built once** and every asset reuses that same file. Rust builds are
  not reproducible, so rebuilding would change the checksum and break anything that
  pinned it.
- **It runs the whole CI first**: `ci.yml` is called as a job, and nothing is published
  when it is red.
- **A last job publishes**, after both builds succeeded, because only there are all files
  present for `SHA256SUMS`. `install.ps1` hashes through .NET, not `Get-FileHash`: that
  cmdlet lives in a module and a restricted PowerShell can be missing it.

CI (`ci.yml`) runs everything on Linux, the golden test included, but on Windows **only
fmt, clippy and the unit tests**: GitHub's runners have no Office. The COM side of
`tests/golden.rs` has to be run on a machine with Excel before tagging.

`install.sh` is POSIX `sh`, not bash; `shellcheck` runs in CI.
`install.ps1` must stay **pure ASCII**. Windows PowerShell 5.1 reads a `.ps1` without a
BOM as ANSI, so a stray em dash decodes to garbage and breaks string parsing — with
cascading syntax errors that point nowhere near the real line.

## Architecture

### Three readers, split by what can see the data

The export is organized by *how the data is reachable*, not by feature area. Knowing
which of the three a field comes from tells you where to look when it is wrong:

1. **`umya-spreadsheet`** (`src/main.rs`) — workbook structure, worksheet metadata,
   tables and cells, straight from the file. No Excel process involved.
2. **The xlsx package itself** (`src/package.rs`) — what umya does not expose:
   the full attribute set of defined names, pivot table ranges, and which cells hold
   an empty string. Reads the zip and its XML directly.
   `src/details/` builds on it: everything a person can change beyond values, tables, names
   and code, one module per kind. It never uses COM, and it writes a file only when there
   is something in it.
3. **VBA components and Power Query**, which are not in the file's XML in a readable
   form. Two implementations, chosen at compile time:
   - Windows: **Excel COM automation** (`src/excel.rs` over `src/com.rs`). `com.rs`
     implements late-bound `IDispatch` by hand (`get_property` / `put_property` /
     `call_method` / `call_method_with_args` / `call_get`).
   - elsewhere: **the file** (`src/workbook_file.rs`) — `src/ovba.rs` reads
     `vbaProject.bin` (MS-OVBA), `src/mashup.rs` the `DataMashup` part (MS-QDEFF).
     `mashup.rs` is compiled for unit tests on Windows as well; `ovba.rs` also reads the
     references and the code of forms there, so both systems write the same.
   - `src/components.rs` holds what both write into the manifest.

`workbook.json` is the manifest tying the phases together: worksheet list plus the
exported `vba_components` and `power_queries` entries. `import-vba` reads that
manifest to know which files map to which components.

### Snapshot layout

```text
snapshot\
  workbook.json               # manifest: worksheets, vba_components, power_queries
  defined_names\data.json
  connections.json            # only when there are any, like every file from src/details
  vba_project.json forms\<Form>.vba   # references, code of forms; src/details/vba.rs
  macros\<Component>.bas|.cls|.frm(+.frx)
  power_query\<Query>.pq
  worksheets\<SheetName>\
    sheet.json                # metadata: state, dimensions, max_row/col, tables, pivot_ranges
    tables.json               # table content + calculated-column references + overrides
    data.json                 # populated cells outside any table
    <TableName>\<Column>.txt  # one calculated-column formula per file
    layout.json links.json comments.json shapes.json cells.json number_formats.json
    conditional_formats.json validations.json pivot_tables.json charts.json  # src/details
  ribbon\*.xml
```

The output directory is **replaced as a whole on every run** — that is deliberate, so items deleted in Excel disappear from Git too. `src/snapshot_dir.rs` writes the new one beside the old one and swaps them only when it is complete; nothing else may delete or write into the output directory. Don't change it to a merge/update strategy.

### VBA import semantics

`import-vba` behaves differently per component type, and this asymmetry matters:
- `document_module` (type 100: `ThisWorkbook`, sheet modules) **cannot** be removed/re-added. Its code is replaced in place via `CodeModule.DeleteLines` + `AddFromString`, after `strip_vba_export_metadata()` removes the `VERSION`/`BEGIN…END`/`Attribute VB_*` header that `Export` wrote.
- All other types are removed from `VBComponents` and re-`Import`ed from file.
- Replacing an existing document module with a non-document type is a hard error.
- If the target workbook is already open in Excel, the import goes into that live instance and leaves it running; otherwise a private Excel instance is created, the file opened read-write, saved, and closed.
- Finding that live workbook goes through the **Running Object Table**, not `GetActiveObject`. Excel registers every open workbook in the ROT under its full path, so enumerating it finds the workbook whichever instance holds it. `GetActiveObject` returns whichever instance registered first, so with several Excel processes — easily caused by a stray hidden one from crashed automation — it misses the workbook and the import silently falls back to the copy on disk. Do not "simplify" this back.
- Either way the import calls `Workbook.Save`, so importing into an open workbook also commits whatever unsaved edits the user had in it.

### Reading VBA without Excel

What `workbook_file.rs` cannot reproduce it refuses or reports on stderr:

- **UserForms** get no file and no manifest entry. `import-vba` removes the old form
  before it imports the new one, so a `.frm` without a valid `.frx` destroys the form.
  Never write one to make the snapshot look complete: the code of forms goes to `forms\`
  under another suffix, and not into `vba_components`. An existing snapshot with form
  files is not replaced.
- **A locked project is an error**, although the source is readable in the file: Excel
  refuses it on Windows, and the lock is somebody's decision.
- **`VB_Base`, `VB_TemplateDerived` and `VB_Customizable`** are in the file, but
  `VBComponent.Export` leaves them out, so the reader does too.
- **Source stays bytes in the project's code page.** That is what Excel writes and what it
  expects on import; do not convert it to UTF-8. The import accepts UTF-8 as well.

## Traps

Each of these cost real debugging time; none is discoverable from the API surface.

**Excel COM rejects `\\?\` paths.** `Path::canonicalize` adds that prefix on
Windows, and `Workbooks.Open` then fails with nothing but "the Open method of the
Workbooks object could not be executed". Paths handed to Excel must be absolute
(Excel resolves relative ones against *its* working directory, not yours) and
free of the prefix — see `excel_path_string` in `src/excel.rs`.

**`Workbooks.Open` needs its filename positional.** Passing `Filename` as a named
COM argument fails; the optional flags must be named. Hence
`call_method_with_args`, which takes both.

**umya panics on ordinary workbooks**, on any icon set in a conditional format for
example. That is why it gets a copy with only cells and tables in it (`src/slim.rs`). When
you need something else from a workbook, read it in `src/details`, not through umya.

**umya-spreadsheet surprises**, all verified against 2.3.3. The middle three are
worked around by reading the xlsx package directly in `src/package.rs`; the others
are handled inline:
- `Worksheet::get_sheet_state()` returns a field the reader never fills — always
  empty. The real value is `get_state()`, an enum needing `EnumTrait` in scope.
- Defined names are split: sheet-scoped ones and ones whose address names a sheet
  live on that `Worksheet`, only the rest on the `Spreadsheet`. Reading just
  `Spreadsheet::get_defined_names()` loses most of them.
- `Worksheet::get_pivot_tables()` is `pub(crate)`, so pivot ranges are
  unreachable from outside the crate.
- A cell holding an empty shared string decays to `CellRawValue::Empty`,
  indistinguishable from a blank cell.
- `calculate_worksheet_dimension()` always anchors at A1, while the snapshot spans
  the populated cells — hence `sheet_bounds()`.
- `helper::date::excel_to_date_time_object` treats a serial below 1 as a *Unix*
  timestamp, so sub-day values must be formatted by hand.

**Normalize newlines from XML, never from COM.** An XML parser is required to collapse
CRLF, but quick-xml (under umya) hands back the raw bytes, so multi-line formulas
arrive with Excel's CRLF and need `normalize_newlines`. Power Query text comes from
COM and must be left alone — normalizing it would change the snapshot.

**The snapshot format follows openpyxl's semantics** because the exporter was
validated against a Python implementation built on it. That is why dates become
ISO-8601 strings, an elapsed-time format becomes seconds as a float, and
`is_date_format` is a faithful port including its quirks (`[h]:mm` is a duration,
`yy/mm/dd@` is still a date). Don't "clean up" that classification — it is
deliberate, and `tests/expected` encodes it.

**A `.frx` as Excel writes it differs on every run**: a time, and old memory in padding and
free space. `src/frx.rs` sets that to zero, and only if it can read the whole file; a file
it does not understand stays untouched, because a broken `.frx` destroys the form on import.
Never "repair" one. `docs/TODO.md` has what is known and what still needs a run with Excel.

**Excel writes macro files with CRLF, `tests/expected` has LF.** Git normalized them on
commit, so the repository never shows it. The Linux export writes LF, equal to what is
committed. Excel needs CRLF on import — with LF alone a class arrives as an ordinary
module — and reads UTF-8 as ANSI, so `src/import_file.rs` hands it a temporary copy. Never pass a snapshot file to
`VBComponents.Import` directly.

**Importing VBA reorders `VBComponents`.** Non-document components are removed
and re-imported, so they land at the end and `workbook.json`'s
`vba_components` order churns after every `import-vba`. Nothing is lost.

**A busy Excel refuses calls** with `0x80010001`, `0x8001010A` or `0x800AC472` and has done
nothing then, so `com.rs` makes the call again (`src/busy.rs`). It ends in the error
`ExcelBusy`; do not wrap it in a message that blames something else, such as the Trust
Center setting, which GitHub issue 1 was about.

**A localized Excel rejects English formula strings.** COM calls that take a
formula (`Names.Add`, `Range.Formula`) expect the argument separators and decimal
mark of the Office UI language — on a German install `=0.19` is refused while
`=19` is accepted. Excel's COM error messages come back localized too, so don't
match on their text. Keep test fixtures free of decimal separators, or build
formulas via `FormulaR1C1`.

**A password must not reach the snapshot.** Everything that comes from a connection or an
address goes through `src/secrets.rs`. A connection string is an allowlist: a setting that
is not known to be harmless is hidden. Never print such a value in an error either. A new
source of free text (a parameter, a query, a link) needs the same treatment and a test
with a made-up password.

## Conventions

- Keep exports deterministic and diff-friendly. Reuse the existing naming helpers — `build_unique_names()`, `uniquify_filename()`, `make_safe_filename()` — instead of inventing new sanitizing logic. Uniqueness is tracked case-insensitively because the target filesystem is Windows.
- All artifacts go through `write_json()` / `write_text()`, which force UTF-8, LF newlines, and a trailing newline. Do not write files directly.
- Worksheet data is split by semantic type. Keep VBA, Power Query, defined names, sheet metadata, table content, and free cells as separate artifacts rather than merging them.
- Table calculated-column formulas live in separate `.txt` files referenced from `tables.json`; non-formula cells inside such a column are recorded under `overrides`.
- Table column values are positional: a blank inside the data is `null`, and only the trailing run of blanks is dropped. Never compact them — that silently shifts every later value onto the wrong row.
- Any change to the output changes `tests/expected`. Regenerate it deliberately with `task accept-snapshot` and read the diff; never edit files under `tests/expected` by hand.
- Use Windows-style paths in commands, docs, and examples, except where they are about Linux.
- Python: `>=3.13` (`.python-version` pins 3.14), always via `uv`. Rust: edition 2024.
