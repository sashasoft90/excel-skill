**New in 1.1.0: `export` runs on Linux, without Excel.** For the same workbook it writes
the same snapshot as on Windows. UserForms are left out there, with a warning, and
`import-vba` still needs Windows. The snapshot format and the command line are unchanged.

**Safer on both systems:** a failed export leaves the previous snapshot as it was. An output
folder that contains the workbook, or that has content but no `workbook.json`, is now
refused; earlier versions deleted it.

- **Windows:** requires Microsoft Excel, and **Trust access to the VBA project object
  model** enabled in Excel's Trust Center for anything that touches VBA.
- **Linux:** x86_64, no other requirements.

`import-vba` now accepts macro files with any line endings and in UTF-8. In modules, classes
and forms a character that Windows-1252 does not have is an error; the code of
`ThisWorkbook` and of sheets goes to Excel as Unicode. Until now a class with LF, as Git
often checks it out, could arrive in Excel as an ordinary module, and an `ä` saved as UTF-8
could arrive garbled. All files are checked before the workbook is changed. This part is
covered by automated tests only and has not been run with Excel yet: keep a copy of the
workbook, and please report what goes wrong.

### Install or update

Linux:

```sh
curl -fsSL https://github.com/sashasoft90/excel-skill/releases/latest/download/install.sh | sh
```

Windows:

```powershell
irm https://github.com/sashasoft90/excel-skill/releases/latest/download/install.ps1 | iex
```

The same command installs and updates, per-user, without administrator or root rights.

Or download `excel-skill-cli.exe` or the Linux `.tar.gz` below and put the binary on your PATH.

### AI agent skill

The binary carries the skill that teaches an AI coding agent to drive this tool, so it
always matches the installed version:

```powershell
excel-skill-cli skill --global
```

Checksums for every asset are in `SHA256SUMS`.
