**New in 1.1.0: `export` runs on Linux, without Excel.** For the same workbook it writes
the same snapshot as on Windows. UserForms are left out there, with a warning, and
`import-vba` still needs Windows. The snapshot format and the command line are unchanged.

**Safer on both systems:** a failed export leaves the previous snapshot as it was. An output
folder that contains the workbook, or that has content but no `workbook.json`, is now
refused; earlier versions deleted it.

- **Windows:** requires Microsoft Excel, and **Trust access to the VBA project object
  model** enabled in Excel's Trust Center for anything that touches VBA.
- **Linux:** x86_64, no other requirements. If macros go back to Excel from there, set the
  [line endings in `.gitattributes`](https://github.com/sashasoft90/excel-skill#line-endings-of-macro-files).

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
