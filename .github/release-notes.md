Windows only. Requires Microsoft Excel, and **Trust access to the VBA project object
model** enabled in Excel's Trust Center for anything that touches VBA.

### Install or update

```powershell
irm https://github.com/sashasoft90/excel-skill/releases/latest/download/install.ps1 | iex
```

The same command installs and updates, per-user, without administrator rights.

Or download `excel-skill-cli.exe` below and put it on your PATH.

### AI agent skill

The binary carries the skill that teaches an AI coding agent to drive this tool, so it
always matches the installed version:

```powershell
excel-skill-cli skill --global
```

Checksums for every asset are in `SHA256SUMS`.
