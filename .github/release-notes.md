Windows only. Requires Microsoft Excel, and **Trust access to the VBA project object
model** enabled in Excel's Trust Center for anything that touches VBA.

### Install or update

```powershell
irm https://github.com/sashasoft90/excel-skill/releases/latest/download/install.ps1 | iex
```

The same command installs and updates, per-user, without administrator rights.

Or download `excel-skill-cli.exe` below and put it on your PATH. The `.zip`
additionally contains `skills\excel-workbook-git`, the skill that teaches an AI coding
agent to drive this tool.

Checksums for every asset are in `SHA256SUMS`.
