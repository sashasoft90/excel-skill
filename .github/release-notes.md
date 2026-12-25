**New in 1.2.0: a change a person makes in Excel shows in the diff.** The snapshot now also
has connections, the macros behind buttons and shapes, links, comments, protection, hidden
and merged cells, number formats, conditional formats, validations, pivot tables, charts,
the ribbon, the references of the VBA project and the code of UserForms. All of it is read
from the file, so Windows and Linux write the same.

**A saved password or token in a connection is not exported.** The snapshot says that one is
saved, and the export warns. Passwords inside VBA code and Power Query are still exported as
part of the code.

**The snapshot format is now 2.** The first export after the update adds files and shows as
one large diff; commit it on its own. Existing files keep their form. Version 1.1.0 refuses to
import a snapshot in format 2, so update everybody who shares a repository.

**Also:**

- Workbooks with icon sets and some other conditional formats made the export crash; they
  are read now.
- The `.frx` of an unchanged UserForm stays the same (Windows).
- While Excel is busy the tool tries again for 30 seconds and then names that as the cause,
  instead of blaming the Trust Center setting (Windows).

The last two are covered by automated tests only and have not been run with Excel yet: keep a
copy of the workbook, and please report what goes wrong.

- **Windows:** requires Microsoft Excel, and **Trust access to the VBA project object
  model** enabled in Excel's Trust Center for anything that touches VBA.
- **Linux:** x86_64, no other requirements.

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
