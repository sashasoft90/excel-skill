# Copilot instructions for this repository

The guidance for this repository is maintained in a single place: [`CLAUDE.md`](../CLAUDE.md).

Read it before changing anything here. It covers the commands, the three-reader
architecture, the testing strategy (unit tests plus the golden snapshot in
`tests/expected`), and a "Traps" section documenting Excel COM and
`umya-spreadsheet` behaviours that are not discoverable from their APIs.

The short version:

- Rust CLI. On Windows it drives Microsoft Excel and needs **Trust access to the VBA
  project object model** for anything touching VBA. On Linux `export` reads the same data
  from the workbook file; `import-vba` is Windows only.
- Both systems must write the same snapshot.
- `task test` runs the unit tests plus a byte-for-byte comparison of a real export
  against `tests/expected`. Any output change means regenerating that snapshot with
  `task accept-snapshot` and reviewing the diff — never edit it by hand.
- Keep the export deterministic and diff-friendly; that is the entire point of the
  tool.
