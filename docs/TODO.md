# TODO

Deferred work, with the findings that motivated it. Nothing here blocks a release.

---

## Normalize exported `.frx` so UserForms stop churning in Git

**Filed:** 2026-07-28 · **Priority:** low (cosmetic, but it undermines the whole
point of the snapshot) · **Effort:** medium

### Problem

Every export rewrites the `.frx` resource of each UserForm with different bytes,
even when the workbook has not been touched. Those files therefore show up as
modified in `git status` after every export, which trains everyone to ignore
binary changes in the snapshot — exactly the habit a diff-friendly export exists
to prevent.

This is Excel's own doing, not this repository's: two consecutive runs of the
*same* CLI produce different `.frx` bytes. Both implementations are affected
equally.

### Root cause — already investigated, do not re-derive

Two independent sources, confirmed by diffing two consecutive exports of an
unmodified macro-enabled workbook containing UserForms:

1. **An export timestamp.** An 8-byte Windows `FILETIME` at offset `0x484` holding
   the moment the file was written. Verified by decoding it: the value matched the
   file's own mtime to the millisecond. The offset was `0x484` in both forms
   examined despite different file sizes, so it looks like a fixed header field —
   confirm rather than assume.

2. **Unzeroed string padding.** Strings in the form binary (font names, control
   names) are length-prefixed and padded to a 4-byte boundary, and Excel leaves the
   padding uninitialized. It carries fragments of whatever was in its buffer, so
   the noise reads as scraps of unrelated text. The pattern, with string lengths
   from the forms examined:

   | string length | padding bytes | run A | run B |
   |---|---|---|---|
   | 6 (e.g. a font name) | 2 | `or` | `e ` |
   | 6 (a control name) | 2 | `ag` | `e ` |
   | 6 (another control) | 2 | `\x00\x00` | `Bu` |
   | 11 (a longer control name) | 1 | `-` | `n` |

   Note run B repeating `e ` while run A varies: whatever sat in the buffer stayed
   constant for the length of one export and differed between exports.

Scale: one form differed in 45 of 4120 bytes across 22 runs, another in 11 of 3096
across 7 runs. One run is the timestamp; every other run is padding.

The container is *not* an OLE compound file — it starts with `4c 42` (`LB`), the
VBA form designer format, so compound-file tooling will not read it.

### Two things already ruled out

- **Dropping `.frx` from the snapshot does not work.** Importing a `.frm` without
  its sibling `.frx` fails with *"property OleObjectBlob in \<form\> contains an
  invalid file reference"*. The files are required for `import-vba` to restore
  forms.
- **Normalizing only the timestamp does not help.** It is a single run out of 22;
  the padding keeps the file churning.

### Why it is worth doing

Zeroing the timestamp *and* the padding produces a `.frx` Excel still accepts:
after such an import every component was present, the forms intact, and the form
code came back byte-identical apart from the one blank line Excel inserts on any
round-trip. So these bytes are genuinely ignored on read, and a normalizer is
sound in principle rather than a gamble.

### What to build

A normalization pass applied to each `.frx` right after `VBComponent.Export`,
before it is written into the snapshot:

1. Zero the 8-byte `FILETIME` (locate it via the header layout, not a hardcoded
   offset, unless the layout proves it is fixed).
2. Walk the form's control records per **MS-OFORMS** and zero the alignment
   padding that follows every length-prefixed string.

Put it in the Rust side (`rust_cli/src/`) and mirror it in `main.py`, since both
exporters must keep producing identical snapshots.

The caveat that makes this medium rather than small effort: the investigation
above located the padding by *diffing two exports*, which is a lab technique, not
an algorithm. A shippable version has to find string boundaries from the format
itself.

### Acceptance criteria

- Exporting the same unmodified workbook twice yields byte-identical `.frx`, so
  `diff -r` between two snapshots is empty **without** the `-x "*.frx"` exclusion
  that both `README.md` and `CLAUDE.md` currently require.
- `import-vba` from a normalized snapshot still restores every UserForm: same
  component count, forms present, form code unchanged.
- Python and Rust snapshots stay byte-identical to each other.
- A round-trip export → import → export leaves `.frx` unchanged.

### References

- [MS-OFORMS: Office Forms binary file formats](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/)
