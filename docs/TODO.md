# TODO

Deferred work, with the findings that motivated it. Nothing here blocks a release.

---

## Confirm the normalized `.frx` with Excel, then give the fixture a UserForm

**Filed:** 2026-12-25 · **Priority:** medium · **Effort:** small, on Windows with Excel

`src/frx.rs` makes the `.frx` of an unchanged form the same on every export. It was written
and checked without Excel. Left to do on Windows:

- Export one workbook with forms twice: all `.frx` are equal.
- `import-vba` from such a snapshot: every form is there and opens in the designer.
- Export, import, export: `.frx` unchanged.
- Then `tests/fixture.xlsm` can get a UserForm, and the golden test covers forms too. On
  Linux it has to leave out what only Excel can write.

### What is known about the format

- A `.frx` is a header of 24 bytes (`4c 42`, …) and then **an OLE compound file**. An
  earlier version of this note said it was none, because the header hides the signature.
- The time of the export, once found at offset `0x484`, is not a fixed field: it is the
  modification time of the root entry in the directory. Storages inside, one for each frame
  or page, have times too.
- Strings are padded to 4 bytes, short values are aligned to their own size, and Excel fills
  neither. Free sectors, free mini sectors and the ends of the last ones hold old memory as
  well.
- An earlier experiment with Excel showed that a `.frx` with time and padding set to zero is
  imported without loss. Clearing the free sectors has not been tried with Excel; MS-CFB
  leaves their content undefined.
- 130 public `.frx` files and the 410 forms in 250 public macro workbooks parse to the last byte.
  Of 63 pairs of neighbouring versions in their Git histories 17 became equal. Most of the
  rest are real changes; one library control (MSComctl, data starting with `21 43 34 12`)
  keeps writing different bytes. Its format is not documented, so it is left alone.
- Dropping the `.frx` does not work: Excel then refuses to import the form.

References: [MS-OFORMS](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/),
[MS-CFB](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/)
