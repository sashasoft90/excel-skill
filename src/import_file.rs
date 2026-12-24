//! Gives Excel a macro file in the form it can import: CRLF, in a Windows code page.
//!
//! With LF alone Excel does not recognize the header of a class or form and imports it as
//! an ordinary module; UTF-8 it reads as if it were Windows-1252. Snapshots from Linux,
//! Git checkouts and editors produce both, so the import must not depend on what the file
//! happens to have.

use std::fs;
use std::path::{Path, PathBuf};

use anyhow::{Context, Result, bail};
use encoding_rs::WINDOWS_1252;

use crate::snapshot_dir::create_work_folder;

/// A macro file that is safe to import: the original, or a temporary copy.
pub struct ImportFile {
    path: PathBuf,
    /// Deleted on drop, so also when the import fails.
    temporary: Option<PathBuf>,
}

impl ImportFile {
    pub fn prepare(source: &Path) -> Result<Self> {
        let contents =
            fs::read(source).with_context(|| format!("Failed to read {}", source.display()))?;
        let resources = source.with_extension("frx");
        if names_resources(source, &contents) && !resources.exists() {
            bail!("{} is missing, and the form needs it", resources.display());
        }

        refuse_utf16(&contents)?;
        let converted = with_crlf(&with_windows_encoding(&contents)?);
        if std::str::from_utf8(&contents).is_ok_and(|text| !text.is_ascii()) {
            eprintln!(
                "note: {} is UTF-8 and is imported as Windows-1252.",
                source.display()
            );
        }
        if converted == contents {
            return Ok(Self {
                path: source.to_path_buf(),
                temporary: None,
            });
        }

        let folder = create_work_folder(&std::env::temp_dir())
            .context("Cannot create a temporary folder for the import")?;
        // The names stay: a form names its .frx, and a module without a VB_Name attribute
        // is called after its file.
        let copy = Self {
            path: folder.join(source.file_name().context("macro file without a name")?),
            temporary: Some(folder),
        };
        fs::write(&copy.path, converted)
            .with_context(|| format!("Failed to write {}", copy.path.display()))?;
        if resources.exists() {
            fs::copy(&resources, copy.path.with_extension("frx"))
                .with_context(|| format!("Failed to copy {}", resources.display()))?;
        }
        Ok(copy)
    }

    pub fn path(&self) -> &Path {
        &self.path
    }
}

impl Drop for ImportFile {
    fn drop(&mut self) {
        if let Some(folder) = &self.temporary {
            let _ = fs::remove_dir_all(folder);
        }
    }
}

/// The code of a document module without the header `Export` wrote. Excel takes it as
/// Unicode text, so unlike a file it may hold characters Windows-1252 does not have.
pub fn read_code(source: &Path) -> Result<String> {
    let contents =
        fs::read(source).with_context(|| format!("Failed to read {}", source.display()))?;
    refuse_utf16(&contents)?;
    let contents = with_crlf(&contents);
    let text = match std::str::from_utf8(&contents) {
        Ok(text) => text.trim_start_matches('\u{FEFF}').to_string(),
        Err(_) => WINDOWS_1252.decode(&contents).0.into_owned(),
    };
    strip_header(&text)
}

fn strip_header(text: &str) -> Result<String> {
    let mut lines = text.lines().peekable();
    lines.next_if(|line| line.starts_with("VERSION "));
    if lines.next_if(|line| line.trim() == "BEGIN").is_some()
        && !lines.any(|line| line.trim() == "END")
    {
        // Everything would count as header, and the module would end up empty.
        bail!("its header has a BEGIN without an END");
    }
    let code: Vec<&str> = lines
        .filter(|line| !line.starts_with("Attribute VB_"))
        .collect();
    Ok(code.join("\n").trim().to_string())
}

/// Whether this is a form that refers to a `.frx`, as in `OleObjectBlob = "Form1.frx":0000`.
fn names_resources(source: &Path, contents: &[u8]) -> bool {
    source
        .extension()
        .is_some_and(|extension| extension.eq_ignore_ascii_case("frm"))
        && contents
            .windows(6)
            .any(|text| text.eq_ignore_ascii_case(b".frx\":"))
}

fn refuse_utf16(contents: &[u8]) -> Result<()> {
    if contents.contains(&0) {
        bail!(
            "the file is not text in UTF-8 or a Windows code page, but probably UTF-16. \
             Save it as UTF-8"
        );
    }
    Ok(())
}

/// Turns UTF-8 into Windows-1252 and drops a byte order mark. Text that is not UTF-8 is in
/// a Windows code page already and stays as it is.
fn with_windows_encoding(contents: &[u8]) -> Result<Vec<u8>> {
    let has_mark = contents.starts_with(b"\xEF\xBB\xBF");
    let text = match std::str::from_utf8(contents) {
        Ok(text) => text.trim_start_matches('\u{FEFF}'),
        Err(_) if has_mark => bail!("the file starts like UTF-8 but is not"),
        Err(_) => return Ok(contents.to_vec()),
    };
    let mut buffer = [0; 4];
    let foreign = text
        .chars()
        .find(|character| WINDOWS_1252.encode(character.encode_utf8(&mut buffer)).2);
    if let Some(character) = foreign {
        bail!(
            "the character '{character}' does not exist in Windows-1252, the code page UTF-8 \
             files are converted to. Replace it, or save the file in the code page of the workbook"
        );
    }
    Ok(WINDOWS_1252.encode(text).0.into_owned())
}

/// Ends every line with CRLF, whether it ended with LF, CRLF or CR. Works on bytes because
/// the text is in a Windows code page, none of which uses CR or LF inside a character.
fn with_crlf(text: &[u8]) -> Vec<u8> {
    let mut converted = Vec::with_capacity(text.len() + text.len() / 16);
    let mut previous = 0;
    for &byte in text {
        match byte {
            b'\n' if previous == b'\r' => {}
            b'\r' | b'\n' => converted.extend(b"\r\n"),
            _ => converted.push(byte),
        }
        previous = byte;
    }
    converted
}

#[cfg(test)]
mod tests {
    use super::{ImportFile, read_code, with_crlf, with_windows_encoding};
    use crate::snapshot_dir::create_work_folder;
    use std::fs;

    #[test]
    fn every_line_ends_with_crlf() {
        assert_eq!(with_crlf(b"a\nb\n"), b"a\r\nb\r\n");
        assert_eq!(with_crlf(b"a\r\nb\r\n"), b"a\r\nb\r\n");
        assert_eq!(with_crlf(b"a\r\nb\nc\rd"), b"a\r\nb\r\nc\r\nd");
        assert_eq!(with_crlf(b"\n\n\r\r\n\r"), b"\r\n\r\n\r\n\r\n\r\n");
        assert_eq!(with_crlf(b""), b"");
    }

    #[test]
    fn other_bytes_are_unchanged() {
        let all: Vec<u8> = (0..=255).filter(|byte| !b"\r\n".contains(byte)).collect();
        assert_eq!(with_crlf(&all), all);
    }

    #[test]
    fn utf8_becomes_windows_1252() {
        let converted = |text: &[u8]| with_windows_encoding(text).unwrap();
        assert_eq!(converted("' ä € “x”".as_bytes()), b"' \xE4 \x80 \x93x\x94");
        assert_eq!(converted("\u{FEFF}' ä".as_bytes()), b"' \xE4");
        assert_eq!(converted(b"' plain"), b"' plain");
        // Windows-1252 and Windows-1251, as Excel exports them.
        assert_eq!(converted(b"' \xE4 \x80"), b"' \xE4 \x80");
        assert_eq!(converted(b"' \xCB\xE8\xF1\xF2"), b"' \xCB\xE8\xF1\xF2");
    }

    #[test]
    fn a_character_without_a_place_is_an_error() {
        let error = with_windows_encoding("' ä Лист".as_bytes()).unwrap_err();
        assert!(error.to_string().contains("'Л'"), "{error}");
        assert!(with_windows_encoding(b"\xEF\xBB\xBF' \xE4").is_err());
    }

    #[test]
    fn the_code_of_a_document_module_is_read_from_any_text() {
        let folder = create_work_folder(&std::env::temp_dir()).unwrap();
        let file = folder.join("Sheet1.cls");
        let read = |contents: &[u8]| {
            fs::write(&file, contents).unwrap();
            read_code(&file)
        };
        let header =
            "VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1  'True\nEND\nAttribute VB_Name = \"S\"\n";
        let module = format!("{header}Option Explicit\nSub Test()\nEnd Sub\n");
        for line_end in ["\n", "\r\n", "\r"] {
            let text = module.replace('\n', line_end);
            let code = read(text.as_bytes()).unwrap();
            assert_eq!(code, "Option Explicit\nSub Test()\nEnd Sub", "{line_end:?}");
        }
        // An empty module is one that has only the header.
        assert_eq!(read(header.as_bytes()).unwrap(), "");
        assert!(read(b"VERSION 1.0 CLASS\nBEGIN\nx = 1\n").is_err());

        assert_eq!(read("' ä Лист →".as_bytes()).unwrap(), "' ä Лист →");
        assert_eq!(read("\u{FEFF}' ä".as_bytes()).unwrap(), "' ä");
        assert_eq!(read(b"' \xE4 \x80").unwrap(), "' ä €");
        let error = read(b"\xFF\xFEx\0\r\0\n\0").unwrap_err();
        assert!(error.to_string().contains("UTF-16"), "{error}");

        let module = folder.join("Module1.bas");
        fs::write(&module, b"\xFF\xFEx\0\r\0\n\0").unwrap();
        assert!(ImportFile::prepare(&module).is_err());
        fs::remove_dir_all(folder).unwrap();
    }

    #[test]
    fn a_form_without_its_resources_is_refused() {
        let folder = create_work_folder(&std::env::temp_dir()).unwrap();
        let form = folder.join("UserForm1.frm");
        fs::write(&form, "OleObjectBlob = \"UserForm1.frx\":0000\r\n").unwrap();
        let error = ImportFile::prepare(&form).err().unwrap();
        assert!(error.to_string().contains("UserForm1.frx is missing"));
        fs::write(folder.join("UserForm1.frx"), "x").unwrap();
        assert!(ImportFile::prepare(&form).is_ok());
        fs::remove_dir_all(folder).unwrap();
    }

    #[test]
    fn a_form_is_copied_with_its_resources_and_cleared_away() {
        let folder = create_work_folder(&std::env::temp_dir()).unwrap();
        let form = folder.join("UserForm1.frm");
        fs::write(&form, "VERSION 5.00\nBegin\n").unwrap();
        fs::write(folder.join("UserForm1.frx"), "a\nb").unwrap();

        let import = ImportFile::prepare(&form).unwrap();
        let copy = import.path().to_path_buf();
        assert_ne!(copy, form);
        assert_eq!(copy.file_name(), form.file_name());
        assert_eq!(fs::read(&copy).unwrap(), b"VERSION 5.00\r\nBegin\r\n");
        let resources = copy.with_extension("frx");
        assert_eq!(fs::read(resources).unwrap(), b"a\nb");
        drop(import);
        assert!(!copy.parent().unwrap().exists());
        // The snapshot is not touched.
        assert_eq!(fs::read(&form).unwrap(), b"VERSION 5.00\nBegin\n");

        fs::write(&form, "VERSION 5.00\r\n").unwrap();
        assert_eq!(ImportFile::prepare(&form).unwrap().path(), form);
        assert!(form.exists());
        fs::remove_dir_all(folder).unwrap();
    }
}
