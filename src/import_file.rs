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
        let converted = with_crlf(&with_windows_encoding(&contents)?);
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
        let resources = source.with_extension("frx");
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

/// Turns UTF-8 into Windows-1252 and drops a byte order mark. Text that is not UTF-8 is in
/// a Windows code page already and stays as it is, the rule `import-vba` has for the code
/// of document modules too.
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
    use super::{ImportFile, with_crlf, with_windows_encoding};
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
