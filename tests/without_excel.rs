//! Runs the real binary where there is no Excel, on workbooks the fixture does not cover.
//!
//! The workbooks are made here: `tests/fixture.xlsm` with single parts replaced. The VBA
//! projects contain only what the exporter reads, so Excel would not open them.
#![cfg(not(windows))]

use std::fs::{self, File};
use std::io::{Cursor, Read, Write};
use std::path::{Path, PathBuf};
use std::process::{Command, Output};

use base64::Engine;
use base64::engine::general_purpose::STANDARD;
use serde_json::Value;
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

const VBA_PART: &str = "xl/vbaProject.bin";
const QUERY_PART: &str = "customXml/item1.xml";
const NOT_LOCKED: u8 = 0xFF;
const LOCKED: u8 = 0;

struct Case {
    root: PathBuf,
    workbook: PathBuf,
    output: PathBuf,
}

impl Case {
    fn new(name: &str) -> Self {
        let root = PathBuf::from(env!("CARGO_TARGET_TMPDIR")).join(name);
        if root.exists() {
            fs::remove_dir_all(&root).unwrap();
        }
        fs::create_dir_all(&root).unwrap();
        Self {
            workbook: root.join("book.xlsm"),
            output: root.join("snapshot"),
            root,
        }
    }

    /// Copies the fixture; each change replaces a part, or removes it when `None`.
    fn with_parts(name: &str, changes: &[(&str, Option<Vec<u8>>)]) -> Self {
        let case = Self::new(name);
        let mut source = ZipArchive::new(File::open(fixture()).unwrap()).unwrap();
        let mut target = ZipWriter::new(File::create(&case.workbook).unwrap());
        for index in 0..source.len() {
            let mut part = source.by_index(index).unwrap();
            let mut contents = Vec::new();
            part.read_to_end(&mut contents).unwrap();
            match changes.iter().find(|(name, _)| *name == part.name()) {
                Some((_, None)) => continue,
                Some((_, Some(replacement))) => contents.clone_from(replacement),
                None => {}
            }
            target
                .start_file(part.name(), SimpleFileOptions::default())
                .unwrap();
            target.write_all(&contents).unwrap();
        }
        target.finish().unwrap();
        case
    }

    fn export(&self) -> Output {
        Command::new(env!("CARGO_BIN_EXE_excel-skill-cli"))
            .arg("export")
            .arg(&self.workbook)
            .arg("--output")
            .arg(&self.output)
            .output()
            .unwrap()
    }

    /// Exports, expects success and returns what was printed on stderr.
    fn export_ok(&self) -> String {
        let output = self.export();
        let stderr = String::from_utf8(output.stderr).unwrap();
        assert!(output.status.success(), "{stderr}");
        stderr
    }

    /// Exports over an earlier snapshot, expects a clean refusal that leaves it alone.
    fn export_refused(&self) -> String {
        fs::create_dir_all(&self.output).unwrap();
        let earlier = self.output.join("earlier.txt");
        fs::write(&earlier, "kept").unwrap();

        let output = self.export();
        let stderr = String::from_utf8(output.stderr).unwrap();
        assert_eq!(output.status.code(), Some(1), "{stderr}");
        assert!(stderr.starts_with("Error: "), "{stderr}");
        assert!(earlier.exists(), "the earlier snapshot was deleted");
        stderr
    }

    fn manifest(&self, key: &str) -> Vec<(String, String)> {
        let bytes = fs::read(self.output.join("workbook.json")).unwrap();
        let manifest: Value = serde_json::from_slice(&bytes).unwrap();
        let entries = manifest[key].as_array().unwrap();
        entries
            .iter()
            .map(|entry| {
                (
                    entry["name"].as_str().unwrap().to_string(),
                    entry["path"].as_str().unwrap().to_string(),
                )
            })
            .collect()
    }

    fn files(&self, directory: &str) -> Vec<String> {
        let mut names: Vec<String> = fs::read_dir(self.output.join(directory))
            .unwrap()
            .map(|entry| entry.unwrap().file_name().into_string().unwrap())
            .collect();
        names.sort();
        names
    }
}

fn fixture() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixture.xlsm")
}

struct TestModule<'a> {
    /// The key of its line in the PROJECT stream.
    kind: &'a str,
    name: &'a str,
    /// The name in the project's code page.
    name_bytes: &'a [u8],
    source: &'a [u8],
}

fn ascii_module<'a>(kind: &'a str, name: &'a str, source: &'a str) -> TestModule<'a> {
    TestModule {
        kind,
        name,
        name_bytes: name.as_bytes(),
        source: source.as_bytes(),
    }
}

fn vba_project(code_page: u16, visibility: u8, modules: &[TestModule]) -> Vec<u8> {
    let mut file = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
    let mut write = |path: &str, contents: &[u8]| {
        let mut stream = file.create_stream(path).unwrap();
        stream.write_all(contents).unwrap();
    };

    let mut project = b"ID=\"{00000000-0000-0000-0000-000000000000}\"\r\n".to_vec();
    let mut directory = Vec::new();
    let mut record = |id: u16, body: &[u8]| {
        directory.extend(id.to_le_bytes());
        directory.extend((body.len() as u32).to_le_bytes());
        directory.extend(body);
    };
    record(0x0003, &code_page.to_le_bytes());
    record(0x000F, &(modules.len() as u16).to_le_bytes());

    // Storages have to exist before their streams.
    let mut streams = Vec::new();
    for (index, module) in modules.iter().enumerate() {
        project.extend(module.kind.as_bytes());
        project.push(b'=');
        project.extend(module.name_bytes);
        if module.kind == "Document" {
            project.extend(b"/&H00000000");
        }
        project.extend(b"\r\n");

        let unicode: Vec<u8> = module
            .name
            .encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect();
        // Stream names differ from module names on purpose.
        let stream = format!("Stream{index}");
        let stream_unicode: Vec<u8> = stream.encode_utf16().flat_map(u16::to_le_bytes).collect();
        record(0x0019, module.name_bytes);
        record(0x0047, &unicode);
        record(0x001A, stream.as_bytes());
        record(0x0032, &stream_unicode);
        record(0x0031, &3u32.to_le_bytes());
        record(
            if module.kind == "Module" {
                0x0021
            } else {
                0x0022
            },
            &[],
        );
        record(0x002B, &[]);

        // Three bytes stand in for the compiled code before the source.
        let mut contents = vec![0xAA; 3];
        contents.extend(compress(module.source));
        streams.push((format!("/VBA/{stream}"), contents));
    }
    record(0x0010, &[]);
    project.extend(format!("GC=\"{}\"\r\n\r\n[Workspace]\r\n", obfuscate(visibility)).bytes());

    write("/PROJECT", &project);
    drop(write);
    file.create_storage("/VBA").unwrap();
    streams.push(("/VBA/dir".to_string(), compress(&directory)));
    for (path, contents) in streams {
        file.create_stream(path)
            .unwrap()
            .write_all(&contents)
            .unwrap();
    }
    file.flush().unwrap();
    file.into_inner().into_inner()
}

/// A valid CompressedContainer that uses literals only.
fn compress(data: &[u8]) -> Vec<u8> {
    let mut container = vec![1];
    for chunk in data.chunks(2048) {
        let mut tokens = Vec::new();
        for literals in chunk.chunks(8) {
            tokens.push(0);
            tokens.extend(literals);
        }
        container.extend((0xB000 | (tokens.len() as u16 - 1)).to_le_bytes());
        container.extend(tokens);
    }
    container
}

/// MS-OVBA data encryption of one byte, with seed 0.
fn obfuscate(value: u8) -> String {
    let mut encrypted = vec![0u8, 2, 0];
    let mut previous = 0u8;
    for plain in [1, 0, 0, 0, value] {
        let mask = encrypted[encrypted.len() - 2].wrapping_add(previous);
        encrypted.push(plain ^ mask);
        previous = plain;
    }
    encrypted.iter().map(|byte| format!("{byte:02X}")).collect()
}

fn data_mashup(section: &str) -> Vec<u8> {
    let mut package = ZipWriter::new(Cursor::new(Vec::new()));
    package
        .start_file("Formulas/Section1.m", SimpleFileOptions::default())
        .unwrap();
    package.write_all(section.as_bytes()).unwrap();
    let package = package.finish().unwrap().into_inner();

    let mut data = vec![0; 4];
    data.extend((package.len() as u32).to_le_bytes());
    data.extend(package);
    format!(
        "<DataMashup xmlns=\"http://schemas.microsoft.com/DataMashup\">{}</DataMashup>",
        STANDARD.encode(data)
    )
    .into_bytes()
}

#[test]
fn a_form_is_reported_and_kept_out_of_the_manifest() {
    let project = vba_project(
        1252,
        NOT_LOCKED,
        &[
            ascii_module(
                "Module",
                "Module1",
                "Attribute VB_Name = \"Module1\"\r\nSub A()\r\nEnd Sub\r\n",
            ),
            ascii_module(
                "BaseClass",
                "UserForm1",
                "Attribute VB_Name = \"UserForm1\"\r\n",
            ),
        ],
    );
    let case = Case::with_parts("form", &[(VBA_PART, Some(project))]);
    let stderr = case.export_ok();

    assert!(
        stderr.contains("UserForms are not in this snapshot: UserForm1"),
        "{stderr}"
    );
    assert_eq!(case.files("macros"), ["Module1.bas"]);
    assert_eq!(
        case.manifest("vba_components"),
        [("Module1".to_string(), "macros/Module1.bas".to_string())]
    );
    assert_eq!(
        fs::read_to_string(case.output.join("macros/Module1.bas")).unwrap(),
        "Attribute VB_Name = \"Module1\"\nSub A()\nEnd Sub\n"
    );
}

#[test]
fn a_locked_project_is_refused() {
    let project = vba_project(1252, LOCKED, &[ascii_module("Module", "Secret", "x\r\n")]);
    let case = Case::with_parts("locked", &[(VBA_PART, Some(project))]);
    let stderr = case.export_refused();
    assert!(stderr.contains("protected with a password"), "{stderr}");
}

#[test]
fn a_damaged_project_is_refused() {
    let case = Case::with_parts("damaged", &[(VBA_PART, Some(b"not a project".to_vec()))]);
    assert!(
        case.export_refused()
            .contains("Cannot read the VBA project")
    );

    let case = Case::with_parts("missing", &[(VBA_PART, None)]);
    assert!(case.export_refused().contains("which is missing"));
}

#[test]
fn a_damaged_query_part_is_refused() {
    let part = b"<DataMashup>AAAA</DataMashup>".to_vec();
    let case = Case::with_parts("damaged-query", &[(QUERY_PART, Some(part))]);
    assert!(
        case.export_refused()
            .contains("Cannot read the Power Query data")
    );
}

#[test]
fn an_encrypted_workbook_is_refused() {
    let case = Case::new("encrypted");
    let container = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
    fs::write(&case.workbook, container.into_inner().into_inner()).unwrap();
    assert!(case.export_refused().contains("encrypted with a password"));
}

#[test]
fn cyrillic_text_keeps_its_code_page() {
    // Windows-1251: a module and a document module called with Cyrillic letters.
    let project = vba_project(
        1251,
        NOT_LOCKED,
        &[
            TestModule {
                kind: "Document",
                name: "Лист1",
                name_bytes: b"\xCB\xE8\xF1\xF21",
                source: b"Attribute VB_Name = \"\xCB\xE8\xF1\xF21\"\r\n' \xFF\r\n",
            },
            TestModule {
                kind: "Module",
                name: "Модуль1",
                name_bytes: b"\xCC\xEE\xE4\xF3\xEB\xFC1",
                source: b"' \xE4\xE0\r\n",
            },
        ],
    );
    let case = Case::with_parts("cyrillic", &[(VBA_PART, Some(project))]);
    let stderr = case.export_ok();

    assert!(stderr.contains("code page 1251: Лист1."), "{stderr}");
    assert_eq!(case.files("macros"), ["Лист1.cls", "Модуль1.bas"]);
    assert_eq!(
        fs::read(case.output.join("macros/Модуль1.bas")).unwrap(),
        b"' \xE4\xE0\n"
    );
}

#[test]
fn several_queries_are_all_exported() {
    let section = "section Section1;\r\n\r\nshared First = 1;\r\n\r\n\
        shared #\"Zweite Abfrage: \"\"ü\"\"\" = let\r\n    a = \"x;y\"\r\nin\r\n    a;\r\n\r\n\
        shared #\"first\" = 3;";
    let case = Case::with_parts("queries", &[(QUERY_PART, Some(data_mashup(section)))]);
    case.export_ok();

    let expected = [
        ("First", "power_query/First.pq"),
        (
            "Zweite Abfrage: \"ü\"",
            "power_query/Zweite Abfrage_ _ü_.pq",
        ),
        ("first", "power_query/first_2.pq"),
    ]
    .map(|(name, path)| (name.to_string(), path.to_string()));
    assert_eq!(case.manifest("power_queries"), expected);
    assert_eq!(
        fs::read_to_string(case.output.join(&expected[1].1)).unwrap(),
        "let\n    a = \"x;y\"\nin\n    a\n"
    );
}

#[test]
fn a_workbook_without_macros_or_queries_exports() {
    let rels = "xl/_rels/workbook.xml.rels";
    let mut original = String::new();
    ZipArchive::new(File::open(fixture()).unwrap())
        .unwrap()
        .by_name(rels)
        .unwrap()
        .read_to_string(&mut original)
        .unwrap();
    // Dropping the relationship is what makes the project absent rather than missing.
    let without_vba = original.replace("relationships/vbaProject", "relationships/none");
    assert_ne!(original, without_vba);

    let case = Case::with_parts(
        "plain",
        &[
            (VBA_PART, None),
            (QUERY_PART, None),
            (rels, Some(without_vba.into_bytes())),
        ],
    );
    assert_eq!(case.export_ok(), "");
    assert_eq!(case.files("macros"), [""; 0]);
    assert_eq!(case.files("power_query"), [""; 0]);
    assert_eq!(case.manifest("vba_components"), []);
}

#[test]
fn import_is_refused_and_changes_nothing() {
    let case = Case::with_parts("import", &[]);
    case.export_ok();
    let before = fs::read(&case.workbook).unwrap();

    let output = Command::new(env!("CARGO_BIN_EXE_excel-skill-cli"))
        .arg("import-vba")
        .arg(&case.workbook)
        .arg("--input")
        .arg(&case.output)
        .output()
        .unwrap();
    let stderr = String::from_utf8(output.stderr).unwrap();
    assert_eq!(output.status.code(), Some(1));
    assert!(stderr.contains("works only on Windows"), "{stderr}");
    assert_eq!(fs::read(&case.workbook).unwrap(), before);
    assert_eq!(fs::read_dir(&case.root).unwrap().count(), 2);
}
