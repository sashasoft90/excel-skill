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

    /// Copies the fixture; each change replaces or adds a part, or removes it when `None`.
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
        for (name, contents) in changes {
            if let Some(contents) = contents
                && source.by_name(name).is_err()
            {
                let options = SimpleFileOptions::default();
                target.start_file(*name, options).unwrap();
                target.write_all(contents).unwrap();
            }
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
        fs::write(self.output.join("workbook.json"), "{}").unwrap();

        let output = self.export();
        let stderr = String::from_utf8(output.stderr).unwrap();
        assert_eq!(output.status.code(), Some(1), "{stderr}");
        assert!(stderr.starts_with("Error: "), "{stderr}");
        assert!(earlier.exists(), "the earlier snapshot was deleted");
        let beside = fs::read_dir(&self.root).unwrap().count();
        assert_eq!(beside, 2, "something was left beside the snapshot");
        stderr
    }

    fn json(&self, file: &str) -> Value {
        serde_json::from_slice(&fs::read(self.output.join(file)).unwrap()).unwrap()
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
        let stream = match module.name {
            "Shared" => "Stream0".to_string(),
            _ => format!("Stream{index}"),
        };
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
    // A stream that two modules name is written once.
    streams.dedup_by(|second, first| second.0 == first.0);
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
                "Attribute VB_Name = \"UserForm1\"\r\nSub Go()\r\nEnd Sub\r\n",
            ),
        ],
    );
    let case = Case::with_parts("form", &[(VBA_PART, Some(project))]);
    let stderr = case.export_ok();

    assert!(
        stderr.contains("UserForms are not in this snapshot: UserForm1"),
        "{stderr}"
    );
    // Nothing of the form is where import-vba looks for modules.
    assert_eq!(case.files("macros"), ["Module1.bas"]);
    assert_eq!(case.files("forms"), ["UserForm1.vba"]);
    assert_eq!(
        fs::read_to_string(case.output.join("forms/UserForm1.vba")).unwrap(),
        "Sub Go()\nEnd Sub\n"
    );
    assert_eq!(
        case.json("vba_project.json")["forms"],
        serde_json::json!([{"name": "UserForm1", "code": "forms/UserForm1.vba"}])
    );
    assert_eq!(
        case.manifest("vba_components"),
        [("Module1".to_string(), "macros/Module1.bas".to_string())]
    );
    assert_eq!(
        fs::read_to_string(case.output.join("macros/Module1.bas")).unwrap(),
        "Attribute VB_Name = \"Module1\"\nSub A()\nEnd Sub\n"
    );
}

/// The first sheet of the fixture with more in it, and what that refers to.
fn sheet_with(
    before_cells: &str,
    after_cells: &str,
    relationships: &str,
) -> [(&'static str, Option<Vec<u8>>); 2] {
    let sheet = part("xl/worksheets/sheet1.xml")
        .replace("<sheetData>", &format!("{before_cells}<sheetData>"))
        .replace("</sheetData>", &format!("</sheetData>{after_cells}"));
    let rels = part("xl/worksheets/_rels/sheet1.xml.rels").replace(
        "</Relationships>",
        &format!("{relationships}</Relationships>"),
    );
    [
        ("xl/worksheets/sheet1.xml", Some(sheet.into_bytes())),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            Some(rels.into_bytes()),
        ),
    ]
}

/// As current Excel writes them: in the drawing without a macro, which is in the sheet.
#[test]
fn controls_show_their_macro_once() {
    let controls = r#"<drawing r:id="d"/><mc:AlternateContent><mc:Choice Requires="x14"><controls>
        <mc:AlternateContent><mc:Choice Requires="x14"><control shapeId="1025" r:id="c1" name="Button 1">
          <controlPr macro="[0]!Refresh" altText="starts it"/></control></mc:Choice>
          <mc:Fallback><control shapeId="1025" r:id="c1" name="Button 1"/></mc:Fallback></mc:AlternateContent>
        <control shapeId="1026" r:id="c2" name="Drop Down 2"/>
        <control shapeId="1027" r:id="c3" name="CommandButton1"/>
        </controls></mc:Choice></mc:AlternateContent>"#;
    let relationships = r#"<Relationship Id="d" Type="x/drawing" Target="../drawings/drawing1.xml"/>
        <Relationship Id="c1" Type="x/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/>
        <Relationship Id="c2" Type="x/ctrlProp" Target="/xl/ctrlProps/ctrlProp2.xml"/>
        <Relationship Id="c3" Type="x/control" Target="../activeX/activeX1.xml"/>"#;
    let drawing = r#"<wsDr><mc:AlternateContent><mc:Choice Requires="a14"><twoCellAnchor>
        <from><col>1</col><row>1</row></from><to><col>3</col><row>4</row></to>
        <sp macro="" textlink=""><nvSpPr><cNvPr id="1025" name="Button 1" hidden="1"/></nvSpPr>
        <spPr><prstGeom prst="rect"/></spPr><txBody><p><r><t>Go </t></r><r><t>on</t></r></p></txBody></sp>
        </twoCellAnchor></mc:Choice><mc:Fallback/></mc:AlternateContent>
        <oneCellAnchor><from><col>0</col><row>0</row></from><grpSp><nvGrpSpPr><cNvPr id="5" name="Group"/></nvGrpSpPr>
        <pic macro="[0]!Logo"><nvPicPr><cNvPr id="6" name="Logo"><hlinkClick r:id="l"/></cNvPr></nvPicPr>
        <blipFill><blip r:embed="i"/></blipFill></pic></grpSp></oneCellAnchor></wsDr>"#;
    let drawing_rels = r#"<Relationships><Relationship Id="i" Type="x/image" Target="../media/image1.png"/>
        <Relationship Id="l" Type="x/hyperlink" Target="https://u:Zq7-Hafen!@host/" TargetMode="External"/></Relationships>"#;
    let [sheet, rels] = sheet_with("", controls, relationships);
    let new = |name, text: &str| (name, Some(text.as_bytes().to_vec()));
    let case = Case::with_parts(
        "controls",
        &[
            sheet,
            rels,
            new("xl/drawings/drawing1.xml", drawing),
            new("xl/drawings/_rels/drawing1.xml.rels", drawing_rels),
            new("xl/media/image1.png", "123456789"),
            new(
                "xl/ctrlProps/ctrlProp1.xml",
                r#"<formControlPr objectType="Button" lockText="1"/>"#,
            ),
            new(
                "xl/ctrlProps/ctrlProp2.xml",
                r#"<formControlPr objectType="Drop" fmlaLink="$E$1" fmlaRange="$F$1:$F$9" val="2"/>"#,
            ),
            new(
                "xl/activeX/activeX1.xml",
                r#"<ax:ocx ax:classid="{D7053240-CE69-11CD-A777-00DD01143C57}"/>"#,
            ),
        ],
    );
    let stderr = case.export_ok();
    assert!(stderr.contains("on the sheet 'Table'"), "{stderr}");
    assert_eq!(
        case.json("worksheets/Table/shapes.json"),
        serde_json::json!([
            {"name": "Button 1", "type": "button", "cells": "B2:D5", "text": "Go on",
             "macro": "Refresh", "alternative_text": "starts it"},
            {"name": "Group", "type": "group", "cells": "A1", "shapes": [
                {"name": "Logo", "type": "picture", "macro": "Logo",
                 "link": "https://u:<saved, not shown>@host/", "image_crc32": "cbf43926"}]},
            {"name": "Drop Down 2", "type": "drop-down", "linked_cell": "$E$1", "items_from": "$F$1:$F$9"},
            {"name": "CommandButton1", "type": "ActiveX button"}
        ])
    );
}

#[test]
fn a_thread_of_comments_replaces_its_note() {
    let relationships = r#"<Relationship Id="c" Type="x/comments" Target="../comments1.xml"/>
        <Relationship Id="t" Type="x/threadedComment" Target="../threadedComments/threadedComment1.xml"/>"#;
    let [sheet, rels] = sheet_with("", "", relationships);
    let book_rels = part("xl/_rels/workbook.xml.rels").replace(
        "</Relationships>",
        r#"<Relationship Id="p" Type="x/person" Target="persons/person.xml"/></Relationships>"#,
    );
    let new = |name, text: &str| (name, Some(text.as_bytes().to_vec()));
    let case = Case::with_parts(
        "thread",
        &[
            sheet,
            rels,
            new("xl/_rels/workbook.xml.rels", &book_rels),
            new(
                "xl/persons/person.xml",
                r#"<personList><person displayName="Ada" id="{1}" userId="secret-id"/></personList>"#,
            ),
            new(
                "xl/comments1.xml",
                r#"<comments><authors><author>Bo</author></authors><commentList>
                <comment ref="C9" authorId="0"><text><r><t>Bo:</t></r><r><t>
note</t></r></text></comment>
                <comment ref="B2" authorId="0"><text><t>[Threaded comment]</t></text></comment></commentList></comments>"#,
            ),
            new(
                "xl/threadedComments/threadedComment1.xml",
                r#"<ThreadedComments>
                <threadedComment ref="B2" dT="2026-01-01T00:00:00" personId="{1}" id="{a}" done="1"><text>Why?</text></threadedComment>
                <threadedComment ref="B2" personId="{1}" id="{b}" parentId="{a}"><text>So.</text></threadedComment></ThreadedComments>"#,
            ),
        ],
    );
    assert_eq!(case.export_ok(), "");
    assert_eq!(
        case.json("worksheets/Table/comments.json"),
        serde_json::json!([
            {"cell": "B2", "resolved": true, "thread": [
                {"author": "Ada", "text": "Why?"}, {"author": "Ada", "text": "So."}]},
            {"cell": "C9", "author": "Bo", "text": "Bo:\nnote"}
        ])
    );
}

/// Made up, and unlike anything else in the output.
const PASSWORD: &str = "Zq7-Hafen!";

fn assert_nowhere(folder: &Path, secret: &str) {
    for entry in fs::read_dir(folder).unwrap() {
        let path = entry.unwrap().path();
        if path.is_dir() {
            assert_nowhere(&path, secret);
            continue;
        }
        let contents = fs::read(&path).unwrap();
        let text = String::from_utf8_lossy(&contents);
        assert!(
            !text.contains(secret),
            "{} holds the secret",
            path.display()
        );
    }
}

#[test]
fn an_error_in_a_damaged_part_does_not_quote_it() {
    let connections = r#"<connections><connection id="1" name="a"><dbPr connection="Password=ab&Zq7Hafen;Server=x"/></connection></connections>"#;
    let case = Case::with_parts(
        "damaged-connections",
        &[("xl/connections.xml", Some(connections.into()))],
    );
    let stderr = case.export_refused();
    assert!(stderr.contains("xl/connections.xml is damaged"), "{stderr}");
    assert!(!stderr.contains("Zq7"), "{stderr}");
}

#[test]
fn a_pivot_table_names_the_workbook_it_reads() {
    let relationships =
        r#"<Relationship Id="p" Type="x/pivotTable" Target="../pivotTables/pivotTable9.xml"/>"#;
    let [sheet, rels] = sheet_with("", "", relationships);
    let new = |name, text: &str| (name, Some(text.as_bytes().to_vec()));
    let case = Case::with_parts(
        "pivot-source",
        &[
            sheet,
            rels,
            new(
                "xl/pivotTables/pivotTable9.xml",
                r#"<pivotTableDefinition name="P"><location ref="F1:G2"/></pivotTableDefinition>"#,
            ),
            new(
                "xl/pivotTables/_rels/pivotTable9.xml.rels",
                r#"<Relationships><Relationship Id="r" Type="x/pivotCacheDefinition" Target="/xl/pivotCache/pivotCacheDefinition9.xml"/></Relationships>"#,
            ),
            new(
                "xl/pivotCache/pivotCacheDefinition9.xml",
                r#"<pivotCacheDefinition><cacheSource type="worksheet"><worksheetSource ref="A1:B9" sheet="Data" r:id="w"/></cacheSource></pivotCacheDefinition>"#,
            ),
            new(
                "xl/pivotCache/_rels/pivotCacheDefinition9.xml.rels",
                r#"<Relationships><Relationship Id="w" Type="x/externalLinkPath" Target="Prices.xlsx" TargetMode="External"/></Relationships>"#,
            ),
        ],
    );
    case.export_ok();
    assert_eq!(
        case.json("worksheets/Table/pivot_tables.json")[0]["source"],
        serde_json::json!({"type": "worksheet", "sheet": "Data", "range": "A1:B9", "workbook": "Prices.xlsx"})
    );
}

#[test]
fn a_saved_password_is_reported_but_never_shown() {
    let connections = format!(
        r#"<connections>
        <connection id="1" name="Sales" type="1" savePassword="1" refreshOnLoad="1" interval="30">
          <dbPr connection="DRIVER={{SQL Server}};SERVER=db1;UID=u;PWD={PASSWORD}" command="SELECT 1"/></connection>
        <connection id="2" name="Web" type="4">
          <webPr url="https://user:{PASSWORD}@host/a?token={PASSWORD}" post="password={PASSWORD}"/></connection>
        <connection id="3" name="Feed" type="100"><extLst><ext><x15:connection id="">
          <x15:dataFeedPr connection="Data Source=https://host/f;Password=&quot;{PASSWORD}&quot;"/>
          </x15:connection></ext></extLst></connection>
        <connection id="4" name="Query" type="5"><dbPr connection="Provider=a;Data Source=b"
          command="EXEC p @password='{PASSWORD}'"/>
          <parameters><parameter name="Token" parameterType="value" string="{PASSWORD}"/></parameters></connection>
        <connection id="5" name="Harmless" type="5"><dbPr connection="Provider=a;Data Source=b" command="T" commandType="3"/></connection>
        </connections>"#
    );
    let case = Case::with_parts(
        "password",
        &[("xl/connections.xml", Some(connections.into_bytes()))],
    );
    let output = case.export();
    assert!(output.status.success());
    for stream in [&output.stdout, &output.stderr] {
        assert!(!String::from_utf8_lossy(stream).contains(PASSWORD));
    }
    let stderr = String::from_utf8(output.stderr).unwrap();
    assert!(
        stderr.contains("in these connections: Sales, Web, Feed, Query."),
        "{stderr}"
    );
    assert_nowhere(&case.root.join("snapshot"), PASSWORD);

    let shown = case.json("connections.json");
    assert_eq!(
        shown["connections"][0],
        serde_json::json!({
            "name": "Sales",
            "type": "ODBC",
            "connection": ["DRIVER=SQL Server", "SERVER=db1", "UID=u", "PWD=<saved, not shown>"],
            "command": ["SELECT 1"],
            "save_password": true,
            "refresh_on_open": true,
            "refresh_every_minutes": 30
        })
    );
    assert_eq!(shown["connections"][4]["command_type"], "table");
}

fn part(name: &str) -> String {
    let mut contents = String::new();
    ZipArchive::new(File::open(fixture()).unwrap())
        .unwrap()
        .by_name(name)
        .unwrap()
        .read_to_string(&mut contents)
        .unwrap();
    contents
}

#[test]
fn an_output_that_contains_the_workbook_is_refused() {
    let mut case = Case::with_parts("inside", &[]);
    let before = fs::read(&case.workbook).unwrap();
    for output in [
        case.root.clone(),
        case.workbook.clone(),
        case.root.join("x/.."),
    ] {
        fs::create_dir_all(case.root.join("x")).unwrap();
        case.output = output;
        let refused = case.export();
        assert_eq!(refused.status.code(), Some(1));
        let stderr = String::from_utf8(refused.stderr).unwrap();
        assert!(stderr.contains("the workbook is in it"), "{stderr}");
        assert_eq!(fs::read(&case.workbook).unwrap(), before);
    }
}

#[test]
fn a_folder_that_is_no_snapshot_is_not_replaced() {
    let case = Case::with_parts("foreign", &[]);
    fs::create_dir_all(&case.output).unwrap();
    let notes = case.output.join("notes.txt");
    fs::write(&notes, "mine").unwrap();
    let refused = case.export();
    assert_eq!(refused.status.code(), Some(1));
    assert!(
        String::from_utf8(refused.stderr)
            .unwrap()
            .contains("is not an earlier snapshot")
    );
    assert_eq!(fs::read_to_string(notes).unwrap(), "mine");
}

#[test]
fn a_damaged_workbook_keeps_the_earlier_snapshot() {
    let cut = |name: &str| {
        let contents = part(name).into_bytes();
        Some(contents[..contents.len() / 2].to_vec())
    };
    for (index, change) in [
        ("xl/worksheets/sheet1.xml", cut("xl/worksheets/sheet1.xml")),
        ("xl/worksheets/sheet1.xml", None),
        ("xl/tables/table1.xml", cut("xl/tables/table1.xml")),
        ("xl/workbook.xml", cut("xl/workbook.xml")),
        ("xl/workbook.xml", None),
        ("xl/sharedStrings.xml", None),
        ("xl/styles.xml", None),
        ("xl/_rels/workbook.xml.rels", None),
    ]
    .into_iter()
    .enumerate()
    {
        let stderr = Case::with_parts(&format!("damaged-{index}"), &[change]).export_refused();
        assert!(
            stderr.contains("book.xlsm") || stderr.contains("xl/"),
            "{stderr}"
        );
        assert!(!stderr.contains("panicked"), "{stderr}");
    }
}

#[test]
fn a_snapshot_with_forms_from_windows_is_not_replaced() {
    let modules = [ascii_module("BaseClass", "UserForm1", "x\r\n")];
    let project = vba_project(1252, NOT_LOCKED, &modules);
    let case = Case::with_parts("windows-forms", &[(VBA_PART, Some(project))]);
    fs::create_dir_all(case.output.join("macros")).unwrap();
    fs::write(case.output.join("macros/UserForm1.frm"), "form").unwrap();
    let stderr = case.export_refused();
    assert!(
        stderr.contains("holds UserForms exported on Windows"),
        "{stderr}"
    );
    assert_eq!(case.files("macros"), ["UserForm1.frm"]);
}

#[test]
fn a_file_name_too_long_for_the_system_is_named_in_the_error() {
    let long = "Ж".repeat(130);
    let table = part("xl/tables/table1.xml").replace("ColFormel", &long);
    let case = Case::with_parts(
        "long",
        &[("xl/tables/table1.xml", Some(table.into_bytes()))],
    );
    assert!(case.export_refused().contains(&format!("column '{long}'")));

    let queries = data_mashup(&format!("section S; shared {long} = 1;"));
    let case = Case::with_parts("long-query", &[(QUERY_PART, Some(queries))]);
    assert!(case.export_refused().contains(&format!("query '{long}'")));
}

#[test]
fn text_that_import_would_misread_is_reported() {
    let module = |source| TestModule {
        kind: "Document",
        name: "Sheet1",
        name_bytes: b"Sheet1",
        source,
    };
    for (index, (source, reported)) in [(&b"' \xE4\r\n"[..], false), (b"' \xC3\xA4\r\n", true)]
        .into_iter()
        .enumerate()
    {
        let project = vba_project(1252, NOT_LOCKED, &[module(source)]);
        let case = Case::with_parts(&format!("misread-{index}"), &[(VBA_PART, Some(project))]);
        assert_eq!(case.export_ok().contains("garble"), reported);
    }
}

#[test]
fn a_token_in_a_query_is_reported() {
    let section = r#"section Section1; shared A = [Token = "abc1"]; shared B = [Token = A];"#;
    let case = Case::with_parts("token", &[(QUERY_PART, Some(data_mashup(section)))]);
    let stderr = case.export_ok();
    assert!(stderr.contains("into these queries: A.") && !stderr.contains("abc1"));
}

#[test]
fn comments_between_queries_are_reported() {
    let section = "section Section1; shared A = 1 /* kept */;";
    let case = Case::with_parts("comments", &[(QUERY_PART, Some(data_mashup(section)))]);
    assert_eq!(case.export_ok(), "");
    for section in [
        "// note\r\nsection Section1; shared A = 1 /* kept */;",
        "section Section1; shared A = 1 /* kept */; // note\r\nshared B = 2;",
        "section Section1; shared A = 1 /* kept */; [ X = 1 /* note */ ] shared B = 2;",
        "section Section1; shared A = 1 /* kept */; // note",
    ] {
        let case = Case::with_parts("comments", &[(QUERY_PART, Some(data_mashup(section)))]);
        assert!(case.export_ok().contains("comments outside"), "{section}");
    }
    assert_eq!(
        fs::read_to_string(case.output.join("power_query/A.pq")).unwrap(),
        "1 /* kept */\n"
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

    let modules = [
        ascii_module("Module", "Module1", "x\r\n"),
        ascii_module("Module", "Shared", "x\r\n"),
    ];
    let project = vba_project(1252, NOT_LOCKED, &modules);
    let case = Case::with_parts("shared", &[(VBA_PART, Some(project))]);
    assert!(case.export_refused().contains("shares its stream"));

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
    let original = part(rels);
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
