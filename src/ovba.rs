//! Reads VBA source out of `vbaProject.bin` without Excel, per MS-OVBA. On Windows Excel
//! exports the modules, and only the references and the code of forms come from here.
//!
//! The part is a compound file. Its `VBA/dir` stream lists the modules, each module has
//! a stream whose tail is the compressed source, and the `PROJECT` stream is a text file
//! saying what kind each module is and whether the project is locked.
//!
//! The input may be damaged or hostile, so every read is bounds-checked and a surprise
//! is an error, never a panic or a silently shorter result.

use std::collections::HashSet;
use std::io::{Cursor, Read};

use anyhow::{Context, Result, bail, ensure};
use cfb::CompoundFile;
use encoding_rs::Encoding;

use crate::components::{CLASS_MODULE, DOCUMENT_MODULE, FORM, STANDARD_MODULE};

/// Attributes Excel keeps in the file but leaves out of `VBComponent.Export`.
const NOT_EXPORTED: [&[u8]; 3] = [
    b"Attribute VB_Base ",
    b"Attribute VB_TemplateDerived ",
    b"Attribute VB_Customizable ",
];
/// What `VBComponent.Export` puts in front of every class and document module.
const CLASS_HEADER: &[u8] = b"VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1  'True\nEND\n";

const CHUNK_SIZE: usize = 4096;
/// For all modules of a project together, and far above any real one.
const SOURCE_LIMIT: usize = 256 << 20;

pub struct Project {
    pub code_page: u16,
    /// In project order, which is the order of Excel's `VBComponents`.
    pub modules: Vec<Module>,
    /// These, like all bytes here, are in the project's code page; see [`Project::text`].
    pub name: Vec<u8>,
    pub description: Vec<u8>,
    /// Constants for conditional compilation, `A = 1 : B = 2`.
    pub constants: Vec<u8>,
    pub references: Vec<Reference>,
}

/// A library or project from Tools > References.
#[derive(Default)]
pub struct Reference {
    pub name: Vec<u8>,
    /// The LibidReference or ProjectReference of MS-OVBA 2.1.1.8 and 2.1.1.12.
    pub library: Vec<u8>,
}

impl Project {
    /// For reading only: what the code page does not know becomes a replacement character.
    pub fn text(&self, bytes: &[u8]) -> String {
        let encoding = encoding_for(self.code_page).unwrap_or(encoding_rs::WINDOWS_1252);
        encoding.decode_without_bom_handling(bytes).0.into_owned()
    }
}

pub struct Module {
    pub name: String,
    /// The `vbext_ComponentType` Excel reports for this component.
    pub component_type: i32,
    /// The source as stored: CRLF, in the project's code page, attributes included.
    source: Vec<u8>,
    /// Of a form the text that a `.frm` starts with, otherwise empty.
    pub designer: Vec<u8>,
}

impl Module {
    pub fn source(&self) -> &[u8] {
        &self.source
    }

    /// The bytes `VBComponent.Export` writes for a module or class, with LF newlines.
    ///
    /// The text stays in the project's code page, because that is what Excel writes and
    /// what it expects back on import. Not meaningful for a form.
    #[cfg_attr(windows, allow(dead_code))]
    pub fn exported_source(&self) -> Vec<u8> {
        let mut exported = Vec::with_capacity(self.source.len() + CLASS_HEADER.len());
        if self.component_type != STANDARD_MODULE {
            exported.extend_from_slice(CLASS_HEADER);
        }

        let mut in_header = true;
        for line in self.source.split_inclusive(|byte| *byte == b'\n') {
            in_header = in_header && line.starts_with(b"Attribute VB_");
            if in_header && NOT_EXPORTED.iter().any(|name| line.starts_with(name)) {
                continue;
            }
            match line.strip_suffix(b"\r\n") {
                Some(text) => {
                    exported.extend_from_slice(text);
                    exported.push(b'\n');
                }
                None => exported.extend_from_slice(line),
            }
        }
        if !exported.ends_with(b"\n") {
            exported.push(b'\n');
        }
        exported
    }
}

pub fn read_project(bytes: Vec<u8>) -> Result<Project> {
    read_project_within(bytes, SOURCE_LIMIT)
}

fn read_project_within(bytes: Vec<u8>, mut remaining: usize) -> Result<Project> {
    let mut file =
        CompoundFile::open(Cursor::new(bytes)).context("not a readable compound file")?;

    let settings = ProjectSettings::parse(&read_stream(&mut file, "/PROJECT")?);
    if settings.is_locked()? {
        bail!(
            "the project is protected with a password. Remove the protection in Excel \
             (Tools > VBAProject Properties > Protection) and save the workbook"
        );
    }

    let directory = decompress(&read_stream(&mut file, "/VBA/dir")?, SOURCE_LIMIT)
        .context("the module list (VBA/dir) is damaged")?;
    let directory = Directory::parse(&directory).context("the module list (VBA/dir) is damaged")?;

    let mut modules = Vec::new();
    let mut seen_streams = HashSet::new();
    for entry in &directory.modules {
        let name = directory.text(&entry.name_unicode, &entry.name)?;
        let stream_name = directory.text(&entry.stream_unicode, &entry.stream)?;
        // Otherwise a small file could have one large stream read thousands of times.
        ensure!(
            seen_streams.insert(stream_name.to_lowercase()),
            "module '{name}' shares its stream with another one"
        );
        let stream = read_stream(&mut file, &format!("/VBA/{stream_name}"))
            .with_context(|| format!("module '{name}'"))?;
        let compressed = stream
            .get(entry.source_offset..)
            .with_context(|| format!("module '{name}' is shorter than its source offset"))?;
        let source = decompress(compressed, remaining)
            .with_context(|| format!("the source of module '{name}' is damaged"))?;
        remaining -= source.len();

        let component_type = match settings.component_type(&entry.name) {
            Some(component_type) => component_type,
            None if entry.is_procedural => STANDARD_MODULE,
            None => bail!("module '{name}' is missing from the PROJECT stream"),
        };
        let designer = match component_type {
            // An unusual form without this text is still a form with code.
            FORM => {
                read_stream(&mut file, &format!("/{stream_name}/\u{3}VBFrame")).unwrap_or_default()
            }
            _ => Vec::new(),
        };
        modules.push(Module {
            name,
            component_type,
            source,
            designer,
        });
    }

    Ok(Project {
        code_page: directory.code_page,
        modules,
        name: directory.name,
        description: directory.description,
        constants: directory.constants,
        references: directory.references,
    })
}

fn read_stream(file: &mut CompoundFile<Cursor<Vec<u8>>>, path: &str) -> Result<Vec<u8>> {
    let mut contents = Vec::new();
    file.open_stream(path)
        .and_then(|mut stream| stream.read_to_end(&mut contents))
        .with_context(|| format!("cannot read the stream {path}"))?;
    Ok(contents)
}

/// The lines of the `PROJECT` stream that matter here. Kept as bytes: module names are in
/// the project's code page there and in `VBA/dir` alike, so they compare without decoding.
struct ProjectSettings {
    components: Vec<(Vec<u8>, i32)>,
    protection_state: Option<Vec<u8>>,
    visibility: Option<Vec<u8>>,
}

impl ProjectSettings {
    fn parse(stream: &[u8]) -> Self {
        let mut settings = Self {
            components: Vec::new(),
            protection_state: None,
            visibility: None,
        };

        for line in stream.split(|byte| *byte == b'\n') {
            let line = line.trim_ascii();
            if line.starts_with(b"[") {
                // Only the first, unnamed section describes the project.
                break;
            }
            let Some(position) = line.iter().position(|byte| *byte == b'=') else {
                continue;
            };
            let (key, value) = (&line[..position], &line[position + 1..]);
            match key {
                b"Document" => {
                    // Document=Name/&H00000000
                    let end = value.iter().position(|byte| *byte == b'/');
                    let name = &value[..end.unwrap_or(value.len())];
                    settings.components.push((name.to_vec(), DOCUMENT_MODULE));
                }
                b"Module" => settings.components.push((value.to_vec(), STANDARD_MODULE)),
                b"Class" => settings.components.push((value.to_vec(), CLASS_MODULE)),
                b"BaseClass" => settings.components.push((value.to_vec(), FORM)),
                b"CMG" => settings.protection_state = Some(value.to_vec()),
                b"GC" => settings.visibility = Some(value.to_vec()),
                _ => {}
            }
        }
        settings
    }

    fn component_type(&self, name: &[u8]) -> Option<i32> {
        self.components
            .iter()
            .find(|(candidate, _)| candidate.eq_ignore_ascii_case(name))
            .map(|(_, component_type)| *component_type)
    }

    /// Whether Excel would refuse to show the source without the password.
    ///
    /// A password alone does not lock anything: it may guard only the project
    /// properties, and Excel automation then works as usual.
    fn is_locked(&self) -> Result<bool> {
        const DAMAGED: &str = "the protection settings are damaged";

        if let Some(value) = &self.protection_state {
            let state = decrypt(value).context(DAMAGED)?;
            if state.iter().any(|byte| *byte != 0) {
                return Ok(true);
            }
        }
        if let Some(value) = &self.visibility {
            let visibility = decrypt(value).context(DAMAGED)?;
            return Ok(visibility.first() == Some(&0));
        }
        Ok(false)
    }
}

/// Undoes the obfuscation of a `CMG`/`GC` value (MS-OVBA 2.4.3.3).
fn decrypt(quoted_hex: &[u8]) -> Result<Vec<u8>> {
    let hex = std::str::from_utf8(quoted_hex)?.trim_matches('"');
    ensure!(
        hex.is_ascii() && hex.len().is_multiple_of(2),
        "not a hexadecimal value"
    );
    let bytes = (0..hex.len())
        .step_by(2)
        .map(|index| u8::from_str_radix(&hex[index..index + 2], 16))
        .collect::<Result<Vec<u8>, _>>()?;
    let [seed, version, project_key, rest @ ..] = bytes.as_slice() else {
        bail!("value is too short");
    };
    ensure!(seed ^ version == 2, "unknown encryption version");

    let mut plain = Vec::with_capacity(rest.len());
    let mut previous_plain = seed ^ project_key;
    let (mut encrypted_1, mut encrypted_2) = (*project_key, *version);
    for byte in rest {
        previous_plain = byte ^ encrypted_2.wrapping_add(previous_plain);
        encrypted_2 = encrypted_1;
        encrypted_1 = *byte;
        plain.push(previous_plain);
    }

    let ignored = usize::from((seed & 6) / 2);
    let length = plain
        .get(ignored..ignored + 4)
        .context("value is too short")?;
    let length = u32::from_le_bytes(length.try_into()?) as usize;
    let data = &plain[ignored + 4..];
    ensure!(length == data.len(), "value has the wrong length");
    Ok(data.to_vec())
}

#[derive(Default)]
struct DirectoryModule {
    name: Vec<u8>,
    name_unicode: Vec<u8>,
    stream: Vec<u8>,
    stream_unicode: Vec<u8>,
    source_offset: usize,
    is_procedural: bool,
}

#[derive(Default)]
struct Directory {
    code_page: u16,
    modules: Vec<DirectoryModule>,
    name: Vec<u8>,
    description: Vec<u8>,
    constants: Vec<u8>,
    references: Vec<Reference>,
}

impl Directory {
    fn parse(mut data: &[u8]) -> Result<Self> {
        let mut directory = Self {
            code_page: 1252,
            ..Default::default()
        };
        let mut declared_modules = None;
        let mut references = ReferenceReader::default();

        loop {
            let id = take_u16(&mut data)?;
            let size = take_u32(&mut data)? as usize;
            // PROJECTVERSION states 4 although 6 bytes follow.
            let body = take(&mut data, if id == 0x0009 { 6 } else { size })?;

            match id {
                0x0003 => directory.code_page = u16_of(body)?,
                0x0004 => directory.name = body.to_vec(),
                0x0005 => directory.description = body.to_vec(),
                0x000C => directory.constants = body.to_vec(),
                0x0016 | 0x000D | 0x000E | 0x0033 | 0x002F | 0x0030 => {
                    references.read(id, body)?;
                }
                0x000F => declared_modules = Some(usize::from(u16_of(body)?)),
                0x0010 => break,
                0x0019 => directory.modules.push(DirectoryModule {
                    name: body.to_vec(),
                    ..Default::default()
                }),
                0x0047 | 0x001A | 0x0032 | 0x0031 | 0x0021 => {
                    let module = directory
                        .modules
                        .last_mut()
                        .context("module record before any module")?;
                    match id {
                        0x0047 => module.name_unicode = body.to_vec(),
                        0x001A => module.stream = body.to_vec(),
                        0x0032 => module.stream_unicode = body.to_vec(),
                        0x0031 => {
                            let offset: [u8; 4] = body.try_into().context("bad source offset")?;
                            module.source_offset = u32::from_le_bytes(offset) as usize;
                        }
                        _ => module.is_procedural = true,
                    }
                }
                _ => {}
            }
        }

        ensure!(
            declared_modules == Some(directory.modules.len()),
            "{} modules found, {} declared",
            directory.modules.len(),
            declared_modules.unwrap_or(0)
        );
        directory.references = references.found;
        Ok(directory)
    }

    /// Prefers the UTF-16 form of a name, which needs no code page.
    fn text(&self, unicode: &[u8], bytes: &[u8]) -> Result<String> {
        if !unicode.is_empty() {
            let (pairs, _) = unicode.as_chunks::<2>();
            let units = pairs.iter().map(|pair| u16::from_le_bytes(*pair));
            return char::decode_utf16(units)
                .collect::<Result<String, _>>()
                .context("a module name is not valid UTF-16");
        }
        if bytes.is_ascii() {
            return Ok(String::from_utf8_lossy(bytes).into_owned());
        }
        let encoding = encoding_for(self.code_page)
            .with_context(|| format!("unsupported code page {}", self.code_page))?;
        Ok(encoding.decode_without_bom_handling(bytes).0.into_owned())
    }
}

/// Puts together the records of one reference (MS-OVBA 2.3.4.2.2).
#[derive(Default)]
struct ReferenceReader {
    found: Vec<Reference>,
    /// The name of the next reference.
    name: Option<Vec<u8>>,
    /// Inside a reference to a control library, which has up to three identifiers: the
    /// original one, one for a generated copy with a path of this computer, and a last one.
    in_control: bool,
    has_original: bool,
}

impl ReferenceReader {
    fn read(&mut self, id: u16, mut body: &[u8]) -> Result<()> {
        match id {
            // Inside a control reference it is the name of the generated copy.
            0x0016 if self.in_control => {}
            0x0016 => {
                self.name = Some(body.to_vec());
                self.has_original = false;
            }
            0x0033 => {
                self.add(body);
                self.has_original = true;
            }
            0x002F => self.in_control = true,
            0x0030 => {
                self.in_control = false;
                if !self.has_original {
                    let library = sized(&mut body)?;
                    self.add(library);
                }
                self.has_original = false;
            }
            _ => {
                let library = sized(&mut body)?;
                self.add(library);
            }
        }
        Ok(())
    }

    fn add(&mut self, library: &[u8]) {
        self.found.push(Reference {
            name: self.name.take().unwrap_or_default(),
            library: library.to_vec(),
        });
    }
}

/// Bytes that follow their own length.
fn sized<'a>(data: &mut &'a [u8]) -> Result<&'a [u8]> {
    let size = take_u32(data)? as usize;
    take(data, size)
}

fn encoding_for(code_page: u16) -> Option<&'static Encoding> {
    let label = match code_page {
        874 => "windows-874".to_string(),
        932 => "shift_jis".to_string(),
        936 => "gbk".to_string(),
        949 => "euc-kr".to_string(),
        950 => "big5".to_string(),
        1250..=1258 => format!("windows-{code_page}"),
        10000 => "macintosh".to_string(),
        65001 => "utf-8".to_string(),
        _ => return None,
    };
    Encoding::for_label(label.as_bytes())
}

fn take<'a>(data: &mut &'a [u8], count: usize) -> Result<&'a [u8]> {
    let (head, tail) = data
        .split_at_checked(count)
        .context("unexpected end of data")?;
    *data = tail;
    Ok(head)
}

fn take_u16(data: &mut &[u8]) -> Result<u16> {
    u16_of(take(data, 2)?)
}

fn take_u32(data: &mut &[u8]) -> Result<u32> {
    Ok(u32::from_le_bytes(take(data, 4)?.try_into()?))
}

fn u16_of(bytes: &[u8]) -> Result<u16> {
    Ok(u16::from_le_bytes(
        bytes.try_into().context("record has the wrong size")?,
    ))
}

/// Decompresses a CompressedContainer (MS-OVBA 2.4.1) into at most `limit` bytes.
fn decompress(container: &[u8], limit: usize) -> Result<Vec<u8>> {
    let mut data = container
        .strip_prefix(&[0x01])
        .context("missing compression signature")?;
    let mut output = Vec::new();

    // Some writers pad the stream; a chunk never starts with two zero bytes.
    while data.iter().any(|byte| *byte != 0) {
        let header = take_u16(&mut data)?;
        ensure!(header & 0x7000 == 0x3000, "bad chunk signature");
        // The stored size covers the two header bytes, minus three.
        let mut chunk = take(&mut data, usize::from(header & 0x0FFF) + 1)?;
        if header & 0x8000 == 0 {
            ensure!(chunk.len() == CHUNK_SIZE, "short uncompressed chunk");
            output.extend_from_slice(chunk);
        } else {
            decompress_chunk(&mut chunk, &mut output)?;
        }
        ensure!(
            output.len() <= limit,
            "the modules of the project unpack to more than {} MB",
            SOURCE_LIMIT >> 20
        );
    }
    Ok(output)
}

fn decompress_chunk(chunk: &mut &[u8], output: &mut Vec<u8>) -> Result<()> {
    let start = output.len();

    while !chunk.is_empty() {
        let flags = take(chunk, 1)?[0];
        for bit in 0..8 {
            if chunk.is_empty() {
                break;
            }
            if flags & (1 << bit) == 0 {
                output.push(take(chunk, 1)?[0]);
            } else {
                let token = take_u16(chunk)?;
                // The further into the chunk, the more bits the offset needs.
                let position = output.len() - start;
                let offset_bits = (4..12).find(|bits| position <= 1 << bits).unwrap_or(12u32);
                let length_bits = 16 - offset_bits;
                let length = usize::from(token & ((1 << length_bits) - 1)) + 3;
                let offset = usize::from(token >> length_bits) + 1;
                ensure!(offset <= position, "copy from before the chunk");
                for _ in 0..length {
                    output.push(output[output.len() - offset]);
                }
            }
            ensure!(output.len() - start <= CHUNK_SIZE, "chunk is too long");
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Read};

    use super::{Directory, Module, ProjectSettings, decrypt, read_project};
    use crate::components::{CLASS_MODULE, STANDARD_MODULE, component_suffix};

    fn decompress(container: &[u8]) -> anyhow::Result<Vec<u8>> {
        super::decompress(container, 1 << 20)
    }

    fn exported(component_type: i32, source: &str) -> String {
        let module = Module {
            name: "M".to_string(),
            component_type,
            source: source.as_bytes().to_vec(),
            designer: Vec::new(),
        };
        String::from_utf8(module.exported_source()).unwrap()
    }

    /// The examples printed in MS-OVBA 3.2.
    #[test]
    fn decompresses_the_specification_examples() {
        let literal = b"\x01\x19\xB0\x00abcdefgh\x00ijklmnop\x00qrstuv.";
        assert_eq!(decompress(literal).unwrap(), b"abcdefghijklmnopqrstuv.");

        let repeated = b"\x01\x03\xB0\x02a\x45\x00";
        assert_eq!(decompress(repeated).unwrap(), [b'a'; 73]);
    }

    #[test]
    fn damaged_compression_is_an_error() {
        for bad in [
            &b""[..],
            b"\x02",
            b"\x01\x19",
            b"\x01\x19\xB0\x00abc",
            b"\x01\x03\x00\x02a\x45\x00",
            // A copy token with nothing before it.
            b"\x01\x02\xB0\x01\x45\x00",
        ] {
            assert!(decompress(bad).is_err(), "{bad:?}");
        }
    }

    #[test]
    fn chunks_may_be_uncompressed_but_not_endless() {
        let mut container = vec![0x01, 0xFF, 0x3F];
        container.extend([b'x'; 4096]);
        assert_eq!(decompress(&container).unwrap(), [b'x'; 4096]);

        // Six bytes that unpack to 4096, over and over.
        let bomb = [0x03, 0xB0, 0x02, b'a', 0xFC, 0x0F].repeat(257);
        let error = decompress(&[&[0x01], bomb.as_slice()].concat()).unwrap_err();
        assert!(error.to_string().contains("more than 256 MB"), "{error}");
    }

    #[test]
    fn only_zero_bytes_may_follow_the_container() {
        let padded = |rest: &[u8]| decompress(&[b"\x01\x01\xB0\x00a", rest].concat());
        assert_eq!(padded(&[0; 5]).unwrap(), b"a");
        assert!(padded(b"\0\0x").is_err());
        assert!(padded(b"x").is_err());
    }

    #[test]
    fn either_protection_value_locks() {
        let locked = |text: &str| ProjectSettings::parse(text.as_bytes()).is_locked();
        // Seed 0; the data is a state of 1 for CMG and a visibility of 0 for GC.
        assert!(!locked("Name=\"x\"").unwrap());
        assert!(
            !locked("CMG=\"ABA966FFEB03EB03EB03EB03\"\r\nGC=\"BDBF7005708F718F7170\"").unwrap()
        );
        assert!(locked(&format!("CMG=\"{}\"", obfuscate(&[1, 0, 0, 0]))).unwrap());
        assert!(locked(&format!("GC=\"{}\"", obfuscate(&[0]))).unwrap());
    }

    fn obfuscate(data: &[u8]) -> String {
        let mut encrypted = vec![0u8, 2, 0];
        let mut previous = 0u8;
        for plain in [data.len() as u8, 0, 0, 0].iter().chain(data) {
            let mask = encrypted[encrypted.len() - 2].wrapping_add(previous);
            encrypted.push(plain ^ mask);
            previous = *plain;
        }
        encrypted.iter().map(|byte| format!("{byte:02X}")).collect()
    }

    #[test]
    fn a_name_without_utf16_uses_the_code_page() {
        let text = |code_page, bytes: &[u8]| {
            let directory = Directory {
                code_page,
                ..Default::default()
            };
            directory.text(&[], bytes)
        };
        assert_eq!(text(1251, b"\xCB1").unwrap(), "Л1");
        assert_eq!(text(437, b"Module1").unwrap(), "Module1");
        assert!(text(437, b"\x84").is_err());
    }

    #[test]
    fn reads_protection_values() {
        // From tests/fixture.xlsm, which is not protected.
        assert_eq!(decrypt(b"\"ABA966FFEB03EB03EB03EB03\"").unwrap(), [0; 4]);
        assert_eq!(decrypt(b"\"BDBF7005708F718F7170\"").unwrap(), [0xFF]);
        assert!(decrypt(b"\"BDBF70\"").is_err());
        assert!(decrypt(b"\"zz\"").is_err());
        assert!(decrypt("\"aä1\"".as_bytes()).is_err());
    }

    fn fixture_project() -> Vec<u8> {
        let workbook = Cursor::new(include_bytes!("../tests/fixture.xlsm"));
        let mut project = Vec::new();
        zip::ZipArchive::new(workbook)
            .unwrap()
            .by_name("xl/vbaProject.bin")
            .unwrap()
            .read_to_end(&mut project)
            .unwrap();
        project
    }

    /// `tests/expected` came from Excel. Unlike the golden test this one runs on Windows
    /// without Excel too.
    #[test]
    fn reads_the_fixture_like_excel() {
        let project = read_project(fixture_project()).unwrap();
        assert_eq!(project.code_page, 1252);

        let references: Vec<_> = project
            .references
            .iter()
            .map(|reference| project.text(&reference.name))
            .collect();
        assert_eq!(references, ["stdole", "Office"]);

        let names: Vec<_> = project.modules.iter().map(|m| m.name.as_str()).collect();
        assert_eq!(
            names,
            [
                "DieseArbeitsmappe",
                "Tabelle1",
                "Tabelle2",
                "Tabelle3",
                "Modul1",
                "Klasse1"
            ]
        );
        for module in &project.modules {
            let path = format!(
                "{}/tests/expected/macros/{}{}",
                env!("CARGO_MANIFEST_DIR"),
                module.name,
                component_suffix(module.component_type)
            );
            assert_eq!(module.exported_source(), std::fs::read(path).unwrap());
        }
    }

    /// Each module of the fixture takes about 300 bytes, all six about 1,900.
    #[test]
    fn the_limit_is_for_all_modules_together() {
        assert!(super::read_project_within(fixture_project(), 4000).is_ok());
        assert!(super::read_project_within(fixture_project(), 1000).is_err());
    }

    /// Damage of any kind must end in an error or a result, never in a panic or a hang.
    #[test]
    fn damaged_projects_do_not_panic() {
        let project = fixture_project();
        for length in (0..project.len()).step_by(499) {
            let _ = read_project(project[..length].to_vec());
        }
        for position in (0..project.len()).step_by(37) {
            for value in [0x00, 0xFF, project[position] ^ 0x01] {
                let mut damaged = project.clone();
                damaged[position] = value;
                let _ = read_project(damaged);
            }
        }
    }

    #[test]
    fn export_drops_only_what_excel_drops() {
        let source = "Attribute VB_Name = \"M\"\r\nAttribute VB_Base = \"0{X}\"\r\n\
            Attribute VB_Exposed = False\r\nAttribute VB_TemplateDerived = False\r\n\
            Attribute VB_Customizable = False\r\nAttribute VB_Description = \"d\"\r\n\
            Sub A()\r\nAttribute A.VB_UserMemId = 0\r\n\
            Attribute VB_Base = in the body\r\nEnd Sub";
        let expected = "Attribute VB_Name = \"M\"\nAttribute VB_Exposed = False\n\
            Attribute VB_Description = \"d\"\nSub A()\nAttribute A.VB_UserMemId = 0\n\
            Attribute VB_Base = in the body\nEnd Sub\n";

        assert_eq!(exported(STANDARD_MODULE, source), expected);
        assert_eq!(
            exported(CLASS_MODULE, source),
            format!("VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1  'True\nEND\n{expected}")
        );
    }
}
