//! Makes the `.frx` of an unchanged form the same on every export.
//!
//! Excel leaves things in the file that say nothing about the form: the time of the export,
//! and whatever was in memory where MS-OFORMS asks for padding and in the parts of the file
//! that nothing uses. All of it becomes zero.
//!
//! A `.frx` is a header of 24 bytes and an OLE compound file (MS-CFB). Its stream `f` lists
//! the controls of a form, `o` holds them one after the other, and a frame or a page has a
//! storage of its own. Padding is found by reading all of it according to MS-OFORMS. If one
//! byte is not where the format wants it, nothing is changed at all: the file has to work
//! on import, being equal comes second.

use std::ops::Range;

use anyhow::{Context, Result, bail, ensure};

const HEADER_SIZE: usize = 24;
const NOTHING: u32 = 0xFFFF_FFFF;

/// Returns the file with everything set to zero that means nothing.
pub fn normalize(file: &[u8]) -> Result<Vec<u8>> {
    ensure!(
        file.len() > HEADER_SIZE && file.starts_with(b"LB"),
        "not a .frx file"
    );
    let (header, body) = file.split_at(HEADER_SIZE);
    let compound = CompoundFile::read(body)?;
    let mut unused = compound.unused.clone();
    clean_form(&compound, 0, 0, &mut unused)?;

    let mut result = body.to_vec();
    for offset in unused {
        result[offset] = 0;
    }
    Ok([header, &result].concat())
}

// --- The compound file, MS-CFB ---------------------------------------------------------

struct CompoundFile<'a> {
    bytes: &'a [u8],
    entries: Vec<Entry>,
    /// The times in the entries, and all that belongs to no stream.
    unused: Vec<usize>,
}

struct Entry {
    name: String,
    kind: u8,
    left: u32,
    right: u32,
    child: u32,
    /// Where each byte of the stream is in the file.
    content: Vec<Range<usize>>,
}

/// The bytes of a stream together with their places in the file.
struct Stream {
    bytes: Vec<u8>,
    offsets: Vec<usize>,
}

impl<'a> CompoundFile<'a> {
    fn read(bytes: &'a [u8]) -> Result<Self> {
        const SIGNATURE: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
        ensure!(bytes.starts_with(&SIGNATURE), "not a compound file");
        let shift = u16_at(bytes, 30)?;
        ensure!(shift == 9 || shift == 12, "unusual sector size");
        ensure!(u16_at(bytes, 32)? == 6, "unusual mini sector size");
        let size = 1usize << shift;
        ensure!(bytes.len() > size, "cut off");
        let sector = |number: u32| -> Result<Range<usize>> {
            let start = (number as usize + 1) * size;
            ensure!(start + size <= bytes.len(), "sector {number} is missing");
            Ok(start..start + size)
        };
        ensure!(u32_at(bytes, 72)? == 0, "too large for a form");

        let mut is_used = vec![false; bytes.len()];
        let mut mark = |places: &[Range<usize>], value: bool| {
            for place in places {
                is_used[place.clone()].fill(value);
            }
        };
        mark(std::slice::from_ref(&(0..size)), true);

        let mut table = Vec::new();
        for index in 0..(u32_at(bytes, 44)? as usize).min(109) {
            let place = sector(u32_at(bytes, 76 + index * 4)?)?;
            mark(std::slice::from_ref(&place), true);
            table.extend(numbers(&bytes[place]));
        }
        let chain = |first: u32| -> Result<Vec<Range<usize>>> {
            follow(&table, first)?.into_iter().map(sector).collect()
        };

        let mut entries = Vec::new();
        let mut sizes = Vec::new();
        for place in chain(u32_at(bytes, 48)?)? {
            mark(std::slice::from_ref(&place), true);
            for offset in place.step_by(128) {
                // When it was created and changed.
                mark(std::slice::from_ref(&(offset + 100..offset + 116)), false);
                let entry = &bytes[offset..offset + 128];
                let length = usize::from(u16_at(entry, 64)?).min(64);
                let name: Vec<u16> = entry[..length.saturating_sub(2)]
                    .as_chunks::<2>()
                    .0
                    .iter()
                    .map(|pair| u16::from_le_bytes(*pair))
                    .collect();
                entries.push(Entry {
                    name: String::from_utf16_lossy(&name),
                    kind: entry[66],
                    left: u32_at(entry, 68)?,
                    right: u32_at(entry, 72)?,
                    child: u32_at(entry, 76)?,
                    content: Vec::new(),
                });
                sizes.push((u32_at(entry, 116)?, u32_at(entry, 120)? as usize));
            }
        }

        let mini_table_places = chain(u32_at(bytes, 60)?)?;
        mark(&mini_table_places, true);
        let mini_table: Vec<u32> = mini_table_places
            .into_iter()
            .flat_map(|place| numbers(&bytes[place]).collect::<Vec<_>>())
            .collect();
        let root = sizes.first().context("no root")?;
        let mini_sectors: Vec<Range<usize>> = chain(root.0)?
            .into_iter()
            .flat_map(|place| place.step_by(64).map(|start| start..start + 64))
            .collect();

        for (entry, (first, size)) in entries.iter_mut().zip(sizes) {
            if entry.kind != 2 || size == 0 {
                continue;
            }
            let places = if size < u32_at(bytes, 56)? as usize {
                follow(&mini_table, first)?
                    .into_iter()
                    .map(|number| mini_sectors.get(number as usize).cloned())
                    .collect::<Option<Vec<_>>>()
                    .context("a mini sector is missing")?
            } else {
                chain(first)?
            };
            let mut left = size;
            for place in places {
                let used = left.min(place.len());
                entry.content.push(place.start..place.start + used);
                left -= used;
            }
            ensure!(left == 0, "stream {} is cut off", entry.name);
            mark(&entry.content, true);
        }
        let unused = (0..bytes.len()).filter(|place| !is_used[*place]).collect();
        Ok(Self {
            bytes,
            entries,
            unused,
        })
    }

    fn find(&self, storage: usize, name: &str) -> Result<usize> {
        // The children of a storage are a tree of their own.
        let mut waiting = vec![self.entries[storage].child];
        for _ in 0..=self.entries.len() * 2 {
            let Some(number) = waiting.pop() else { break };
            if number == NOTHING {
                continue;
            }
            let number = number as usize;
            let entry = self.entries.get(number).context("an entry is missing")?;
            if entry.name == name {
                return Ok(number);
            }
            waiting.extend([entry.left, entry.right]);
        }
        bail!("{name} is missing")
    }

    fn stream(&self, storage: usize, name: &str) -> Result<Stream> {
        let entry = &self.entries[self.find(storage, name)?];
        ensure!(entry.kind == 2, "{name} is not a stream");
        let offsets: Vec<usize> = entry.content.iter().cloned().flatten().collect();
        Ok(Stream {
            bytes: offsets.iter().map(|offset| self.bytes[*offset]).collect(),
            offsets,
        })
    }
}

fn follow(table: &[u32], first: u32) -> Result<Vec<u32>> {
    let mut chain = Vec::new();
    let mut next = first;
    // The highest numbers are marks, the end of a chain is one of them.
    while next < 0xFFFF_FFFA {
        ensure!(chain.len() < table.len(), "a chain has no end");
        chain.push(next);
        next = *table.get(next as usize).context("a chain is broken")?;
    }
    Ok(chain)
}

fn numbers(bytes: &[u8]) -> impl Iterator<Item = u32> {
    bytes
        .as_chunks::<4>()
        .0
        .iter()
        .map(|chunk| u32::from_le_bytes(*chunk))
}

fn u16_at(bytes: &[u8], offset: usize) -> Result<u16> {
    let slice = bytes.get(offset..offset + 2).context("cut off")?;
    Ok(u16::from_le_bytes([slice[0], slice[1]]))
}

fn u32_at(bytes: &[u8], offset: usize) -> Result<u32> {
    let slice = bytes.get(offset..offset + 4).context("cut off")?;
    Ok(u32::from_le_bytes([slice[0], slice[1], slice[2], slice[3]]))
}

// --- The controls, MS-OFORMS -----------------------------------------------------------

/// What a set bit of a property mask stands for.
#[derive(Clone, Copy)]
enum Property {
    /// The bit is not in use. If it is set, this is not the structure it was taken for.
    Unknown,
    /// The bit is the value.
    Flag,
    /// A value of 1, 2 or 4 bytes, aligned to its own size.
    Value(usize),
    /// A value that follows after all short ones.
    Long(usize),
    /// Its length is among the short values, the text among the long ones.
    Text,
    /// The same for an array of texts.
    Texts,
    /// A mark among the short values; the picture follows the whole structure.
    Picture,
    Font,
}

use Property::{Flag, Font, Long, Picture, Text, Texts, Unknown, Value};

/// In the order of the bits, which is the order of the values too.
#[rustfmt::skip]
const FORM: &[Property] = &[
    Unknown, Value(4), Value(4), Value(4), Unknown, Unknown, Value(4), Value(1),
    Value(1), Value(1), Long(8), Long(8), Long(8), Value(4), Unknown, Picture,
    Value(1), Value(1), Value(4), Text, Font, Picture, Value(4), Value(1),
    Flag, Value(1), Value(4), Value(4),
];
const FORM_FLAGS: usize = 6;
#[rustfmt::skip]
const DESIGN: &[Property] = &[Value(4), Value(4), Value(4), Value(1), Value(1)];
#[rustfmt::skip]
const CLASS: &[Property] = &[
    Long(16), Long(16), Unknown, Long(16), Value(4), Value(4), Value(4), Value(2),
    Value(2), Value(2), Value(2), Value(2), Value(2), Value(4), Value(2),
];
#[rustfmt::skip]
const SITE: &[Property] = &[
    Text, Text, Value(4), Value(4), Value(4), Value(4), Value(2), Value(2),
    Long(8), Value(2), Unknown, Text, Text, Text, Text,
];
const SITE_ID: usize = 2;
const SITE_FLAGS: usize = 4;
const SITE_SIZE: usize = 5;
const SITE_CLASS: usize = 7;
#[rustfmt::skip]
const TEXT_PROPERTIES: &[Property] = &[
    Text, Value(4), Value(4), Unknown, Value(1), Value(1), Value(1), Value(2),
];
#[rustfmt::skip]
const COMMAND_BUTTON: &[Property] = &[
    Value(4), Value(4), Value(4), Text, Value(4), Long(8), Value(1), Picture,
    Value(2), Flag, Picture,
];
#[rustfmt::skip]
const IMAGE: &[Property] = &[
    Unknown, Unknown, Flag, Value(4), Value(4), Value(1), Value(1), Value(1),
    Value(1), Long(8), Picture, Value(1), Flag, Value(4), Picture,
];
#[rustfmt::skip]
const LABEL: &[Property] = &[
    Value(4), Value(4), Value(4), Text, Value(4), Long(8), Value(1), Value(4),
    Value(2), Value(2), Picture, Value(2), Picture,
];
/// Text and list boxes, combo and check boxes, option and toggle buttons.
#[rustfmt::skip]
const MORPH: &[Property] = &[
    Value(4), Value(4), Value(4), Value(4), Value(1), Value(1), Value(1), Value(1),
    Long(8), Value(2), Value(4), Value(2), Value(2), Value(2), Value(2), Value(2),
    Value(1), Value(1), Value(1), Unknown, Value(1), Value(1), Text, Text,
    Value(4), Value(4), Value(4), Picture, Picture, Value(2), Unknown, Flag,
    Text,
];
const MORPH_COLUMNS: usize = 15;
#[rustfmt::skip]
const COLUMN: &[Property] = &[Value(4)];
#[rustfmt::skip]
const SCROLL_BAR: &[Property] = &[
    Value(4), Value(4), Value(4), Long(8), Value(1), Value(4), Value(4), Value(4),
    Unknown, Value(4), Value(4), Value(4), Value(4), Value(4), Value(2), Value(4),
    Picture,
];
#[rustfmt::skip]
const SPIN_BUTTON: &[Property] = &[
    Value(4), Value(4), Value(4), Long(8), Unknown, Value(4), Value(4), Value(4),
    Value(4), Value(4), Value(4), Value(4), Value(4), Picture, Value(1),
];
#[rustfmt::skip]
const TAB_STRIP: &[Property] = &[
    Value(4), Value(4), Value(4), Unknown, Long(8), Texts, Value(1), Unknown,
    Value(4), Value(4), Flag, Value(4), Value(4), Flag, Unknown, Texts,
    Unknown, Texts, Value(4), Flag, Value(4), Texts, Value(4), Texts,
    Picture,
];
const TAB_STRIP_TABS: usize = 22;

/// {0BE35204-8F91-11CE-9DE3-00AA004BB851}, before every picture.
const PICTURE_ID: [u8; 16] = [
    0x04, 0x52, 0xE3, 0x0B, 0x91, 0x8F, 0xCE, 0x11, 0x9D, 0xE3, 0x00, 0xAA, 0x00, 0x4B, 0xB8, 0x51,
];
/// {0BE35203-8F91-11CE-9DE3-00AA004BB851}
const STANDARD_FONT_ID: [u8; 16] = [
    0x03, 0x52, 0xE3, 0x0B, 0x91, 0x8F, 0xCE, 0x11, 0x9D, 0xE3, 0x00, 0xAA, 0x00, 0x4B, 0xB8, 0x51,
];
/// {AFC20920-DA4E-11CE-B943-00AA006887B4}
const TEXT_FONT_ID: [u8; 16] = [
    0x20, 0x09, 0xC2, 0xAF, 0x4E, 0xDA, 0xCE, 0x11, 0xB9, 0x43, 0x00, 0xAA, 0x00, 0x68, 0x87, 0xB4,
];

/// A form, a frame, or a page of a multi-page control.
fn clean_form(
    file: &CompoundFile,
    storage: usize,
    depth: usize,
    unused: &mut Vec<usize>,
) -> Result<()> {
    ensure!(depth < 50, "nested too deeply");
    let form = file.stream(storage, "f")?;
    let mut reader = Reader::new(&form.bytes);
    let sites = read_form(&mut reader).context("in stream f")?;
    ensure!(reader.is_at_end(), "stream f is longer than the form");
    unused.extend(reader.padding.iter().map(|place| form.offsets[*place]));

    let objects = file.stream(storage, "o")?;
    let mut reader = Reader::new(&objects.bytes);
    for site in sites {
        if site.is_in_stream {
            let end = reader.position + site.size;
            ensure!(end <= objects.bytes.len(), "a control is cut off");
            let mut control = Reader {
                bytes: &objects.bytes[..end],
                position: reader.position,
                start: reader.position,
                padding: Vec::new(),
            };
            // Controls of other makers have formats of their own and stay as they are.
            if site.class < 0x7FFF {
                read_control(&mut control, site.class)
                    .with_context(|| format!("in a control of type {}", site.class))?;
                ensure!(control.is_at_end(), "a control is longer than its data");
                unused.extend(control.padding.iter().map(|place| objects.offsets[*place]));
            }
            reader.position = end;
        } else if matches!(site.class, 7 | 14 | 57) {
            let child = file.find(storage, &format!("i{:02}", site.id))?;
            clean_form(file, child, depth + 1, unused)?;
        }
    }
    ensure!(reader.is_at_end(), "stream o is longer than its controls");
    Ok(())
}

/// Where the form keeps one of its controls.
struct Site {
    id: u32,
    class: u32,
    size: usize,
    is_in_stream: bool,
}

fn read_form(reader: &mut Reader) -> Result<Vec<Site>> {
    const HAS_DESIGN: u32 = 0x4000;
    const HAS_NO_CLASSES: u32 = 0x8000;

    let form = reader.structure(&[0, 4], FORM)?;
    reader.after(&form)?;
    let flags = form.value(FORM_FLAGS).unwrap_or(4);

    if flags & HAS_NO_CLASSES == 0 {
        for _ in 0..reader.number(2)? {
            reader.structure(&[0, 0], CLASS)?;
        }
    }
    let count = reader.number(4)?;
    let size = reader.number(4)? as usize;
    let start = reader.position;
    let mut described = 0;
    while described < count {
        reader.skip(1)?;
        let kind = reader.number(1)?;
        if kind & 0x80 == 0 {
            described += 1;
        } else {
            reader.skip(1)?;
            described += kind & 0x7F;
        }
    }
    ensure!(described == count, "the number of controls is wrong");
    reader.start = start;
    reader.align(4)?;

    let mut sites = Vec::new();
    for _ in 0..count {
        let site = reader.structure(&[0, 0], SITE)?;
        sites.push(Site {
            id: site.value(SITE_ID).unwrap_or(0),
            class: site.value(SITE_CLASS).unwrap_or(0x7FFF),
            size: site.value(SITE_SIZE).unwrap_or(0) as usize,
            is_in_stream: site.value(SITE_FLAGS).unwrap_or(0x33) & 0x10 != 0,
        });
    }
    ensure!(
        reader.position == start + size,
        "the controls have another size"
    );
    if flags & HAS_DESIGN != 0 {
        reader.structure(&[0, 2], DESIGN)?;
    }
    Ok(sites)
}

fn read_control(reader: &mut Reader, class: u32) -> Result<()> {
    let (properties, has_text) = match class {
        12 => (IMAGE, false),
        15 | 23..=28 => (MORPH, true),
        16 => (SPIN_BUTTON, false),
        17 => (COMMAND_BUTTON, true),
        18 => (TAB_STRIP, true),
        21 => (LABEL, true),
        47 => (SCROLL_BAR, false),
        _ => bail!("unknown type"),
    };
    let control = reader.structure(&[0, 2], properties)?;
    reader.after(&control)?;
    if has_text {
        reader.structure(&[0, 2], TEXT_PROPERTIES)?;
    }
    if matches!(class, 15 | 23..=28) {
        for _ in 0..control.value(MORPH_COLUMNS).unwrap_or(0) {
            reader.structure(&[0, 2], COLUMN)?;
        }
    }
    if class == 18 {
        reader.skip(control.value(TAB_STRIP_TABS).unwrap_or(0) as usize * 4)?;
    }
    Ok(())
}

/// The short values of a structure by the number of their bit.
struct Values {
    found: Vec<(usize, u32)>,
    /// Pictures and fonts, which follow the structure.
    after: Vec<Property>,
}

impl Values {
    fn value(&self, bit: usize) -> Option<u32> {
        let (_, value) = self.found.iter().find(|(found, _)| *found == bit)?;
        Some(*value)
    }
}

struct Reader<'a> {
    bytes: &'a [u8],
    position: usize,
    /// Alignment counts from here.
    start: usize,
    /// Places whose content means nothing.
    padding: Vec<usize>,
}

impl<'a> Reader<'a> {
    fn new(bytes: &'a [u8]) -> Self {
        Self {
            bytes,
            position: 0,
            start: 0,
            padding: Vec::new(),
        }
    }

    fn is_at_end(&self) -> bool {
        self.position == self.bytes.len()
    }

    fn take(&mut self, size: usize) -> Result<&'a [u8]> {
        let end = self.position.checked_add(size).context("cut off")?;
        let slice = self.bytes.get(self.position..end).context("cut off")?;
        self.position = end;
        Ok(slice)
    }

    fn skip(&mut self, size: usize) -> Result<()> {
        self.take(size).map(|_| ())
    }

    fn number(&mut self, size: usize) -> Result<u32> {
        let bytes = self.take(size)?;
        Ok(bytes
            .iter()
            .rev()
            .fold(0, |sum, byte| sum << 8 | u32::from(*byte)))
    }

    fn align(&mut self, size: usize) -> Result<()> {
        while !(self.position - self.start).is_multiple_of(size) {
            self.padding.push(self.position);
            self.skip(1)?;
        }
        Ok(())
    }

    /// Version, size, a mask of properties, the short values, the long values.
    fn structure(&mut self, version: &[u8], properties: &[Property]) -> Result<Values> {
        self.start = self.position;
        ensure!(self.take(2)? == version, "another version");
        let size = self.number(2)? as usize;
        let end = self.position + size;

        let mut mask = u64::from(self.number(4)?);
        if properties.len() > 32 {
            mask |= u64::from(self.number(4)?) << 32;
        }
        ensure!(mask >> properties.len() == 0, "an unknown property");
        let present: Vec<(usize, Property)> = properties
            .iter()
            .copied()
            .enumerate()
            .filter(|(bit, _)| mask >> bit & 1 == 1)
            .collect();

        let mut values = Values {
            found: Vec::new(),
            after: Vec::new(),
        };
        for (bit, property) in &present {
            let size = match property {
                Unknown => bail!("an unknown property"),
                Flag | Long(_) => continue,
                Value(size) => *size,
                Text | Texts => 4,
                Picture | Font => 2,
            };
            self.align(size)?;
            let value = self.number(size)?;
            if matches!(property, Picture | Font) {
                ensure!(value == 0xFFFF, "a picture or font without its mark");
                values.after.push(*property);
            }
            values.found.push((*bit, value));
        }
        self.align(4)?;

        for (bit, property) in &present {
            let value = values.value(*bit).unwrap_or(0);
            match property {
                Long(size) => self.skip(*size)?,
                Text => {
                    self.skip((value & 0x7FFF_FFFF) as usize)?;
                    self.align(4)?;
                }
                Texts => {
                    let end = self.position + value as usize;
                    while self.position < end {
                        let length = self.number(4)?;
                        let is_compressed = length >> 31 == 1;
                        let characters = (length & 0x7FFF_FFFF) as usize;
                        self.skip(if is_compressed {
                            characters
                        } else {
                            characters * 2
                        })?;
                        self.align(4)?;
                    }
                    ensure!(self.position == end, "texts of another size");
                }
                _ => {}
            }
        }
        ensure!(self.position == end, "a structure of another size");
        Ok(values)
    }

    /// The pictures and fonts after a structure.
    fn after(&mut self, values: &Values) -> Result<()> {
        for property in &values.after {
            let id = self.take(16)?;
            if matches!(property, Picture) {
                ensure!(id == PICTURE_ID, "an unknown picture");
                ensure!(self.number(4)? == 0x746C, "an unknown picture");
                let size = self.number(4)? as usize;
                self.skip(size)?;
            } else if id == STANDARD_FONT_ID {
                ensure!(self.number(1)? == 1, "an unknown font");
                self.skip(9)?;
                let length = self.number(1)? as usize;
                self.skip(length)?;
            } else {
                ensure!(id == TEXT_FONT_ID, "an unknown font");
                self.structure(&[0, 2], TEXT_PROPERTIES)?;
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Write};

    use super::{HEADER_SIZE, normalize};

    /// Version, size, mask and content of a structure.
    fn structure(version: [u8; 2], mask: &[u8], content: &[&[u8]]) -> Vec<u8> {
        let content = [mask, &content.concat()].concat();
        let size = (content.len() as u16).to_le_bytes();
        [&version[..], &size, &content].concat()
    }

    fn site(name: &[u8; 6], junk: &[u8], id: u8, class: u8, size: u8, flags: u8) -> Vec<u8> {
        structure(
            [0, 0],
            // Name, ID, flags, size, class, position
            &0b1_1011_0101u32.to_le_bytes(),
            &[
                &[
                    6, 0, 0, 0x80, id, 0, 0, 0, flags, 0, 0, 0, size, 0, 0, 0, class, 0,
                ],
                &junk[..2],
                name,
                &junk[..2],
                &[1; 8],
            ],
        )
    }

    fn form(sites: &[Vec<u8>], junk: &[u8]) -> Vec<u8> {
        // Border style with one byte of padding, picture, draw buffer; no class table.
        let mask = (1u32 << 6 | 1 << 7 | 1 << 21 | 1 << 27).to_le_bytes();
        let picture = [
            &super::PICTURE_ID[..],
            &[0x6C, 0x74, 0, 0, 3, 0, 0, 0],
            b"GIF",
        ]
        .concat();
        let head = structure(
            [0, 4],
            &mask,
            &[
                &[4, 0x80, 0, 0, 1],
                &junk[..1],
                &[0xFF, 0xFF, 0, 0x7D, 0, 0],
            ],
        );
        // All of one kind, so three bytes describe them.
        let kinds = [&[0, 0x80 | sites.len() as u8, 1], &junk[..1]].concat();
        let list = sites.concat();
        let count = (sites.len() as u32).to_le_bytes();
        let size = ((kinds.len() + list.len()) as u32).to_le_bytes();
        [&head[..], &picture, &count, &size, &kinds, &list].concat()
    }

    fn label(text: &[u8; 5], junk: &[u8]) -> Vec<u8> {
        let label = structure(
            [0, 2],
            &(1u32 << 3 | 1 << 5).to_le_bytes(),
            &[&[5, 0, 0, 0x80], text, &junk[..3], &[2; 8]],
        );
        let font = structure(
            [0, 2],
            &1u32.to_le_bytes(),
            &[&[6, 0, 0, 0x80], b"Tahoma", &junk[..2]],
        );
        [label, font].concat()
    }

    /// A form with a label, a control of another maker and a frame with a label in it.
    fn frx(text: &[u8; 5], junk: &[u8]) -> Vec<u8> {
        let first = label(text, junk);
        let foreign = [b"!C4\x12", junk].concat();
        let sites = [
            site(b"Label1", junk, 1, 21, first.len() as u8, 0x33),
            site(b"Tree_1", junk, 2, 0xFF, foreign.len() as u8, 0x33),
            site(b"Frame1", junk, 3, 14, 0, 0x23),
        ];
        // The class of the foreign control is an index above 0x7FFF.
        let mut outer = form(&sites, junk);
        let class = outer.windows(6).position(|part| part == b"Tree_1").unwrap() - 3;
        outer[class] = 0x80;

        let inner = label(b"Inner", junk);
        let mut file =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))
                .unwrap();
        let mut add = |path: &str, content: &[u8]| {
            let mut stream = file.create_stream(path).unwrap();
            stream.write_all(content).unwrap();
        };
        add("/f", &outer);
        add("/o", &[first, foreign].concat());
        file.create_storage("/i03").unwrap();
        let mut add = |path: &str, content: &[u8]| {
            let mut stream = file.create_stream(path).unwrap();
            stream.write_all(content).unwrap();
        };
        let site = site(b"Label2", junk, 1, 21, inner.len() as u8, 0x33);
        add("/i03/f", &form(&[site], junk));
        add("/i03/o", &inner);
        let time = std::time::UNIX_EPOCH + std::time::Duration::from_secs(junk[0].into());
        file.set_modified_time("/i03", time).unwrap();
        file.flush().unwrap();
        [
            &b"LB"[..],
            &[0; HEADER_SIZE - 2],
            &file.into_inner().into_inner(),
        ]
        .concat()
    }

    #[test]
    fn two_exports_of_one_form_become_equal() {
        let clean = normalize(&frx(b"Hello", &[0; 4])).unwrap();
        for junk in [b"Buag", b"e -n"] {
            let written = frx(b"Hello", junk);
            let normalized = normalize(&written).unwrap();
            let differences: Vec<_> = (0..clean.len())
                .filter(|place| clean[*place] != normalized[*place])
                .collect();
            // What the foreign control keeps is its own.
            assert_eq!(differences.len(), junk.len());
            assert_eq!(normalized[differences[0]..][..4], junk[..]);
            assert_eq!(normalize(&normalized).unwrap(), normalized);
        }
        assert_ne!(normalize(&frx(b"World", &[0; 4])).unwrap(), clean);
        for text in [&b"Hello\0\0\0"[..], b"Inner\0\0\0", b"Tahoma\0\0", b"GIF"] {
            assert!(clean.windows(text.len()).any(|part| part == text));
        }
    }

    #[test]
    fn a_file_that_is_not_understood_is_refused() {
        let good = frx(b"Hello", b"Buag");
        // The size of the first control, so that nothing after it is where it should be.
        let place = good.windows(6).position(|part| part == b"Label1").unwrap();
        let mut wrong = good.clone();
        wrong[place - 8] += 4;
        assert!(normalize(&wrong).is_err());
        assert!(normalize(b"").is_err());
        assert!(normalize(&good[HEADER_SIZE..]).is_err());
        // Whatever is damaged, it ends with an answer.
        for end in (0..good.len()).step_by(37) {
            let _ = normalize(&good[..end]);
        }
        for place in 0..good.len() {
            for value in [0, 0x7F, 0xFF] {
                let mut damaged = good.clone();
                damaged[place] = value;
                let _ = normalize(&damaged);
            }
        }
    }
}
