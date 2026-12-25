//! Reads the parts of an .xlsx/.xlsm package that `umya-spreadsheet` does not expose.
//!
//! Three gaps make umya alone insufficient for a faithful snapshot:
//!
//! - `DefinedName` keeps only the name, address, scope and hidden flag, dropping
//!   `comment`, `xlm`, `function` and the rest — and it rewrites the address, so the
//!   formula no longer matches what Excel wrote.
//! - `Worksheet::get_pivot_tables()` is `pub(crate)`, so pivot ranges are unreachable.
//! - A cell holding an empty shared string decays to a blank cell, which silently
//!   drops values and shifts every later value in a table column.
//!
//! Everything here reads the package directly rather than going through umya.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::fs::File;
use std::io::{Cursor, Read};
use std::path::Path;

use anyhow::{Context, Result};
use quick_xml::Reader;
use quick_xml::events::Event;
use zip::{ZipArchive, ZipWriter};

/// A defined name with the full attribute set `xl/workbook.xml` declares.
#[derive(Default)]
pub struct RawDefinedName {
    pub name: String,
    /// Index of the worksheet this name is scoped to; absent means workbook scope.
    pub local_sheet_id: Option<usize>,
    /// The formula exactly as stored, so it matches openpyxl's `attr_text`.
    pub formula: String,
    pub comment: Option<String>,
    pub description: Option<String>,
    pub hidden: bool,
    pub function: bool,
    pub vb_procedure: bool,
    pub xlm: bool,
    pub workbook_parameter: bool,
}

/// What the package yields that umya cannot.
#[derive(Default)]
pub struct WorkbookParts {
    pub defined_names: Vec<RawDefinedName>,
    /// Pivot table `location` refs, keyed by worksheet name.
    pub pivot_ranges: BTreeMap<String, Vec<String>>,
    /// Coordinates of cells holding an empty string, keyed by worksheet name.
    pub empty_string_cells: BTreeMap<String, HashSet<String>>,
    /// The part each worksheet is stored in, keyed by worksheet name.
    pub sheet_parts: BTreeMap<String, String>,
}

impl WorkbookParts {
    pub fn pivot_ranges_for(&self, sheet_name: &str) -> Vec<String> {
        self.pivot_ranges
            .get(sheet_name)
            .cloned()
            .unwrap_or_default()
    }
}

pub const WORKBOOK_PART: &str = "xl/workbook.xml";

pub fn read(package: &mut Package) -> Result<WorkbookParts> {
    let workbook_xml = package
        .text(WORKBOOK_PART)?
        .context("Package has no xl/workbook.xml")?;
    let index = parse_workbook(&workbook_xml).map_err(xml::without_content)?;
    let relationships: HashMap<String, String> = package
        .relationships(WORKBOOK_PART)?
        .into_iter()
        .map(|relationship| (relationship.id, relationship.target))
        .collect();

    let empty_shared_strings = match package.text("xl/sharedStrings.xml")? {
        Some(xml) => parse_empty_shared_strings(&xml)?,
        None => HashSet::new(),
    };

    let mut parts = WorkbookParts {
        defined_names: index.defined_names,
        ..Default::default()
    };

    for (sheet_name, relationship_id) in index.sheets {
        let Some(sheet_path) = relationships.get(&relationship_id) else {
            continue;
        };

        if !empty_shared_strings.is_empty()
            && let Some(sheet_xml) = package.text(sheet_path)?
        {
            let cells = parse_empty_string_cells(&sheet_xml, &empty_shared_strings)
                .map_err(xml::without_content)?;
            if !cells.is_empty() {
                parts.empty_string_cells.insert(sheet_name.clone(), cells);
            }
        }

        let ranges = read_pivot_ranges(package, sheet_path)?;
        if !ranges.is_empty() {
            parts.pivot_ranges.insert(sheet_name.clone(), ranges);
        }
        parts.sheet_parts.insert(sheet_name, sheet_path.clone());
    }

    Ok(parts)
}

/// Reads to the end and deducts the size from `remaining`, or refuses when that is not
/// enough: a few kilobytes of zip can unpack to gigabytes.
pub(crate) fn read_limited(source: impl Read, remaining: &mut u64) -> Result<Vec<u8>> {
    let mut contents = Vec::new();
    source.take(*remaining + 1).read_to_end(&mut contents)?;
    *remaining = remaining
        .checked_sub(contents.len() as u64)
        .context("it is larger than any workbook needs")?;
    Ok(contents)
}

/// For one part. Sheets with millions of cells stay below it.
use crate::xml;

const PART_LIMIT: u64 = 4 << 30;

/// The files inside a workbook, and how they refer to each other.
pub struct Package {
    archive: ZipArchive<File>,
    /// By lower-case name: part names ignore case, a zip archive does not.
    entries: HashMap<String, usize>,
}

/// One line of a `.rels` part.
pub struct Relationship {
    pub id: String,
    /// The last word of its type, such as `hyperlink` or `drawing`.
    pub kind: String,
    /// The name of a part, or an address outside the workbook.
    pub target: String,
    pub is_external: bool,
}

impl Package {
    pub fn open(workbook_path: &Path) -> Result<Self> {
        let file = File::open(workbook_path)
            .with_context(|| format!("Failed to open {}", workbook_path.display()))?;
        let archive = ZipArchive::new(file)
            .with_context(|| format!("Not a readable xlsx package: {}", workbook_path.display()))?;
        let mut entries = HashMap::new();
        for index in 0..archive.len() {
            if let Some(name) = archive.name_for_index(index) {
                entries.insert(name.to_lowercase(), index);
            }
        }
        Ok(Self { archive, entries })
    }

    /// Reads a part, or returns `None` when the package does not contain it.
    pub fn bytes(&mut self, name: &str) -> Result<Option<Vec<u8>>> {
        let Some(index) = self.entries.get(&name.to_lowercase()) else {
            return Ok(None);
        };
        let entry = self
            .archive
            .by_index(*index)
            .with_context(|| format!("Failed to read {name} from the package"))?;
        read_limited(entry, &mut { PART_LIMIT })
            .map(Some)
            .with_context(|| format!("Failed to read {name} from the package"))
    }

    /// The names of all parts, in the order of the archive.
    pub fn names(&self) -> Vec<String> {
        self.archive.file_names().map(str::to_string).collect()
    }

    /// Copies a part into another archive as it is, still compressed.
    pub fn copy_to(&mut self, name: &str, target: &mut ZipWriter<Cursor<Vec<u8>>>) -> Result<()> {
        if let Some(index) = self.entries.get(&name.to_lowercase()) {
            let entry = self.archive.by_index_raw(*index)?;
            target.raw_copy_file(entry)?;
        }
        Ok(())
    }

    /// The checksum the zip archive keeps of a part.
    pub fn checksum(&mut self, name: &str) -> Option<u32> {
        let index = *self.entries.get(&name.to_lowercase())?;
        self.archive.by_index(index).ok().map(|entry| entry.crc32())
    }

    pub fn text(&mut self, name: &str) -> Result<Option<String>> {
        let bytes = self.bytes(name)?;
        // Decodes UTF-16 too when a byte order mark says so.
        Ok(bytes.map(|bytes| encoding_rs::UTF_8.decode(&bytes).0.into_owned()))
    }

    /// What the relationships of a part point to, in document order.
    ///
    /// Order matters: openpyxl lists a sheet's pivot tables in the order its
    /// relationships appear, so keeping it is what makes the two snapshots agree.
    pub fn relationships(&mut self, part: &str) -> Result<Vec<Relationship>> {
        let directory = part.rsplit_once('/').map_or("", |(directory, _)| directory);
        let name = relationships_part(part);
        let Some(xml) = self.text(&name)? else {
            return Ok(Vec::new());
        };
        parse_relationships(&xml, directory)
            .map_err(xml::without_content)
            .with_context(|| format!("{name} is damaged"))
    }
}

/// Where the relationships of a part are; of the package itself for an empty name.
pub fn relationships_part(part: &str) -> String {
    match part.rsplit_once('/') {
        Some((directory, file_name)) => format!("{directory}/_rels/{file_name}.rels"),
        None => format!("_rels/{part}.rels"),
    }
}

fn parse_relationships(xml: &str, directory: &str) -> Result<Vec<Relationship>> {
    let mut relationships = Vec::new();
    let mut reader = Reader::from_str(xml);

    loop {
        match reader.read_event()? {
            Event::Empty(element) | Event::Start(element)
                if element.local_name().as_ref() == b"Relationship" =>
            {
                let id = attribute(&element, b"Id")?;
                let target = attribute(&element, b"Target")?;
                let kind = attribute(&element, b"Type")?.unwrap_or_default();
                let mode = attribute(&element, b"TargetMode")?;
                if let (Some(id), Some(target)) = (id, target) {
                    let is_external = mode.is_some_and(|mode| mode == "External");
                    relationships.push(Relationship {
                        id,
                        kind: kind.rsplit('/').next().unwrap_or_default().to_string(),
                        target: match is_external {
                            true => target,
                            false => resolve_target(directory, &target),
                        },
                        is_external,
                    });
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(relationships)
}

/// What `xl/workbook.xml` contributes.
#[derive(Default)]
struct WorkbookIndex {
    /// Worksheets in workbook order, as (sheet name, relationship id).
    sheets: Vec<(String, String)>,
    defined_names: Vec<RawDefinedName>,
}

fn parse_workbook(xml: &str) -> Result<WorkbookIndex> {
    let mut sheets = Vec::new();
    let mut defined_names = Vec::new();
    let mut reader = Reader::from_str(xml);
    // A definedName carries its formula as element text, so the current one stays
    // open until its end tag.
    let mut pending: Option<RawDefinedName> = None;

    loop {
        match reader.read_event()? {
            Event::Empty(element) => match element.local_name().as_ref() {
                b"sheet" => push_sheet(&element, &mut sheets)?,
                // A self-closing definedName carries no formula text.
                b"definedName" => defined_names.push(parse_defined_name(&element)?),
                _ => {}
            },
            Event::Start(element) => match element.local_name().as_ref() {
                b"sheet" => push_sheet(&element, &mut sheets)?,
                b"definedName" => pending = Some(parse_defined_name(&element)?),
                _ => {}
            },
            Event::Text(text) => {
                if let Some(defined_name) = pending.as_mut() {
                    defined_name.formula.push_str(&text.unescape()?);
                }
            }
            Event::End(element) if element.local_name().as_ref() == b"definedName" => {
                if let Some(defined_name) = pending.take() {
                    defined_names.push(defined_name);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(WorkbookIndex {
        sheets,
        defined_names,
    })
}

fn push_sheet(
    element: &quick_xml::events::BytesStart,
    sheets: &mut Vec<(String, String)>,
) -> Result<()> {
    let name = attribute(element, b"name")?;
    // r:id, whose local name is just "id".
    let relationship_id = attribute(element, b"id")?;

    if let (Some(name), Some(relationship_id)) = (name, relationship_id) {
        sheets.push((name, relationship_id));
    }

    Ok(())
}

fn parse_defined_name(element: &quick_xml::events::BytesStart) -> Result<RawDefinedName> {
    Ok(RawDefinedName {
        name: attribute(element, b"name")?.unwrap_or_default(),
        local_sheet_id: attribute(element, b"localSheetId")?.and_then(|value| value.parse().ok()),
        formula: String::new(),
        comment: attribute(element, b"comment")?,
        description: attribute(element, b"description")?,
        hidden: flag(element, b"hidden")?,
        function: flag(element, b"function")?,
        vb_procedure: flag(element, b"vbProcedure")?,
        xlm: flag(element, b"xlm")?,
        workbook_parameter: flag(element, b"workbookParameter")?,
    })
}

/// Indices in the shared string table whose text is empty.
///
/// These are the entries umya turns into blank cells. An `<si>` with no text at all
/// counts as empty, which is how Excel stores `""`.
fn parse_empty_shared_strings(xml: &str) -> Result<HashSet<usize>> {
    let mut empty = HashSet::new();
    let mut reader = Reader::from_str(xml);
    let mut index = 0usize;
    let mut inside_item = false;
    let mut text_length = 0usize;

    loop {
        match reader.read_event()? {
            Event::Start(element) if element.local_name().as_ref() == b"si" => {
                inside_item = true;
                text_length = 0;
            }
            Event::Empty(element) if element.local_name().as_ref() == b"si" => {
                empty.insert(index);
                index += 1;
            }
            Event::Text(text) if inside_item => text_length += text.unescape()?.len(),
            Event::End(element) if element.local_name().as_ref() == b"si" => {
                if text_length == 0 {
                    empty.insert(index);
                }
                inside_item = false;
                index += 1;
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(empty)
}

/// Coordinates of the cells on one sheet that point at an empty shared string.
fn parse_empty_string_cells(
    xml: &str,
    empty_shared_strings: &HashSet<usize>,
) -> Result<HashSet<String>> {
    let mut cells = HashSet::new();
    let mut reader = Reader::from_str(xml);
    let mut coordinate = String::new();
    let mut is_shared_string = false;
    let mut in_value = false;

    loop {
        match reader.read_event()? {
            Event::Start(element) | Event::Empty(element) => match element.local_name().as_ref() {
                b"c" => {
                    coordinate = attribute(&element, b"r")?.unwrap_or_default();
                    is_shared_string = attribute(&element, b"t")?.as_deref() == Some("s");
                }
                b"v" => in_value = true,
                _ => {}
            },
            Event::Text(text) if in_value && is_shared_string => {
                if let Ok(index) = text.unescape()?.trim().parse::<usize>()
                    && empty_shared_strings.contains(&index)
                    && !coordinate.is_empty()
                {
                    cells.insert(coordinate.clone());
                }
            }
            Event::End(element) if element.local_name().as_ref() == b"v" => in_value = false,
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(cells)
}

/// The `location` ref of every pivot table anchored on one worksheet.
fn read_pivot_ranges(package: &mut Package, sheet_path: &str) -> Result<Vec<String>> {
    let mut ranges = Vec::new();
    // Kept in relationship order, which is the order openpyxl reports pivots in.
    for relationship in package.relationships(sheet_path)? {
        if relationship.kind == "pivotTable"
            && let Some(xml) = package.text(&relationship.target)?
            && let Some(reference) = parse_pivot_location(&xml)?
        {
            ranges.push(reference);
        }
    }

    Ok(ranges)
}

fn parse_pivot_location(xml: &str) -> Result<Option<String>> {
    let mut reader = Reader::from_str(xml);

    loop {
        match reader.read_event()? {
            Event::Empty(element) | Event::Start(element)
                if element.local_name().as_ref() == b"location" =>
            {
                return attribute(&element, b"ref");
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(None)
}

/// Resolves a relationship target against the directory of the part that names it.
fn resolve_target(base_directory: &str, target: &str) -> String {
    let mut segments: Vec<&str> = match target.starts_with('/') {
        true => Vec::new(),
        false => base_directory.split('/').collect(),
    };
    for segment in target.split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop();
            }
            _ => segments.push(segment),
        }
    }
    segments.retain(|segment| !segment.is_empty());
    segments.join("/")
}

pub(crate) fn attribute(
    element: &quick_xml::events::BytesStart,
    name: &[u8],
) -> Result<Option<String>> {
    for attribute in element.attributes() {
        let attribute = attribute?;
        if attribute.key.local_name().as_ref() == name {
            return Ok(Some(attribute.unescape_value()?.into_owned()));
        }
    }
    Ok(None)
}

/// Reads an OOXML boolean attribute, where absent means false.
fn flag(element: &quick_xml::events::BytesStart, name: &[u8]) -> Result<bool> {
    Ok(matches!(
        attribute(element, name)?.as_deref(),
        Some("1" | "true")
    ))
}

#[cfg(test)]
mod tests {
    use super::{parse_empty_shared_strings, parse_workbook, read_limited, resolve_target};

    #[test]
    fn defined_names_keep_every_attribute() {
        let xml = r#"<workbook><definedNames>
            <definedName name="TaxRate" hidden="1" xlm="1">19</definedName>
            <definedName name="Scoped" localSheetId="2">Data!$A$1</definedName>
        </definedNames></workbook>"#;
        let names = parse_workbook(xml).unwrap().defined_names;

        assert_eq!(names.len(), 2);
        assert_eq!(names[0].name, "TaxRate");
        assert_eq!(names[0].formula, "19");
        assert!(names[0].hidden && names[0].xlm);
        assert_eq!(names[0].local_sheet_id, None);
        assert_eq!(names[1].local_sheet_id, Some(2));
        assert_eq!(names[1].formula, "Data!$A$1");
        assert!(!names[1].hidden);
    }

    #[test]
    fn reading_stops_at_the_limit() {
        let mut remaining = 15;
        assert_eq!(
            read_limited(&[7u8; 10][..], &mut remaining).unwrap(),
            [7; 10]
        );
        assert_eq!(remaining, 5);
        assert!(read_limited(&[7u8; 10][..], &mut remaining).is_err());
        assert!(read_limited(std::io::repeat(0), &mut remaining).is_err());
    }

    #[test]
    fn sheets_are_read_in_order() {
        let xml = r#"<workbook><sheets>
            <sheet name="First" sheetId="1" r:id="rId1"/>
            <sheet name="Second" sheetId="2" r:id="rId2"/>
        </sheets></workbook>"#;
        let sheets = parse_workbook(xml).unwrap().sheets;
        assert_eq!(
            sheets,
            vec![
                ("First".to_string(), "rId1".to_string()),
                ("Second".to_string(), "rId2".to_string()),
            ]
        );
    }

    #[test]
    fn empty_shared_strings_are_indexed() {
        let xml = r#"<sst><si><t>text</t></si><si><t></t></si><si/><si><t>more</t></si></sst>"#;
        let empty = parse_empty_shared_strings(xml).unwrap();
        assert!(!empty.contains(&0));
        assert!(empty.contains(&1));
        assert!(empty.contains(&2));
        assert!(!empty.contains(&3));
    }

    #[test]
    fn relationship_targets_resolve() {
        assert_eq!(
            resolve_target("xl", "worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
        // A sheet's own rels live in xl/worksheets/_rels, so `../` climbs to xl/.
        assert_eq!(
            resolve_target("xl/worksheets", "../pivotTables/pivotTable1.xml"),
            "xl/pivotTables/pivotTable1.xml"
        );
        assert_eq!(
            resolve_target("xl", "/xl/worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
    }
}
