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
use std::io::Read;
use std::path::Path;

use anyhow::{Context, Result};
use quick_xml::Reader;
use quick_xml::events::Event;
use zip::ZipArchive;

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
}

impl WorkbookParts {
    pub fn pivot_ranges_for(&self, sheet_name: &str) -> Vec<String> {
        self.pivot_ranges
            .get(sheet_name)
            .cloned()
            .unwrap_or_default()
    }
}

pub fn read(workbook_path: &Path) -> Result<WorkbookParts> {
    let file = File::open(workbook_path)
        .with_context(|| format!("Failed to open {}", workbook_path.display()))?;
    let mut archive = ZipArchive::new(file)
        .with_context(|| format!("Not a readable xlsx package: {}", workbook_path.display()))?;

    let relationships: HashMap<String, String> =
        read_relationships(&mut archive, "xl/_rels/workbook.xml.rels")?
            .into_iter()
            .collect();
    let workbook_xml =
        read_entry(&mut archive, "xl/workbook.xml")?.context("Package has no xl/workbook.xml")?;
    let index = parse_workbook(&workbook_xml)?;

    let empty_shared_strings = match read_entry(&mut archive, "xl/sharedStrings.xml")? {
        Some(xml) => parse_empty_shared_strings(&xml)?,
        None => HashSet::new(),
    };

    let mut parts = WorkbookParts {
        defined_names: index.defined_names,
        ..Default::default()
    };

    for (sheet_name, relationship_id) in index.sheets {
        let Some(target) = relationships.get(&relationship_id) else {
            continue;
        };
        let sheet_path = resolve_target("xl", target);

        if !empty_shared_strings.is_empty()
            && let Some(sheet_xml) = read_entry(&mut archive, &sheet_path)?
        {
            let cells = parse_empty_string_cells(&sheet_xml, &empty_shared_strings)?;
            if !cells.is_empty() {
                parts.empty_string_cells.insert(sheet_name.clone(), cells);
            }
        }

        let ranges = read_pivot_ranges(&mut archive, &sheet_path)?;
        if !ranges.is_empty() {
            parts.pivot_ranges.insert(sheet_name, ranges);
        }
    }

    Ok(parts)
}

/// Reads to the end and deducts the size from `remaining`, or refuses when that is not
/// enough: a few kilobytes of zip can unpack to gigabytes.
#[cfg(any(not(windows), test))]
pub(crate) fn read_limited(source: impl Read, remaining: &mut u64) -> Result<Vec<u8>> {
    let mut contents = Vec::new();
    source.take(*remaining + 1).read_to_end(&mut contents)?;
    *remaining = remaining
        .checked_sub(contents.len() as u64)
        .context("it is larger than any workbook needs")?;
    Ok(contents)
}

/// Reads a zip entry, returning `None` when the package does not contain it.
fn read_entry(archive: &mut ZipArchive<File>, name: &str) -> Result<Option<String>> {
    let mut entry = match archive.by_name(name) {
        Ok(entry) => entry,
        Err(_) => return Ok(None),
    };

    let mut contents = String::new();
    entry
        .read_to_string(&mut contents)
        .with_context(|| format!("Failed to read {name} from the package"))?;
    Ok(Some(contents))
}

/// Relationship id and target pairs for one `.rels` part, in document order.
///
/// Order matters: openpyxl lists a sheet's pivot tables in the order its
/// relationships appear, so keeping it is what makes the two snapshots agree.
fn read_relationships(archive: &mut ZipArchive<File>, name: &str) -> Result<Vec<(String, String)>> {
    let Some(xml) = read_entry(archive, name)? else {
        return Ok(Vec::new());
    };

    let mut relationships = Vec::new();
    let mut reader = Reader::from_str(&xml);

    loop {
        match reader.read_event()? {
            Event::Empty(element) | Event::Start(element)
                if element.local_name().as_ref() == b"Relationship" =>
            {
                let id = attribute(&element, b"Id")?;
                let target = attribute(&element, b"Target")?;
                if let (Some(id), Some(target)) = (id, target) {
                    relationships.push((id, target));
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
fn read_pivot_ranges(archive: &mut ZipArchive<File>, sheet_path: &str) -> Result<Vec<String>> {
    let Some((directory, file_name)) = sheet_path.rsplit_once('/') else {
        return Ok(Vec::new());
    };
    let rels_path = format!("{directory}/_rels/{file_name}.rels");

    // Kept in relationship order, which is the order openpyxl reports pivots in.
    let pivot_paths: Vec<String> = read_relationships(archive, &rels_path)?
        .into_iter()
        .map(|(_, target)| target)
        .filter(|target| target.contains("pivotTable"))
        .map(|target| resolve_target(directory, &target))
        .collect();

    let mut ranges = Vec::new();
    for pivot_path in pivot_paths {
        if let Some(xml) = read_entry(archive, &pivot_path)?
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

/// Resolves a relationship target against the part's own directory.
fn resolve_target(base_directory: &str, target: &str) -> String {
    let target = target.trim_start_matches('/');

    if let Some(rest) = target.strip_prefix("../") {
        // Targets are relative to the .rels file's parent, one level up from `_rels`.
        let parent = base_directory.rsplit_once('/').map_or("", |(head, _)| head);
        return if parent.is_empty() {
            rest.to_string()
        } else {
            format!("{parent}/{rest}")
        };
    }

    format!("{base_directory}/{target}")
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
            resolve_target("xl", "/xl/workbook.xml"),
            "xl/xl/workbook.xml"
        );
    }
}
