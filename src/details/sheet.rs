//! One worksheet part: the settings as a tree, the cells as a stream, because there can be
//! millions of them.

use std::collections::{BTreeMap, HashMap};

use anyhow::{Context, Result};
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

use super::cells::TextNote;
use crate::package::{Package, Relationship, attribute};
use crate::ranges::{Position, parse_cell};
use crate::xml::{self, Node};

pub struct Sheet {
    /// Everything but the cells.
    pub root: Node,
    relationships: Vec<Relationship>,
    /// Where each id is in the list; there can be thousands of links.
    relationship_ids: HashMap<String, usize>,
    pub rows: Vec<Row>,
    pub cells: Vec<Cell>,
    /// Formulas that are more than the formula of one cell.
    pub formulas: Vec<Formula>,
    /// Texts that need an explanation, from top to bottom.
    pub notes: Vec<(Position, TextNote)>,
}

pub struct Row {
    pub number: u32,
    pub hidden: bool,
    /// What the cells of the row look like that are not in the file.
    pub style: Option<usize>,
}

pub struct Formula {
    pub position: Position,
    pub range: String,
    pub kind: FormulaKind,
}

pub enum FormulaKind {
    Array,
    DynamicArray,
    DataTable { inputs: Vec<String> },
}

pub struct Cell {
    pub position: Position,
    pub style: usize,
}

impl Sheet {
    pub fn read(
        package: &mut Package,
        part: &str,
        shared_strings: &BTreeMap<usize, TextNote>,
    ) -> Result<Option<Self>> {
        let Some(text) = package.text(part)? else {
            return Ok(None);
        };
        let damaged = || format!("{part} is damaged");
        let root = xml::parse(&text, &["sheetData"]).with_context(damaged)?;
        let relationships = package.relationships(part)?;
        let mut sheet = Self {
            root,
            relationship_ids: relationships
                .iter()
                .enumerate()
                .map(|(index, relationship)| (relationship.id.clone(), index))
                .collect(),
            relationships,
            rows: Vec::new(),
            cells: Vec::new(),
            formulas: Vec::new(),
            notes: Vec::new(),
        };
        sheet
            .read_cells(&text, shared_strings)
            .map_err(xml::without_content)
            .with_context(damaged)?;
        Ok(Some(sheet))
    }

    pub fn relationship(&self, id: Option<&str>) -> Option<&Relationship> {
        self.relationships.get(*self.relationship_ids.get(id?)?)
    }

    /// The parts of one kind that belong to this sheet.
    pub fn parts(&self, kind: &str) -> Vec<String> {
        self.relationships
            .iter()
            .filter(|relationship| relationship.kind == kind && !relationship.is_external)
            .map(|relationship| relationship.target.clone())
            .collect()
    }

    fn read_cells(&mut self, xml: &str, shared: &BTreeMap<usize, TextNote>) -> Result<()> {
        let mut reader = Reader::from_str(xml);
        reader.config_mut().expand_empty_elements = true;
        let mut position = (0, 0);
        let mut kind = TextKind::None;
        let mut is_dynamic = false;
        let mut text = String::new();
        // Inside a `v` or `t` that holds the text of a cell.
        let mut in_text = false;

        loop {
            match reader.read_event()? {
                Event::Start(element) => match element.local_name().as_ref() {
                    b"row" => {
                        // Without a number it is the row after the last one.
                        position = (number(&element, b"r")?.unwrap_or(position.0 + 1), 0);
                        let has_style = is_set(&element, b"customFormat")?;
                        let style = number(&element, b"s")?.map(|style| style as usize);
                        self.rows.push(Row {
                            number: position.0,
                            hidden: is_set(&element, b"hidden")?,
                            style: style.filter(|_| has_style),
                        });
                    }
                    b"c" => {
                        position = attribute(&element, b"r")?
                            .as_deref()
                            .and_then(parse_cell)
                            .unwrap_or((position.0, position.1 + 1));
                        self.cells.push(Cell {
                            position,
                            style: number(&element, b"s")?.unwrap_or(0) as usize,
                        });
                        kind = match attribute(&element, b"t")?.as_deref() {
                            Some("s") => TextKind::Shared,
                            Some("inlineStr") => TextKind::Inline,
                            _ => TextKind::None,
                        };
                        is_dynamic = attribute(&element, b"cm")?.is_some_and(|index| index != "0");
                        text.clear();
                    }
                    b"f" => {
                        // The text of a formula is its result.
                        kind = TextKind::None;
                        self.read_formula(&element, position, is_dynamic)?;
                    }
                    b"v" => in_text = kind == TextKind::Shared,
                    b"t" => in_text = kind == TextKind::Inline,
                    b"rPh" => {
                        reader.read_to_end(element.name())?;
                    }
                    _ => {}
                },
                Event::Text(part) if in_text => text.push_str(&part.unescape()?),
                Event::CData(part) if in_text => text.push_str(&String::from_utf8_lossy(&part)),
                Event::End(element) => match element.local_name().as_ref() {
                    b"v" | b"t" => in_text = false,
                    b"c" => {
                        let note = match kind {
                            TextKind::Shared => text
                                .trim()
                                .parse()
                                .ok()
                                .and_then(|index: usize| shared.get(&index).cloned()),
                            TextKind::Inline => Some(TextNote::of(&text)),
                            TextKind::None => None,
                        };
                        self.notes.extend(note.map(|note| (position, note)));
                        kind = TextKind::None;
                    }
                    b"sheetData" => break,
                    _ => {}
                },
                Event::Eof => break,
                _ => {}
            }
        }
        Ok(())
    }

    fn read_formula(
        &mut self,
        element: &BytesStart,
        position: Position,
        is_dynamic: bool,
    ) -> Result<()> {
        let kind = match attribute(element, b"t")?.as_deref() {
            Some("array") if is_dynamic => FormulaKind::DynamicArray,
            Some("array") => FormulaKind::Array,
            Some("dataTable") => FormulaKind::DataTable {
                inputs: {
                    // With two the first is always that of the row.
                    let is_row = is_set(element, b"dt2D")? || is_set(element, b"dtr")?;
                    let first = if is_row { "row" } else { "column" };
                    [
                        (first, attribute(element, b"r1")?),
                        ("column", attribute(element, b"r2")?),
                    ]
                    .into_iter()
                    .filter_map(|(kind, cell)| Some(format!("{kind}: {}", cell?)))
                    .collect()
                },
            },
            _ => return Ok(()),
        };
        self.formulas.push(Formula {
            position,
            range: attribute(element, b"ref")?.unwrap_or_default(),
            kind,
        });
        Ok(())
    }
}

/// Where the text of a cell is, if it holds one.
#[derive(Clone, Copy, PartialEq)]
enum TextKind {
    None,
    Shared,
    Inline,
}

pub fn find_relationship<'a>(
    relationships: &'a [Relationship],
    id: Option<&str>,
) -> Option<&'a Relationship> {
    let id = id?;
    relationships
        .iter()
        .find(|relationship| relationship.id == id)
}

fn number(element: &BytesStart, name: &[u8]) -> Result<Option<u32>> {
    let value = attribute(element, name)?.and_then(|value| value.trim().parse().ok());
    // Room for one more, as a damaged file may count to the end of the type.
    Ok(value.filter(|value| *value < u32::MAX / 2))
}

fn is_set(element: &BytesStart, name: &[u8]) -> Result<bool> {
    Ok(attribute(element, name)?.is_some_and(|value| xml::is_true(&value)))
}

#[cfg(test)]
mod tests {
    use super::{BTreeMap, Sheet};
    use crate::xml::Node;

    #[test]
    fn cells_without_coordinates_are_counted() {
        let xml = r#"<worksheet><sheetData><row><c/><c s="3"/></row><row r="7" hidden="1" s="2"><c r="D7"/>
            <c t="inlineStr"><is><t>=1</t></is></c><c t="s"><f t="array" ref="F7:F8"/><v>0</v></c></row></sheetData><c/></worksheet>"#;
        let mut sheet = Sheet {
            root: Node::default(),
            relationships: Vec::new(),
            relationship_ids: Default::default(),
            rows: Vec::new(),
            cells: Vec::new(),
            formulas: Vec::new(),
            notes: Vec::new(),
        };
        sheet.read_cells(xml, &BTreeMap::new()).unwrap();
        let rows = &sheet.rows;
        assert_eq!(
            (rows[0].number, rows[1].number, rows[1].hidden),
            (1, 7, true)
        );
        // The style of a row counts only together with customFormat.
        assert_eq!(rows[1].style, None);
        let positions: Vec<_> = sheet.cells.iter().map(|cell| cell.position).collect();
        assert_eq!(positions, [(1, 1), (1, 2), (7, 4), (7, 5), (7, 6)]);
        assert_eq!(sheet.cells[1].style, 3);
        assert_eq!(sheet.formulas[0].range, "F7:F8");
        assert_eq!(sheet.notes.len(), 1);
        assert_eq!(sheet.notes[0].0, (7, 5));
    }
}
