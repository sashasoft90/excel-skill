//! One worksheet part: the settings as a tree, the cells as a stream, because there can be
//! millions of them.

use anyhow::{Context, Result};
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

use crate::package::{Package, Relationship, attribute};
use crate::ranges::{Position, parse_cell};
use crate::xml::{self, Node};

pub struct Sheet {
    /// Everything but the cells.
    pub root: Node,
    pub relationships: Vec<Relationship>,
    pub rows: Vec<Row>,
    pub cells: Vec<Cell>,
}

pub struct Row {
    pub number: u32,
    pub hidden: bool,
}

pub struct Cell {
    pub position: Position,
    pub style: usize,
}

impl Sheet {
    pub fn read(package: &mut Package, part: &str) -> Result<Option<Self>> {
        let Some(text) = package.text(part)? else {
            return Ok(None);
        };
        let damaged = || format!("{part} is damaged");
        let root = xml::parse(&text, &["sheetData"]).with_context(damaged)?;
        let (rows, cells) = read_cells(&text).with_context(damaged)?;
        Ok(Some(Self {
            root,
            relationships: package.relationships(part)?,
            rows,
            cells,
        }))
    }

    pub fn relationship(&self, id: Option<&str>) -> Option<&Relationship> {
        find_relationship(&self.relationships, id)
    }

    /// The parts of one kind that belong to this sheet.
    pub fn parts(&self, kind: &str) -> Vec<String> {
        self.relationships
            .iter()
            .filter(|relationship| relationship.kind == kind && !relationship.is_external)
            .map(|relationship| relationship.target.clone())
            .collect()
    }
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

fn read_cells(xml: &str) -> Result<(Vec<Row>, Vec<Cell>)> {
    let mut rows: Vec<Row> = Vec::new();
    let mut cells: Vec<Cell> = Vec::new();
    let mut reader = Reader::from_str(xml);
    let mut row = 0;
    let mut column = 0;

    loop {
        match reader.read_event()? {
            Event::Start(element) | Event::Empty(element) => match element.local_name().as_ref() {
                b"row" => {
                    // Without a number it is the row after the last one.
                    row = number(&element, b"r")?.unwrap_or(row + 1);
                    column = 0;
                    rows.push(Row {
                        number: row,
                        hidden: is_set(&element, b"hidden")?,
                    });
                }
                b"c" => {
                    let position = attribute(&element, b"r")?
                        .as_deref()
                        .and_then(parse_cell)
                        .unwrap_or((row, column + 1));
                    column = position.1;
                    cells.push(Cell {
                        position,
                        style: number(&element, b"s")?.unwrap_or(0) as usize,
                    });
                }
                _ => {}
            },
            Event::End(element) if element.local_name().as_ref() == b"sheetData" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok((rows, cells))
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
    use super::read_cells;

    #[test]
    fn cells_without_coordinates_are_counted() {
        let xml = r#"<worksheet><sheetData><row><c/><c s="3"/></row><row r="7" hidden="1"><c r="D7"/><c/></row></sheetData><c/></worksheet>"#;
        let (rows, cells) = read_cells(xml).unwrap();
        assert_eq!(
            (rows[0].number, rows[1].number, rows[1].hidden),
            (1, 7, true)
        );
        let positions: Vec<_> = cells.iter().map(|cell| cell.position).collect();
        assert_eq!(positions, [(1, 1), (1, 2), (7, 4), (7, 5)]);
        assert_eq!(cells[1].style, 3);
    }
}
