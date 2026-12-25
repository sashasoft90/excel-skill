//! `number_formats.json`, and `cells.json` for what `data.json` cannot tell apart: a text
//! that reads like a formula, an error or a date, and formulas entered as an array.

use std::collections::BTreeMap;
use std::sync::LazyLock;

use anyhow::{Context, Result};
use quick_xml::Reader;
use quick_xml::events::Event;
use regex::Regex;
use serde_json::{Map, Value};

use super::fields::Fields;
use super::layout::columns;
use super::sheet::{FormulaKind, Sheet};
use super::styles::{GENERAL, Styles};
use crate::package::{Package, WORKBOOK_PART};
use crate::ranges::{Position, column_ranges, compact, row_ranges, start_of};
use crate::xml::decode_escapes;

/// Dates and times as `data.json` writes them.
static DATE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"^(\d{4}-\d\d-\d\dT)?\d\d:\d\d:\d\d$").expect("valid date regex"));
static ERROR: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(r"^#(N/A|NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|UNKNOWN!|BUSY!|GETTING_DATA)$")
        .expect("valid error regex")
});

/// What a text could be taken for.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum Likeness {
    Number,
    Formula,
    Error,
    Date,
}

/// What matters about a text; most need nothing.
#[derive(Clone, Default, Debug, PartialEq)]
pub struct TextNote {
    pub likeness: Option<Likeness>,
    /// The exact text when it starts or ends with a space or line break.
    pub outer_space: Option<String>,
}

impl TextNote {
    pub fn of(text: &str) -> Self {
        let text = decode_escapes(text);
        let trimmed = text.trim();
        let is_number = || {
            let number = trimmed.replacen(',', ".", 1);
            number.bytes().any(|byte| byte.is_ascii_digit())
                && number
                    .bytes()
                    .all(|byte| byte.is_ascii_digit() || b"+-.eE".contains(&byte))
                && number.parse::<f64>().is_ok()
        };
        let likeness = if trimmed.len() > 1 && trimmed.starts_with('=') {
            Some(Likeness::Formula)
        } else if ERROR.is_match(trimmed) {
            Some(Likeness::Error)
        } else if DATE.is_match(trimmed) {
            Some(Likeness::Date)
        } else if is_number() {
            Some(Likeness::Number)
        } else {
            None
        };
        Self {
            likeness,
            outer_space: (trimmed.len() != text.len()).then_some(text),
        }
    }

    fn is_empty(&self) -> bool {
        self.likeness.is_none() && self.outer_space.is_none()
    }
}

/// The notes about the shared strings of a workbook, only for those that have one.
pub fn read_shared_strings(package: &mut Package) -> Result<BTreeMap<usize, TextNote>> {
    let part = package
        .relationships(WORKBOOK_PART)?
        .into_iter()
        .find(|relationship| relationship.kind == "sharedStrings" && !relationship.is_external);
    let Some(part) = part.map(|relationship| relationship.target) else {
        return Ok(BTreeMap::new());
    };
    let Some(xml) = package.text(&part)? else {
        return Ok(BTreeMap::new());
    };
    parse_shared_strings(&xml).with_context(|| format!("{part} is damaged"))
}

fn parse_shared_strings(xml: &str) -> Result<BTreeMap<usize, TextNote>> {
    let mut notes = BTreeMap::new();
    let mut reader = Reader::from_str(xml);
    reader.config_mut().expand_empty_elements = true;
    let mut index = 0;
    let mut text = String::new();
    let mut in_text = false;

    loop {
        match reader.read_event()? {
            Event::Start(element) => match element.local_name().as_ref() {
                b"si" => text.clear(),
                b"t" => in_text = true,
                // How a Japanese text is read.
                b"rPh" => {
                    reader.read_to_end(element.name())?;
                }
                _ => {}
            },
            Event::Text(part) if in_text => text.push_str(&part.unescape()?),
            Event::CData(part) if in_text => text.push_str(&String::from_utf8_lossy(&part)),
            Event::End(element) => match element.local_name().as_ref() {
                b"t" => in_text = false,
                b"si" => {
                    let note = TextNote::of(&text);
                    if !note.is_empty() {
                        notes.insert(index, note);
                    }
                    index += 1;
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(notes)
}

pub fn describe_cells(sheet: &Sheet) -> Option<Value> {
    let mut fields = Fields::default();

    let mut arrays: Vec<&str> = Vec::new();
    let mut dynamic: Vec<Position> = Vec::new();
    let mut tables: Vec<Value> = Vec::new();
    for formula in &sheet.formulas {
        match &formula.kind {
            FormulaKind::Array => arrays.push(&formula.range),
            // How far it spills depends on the values, so only its own cell counts.
            FormulaKind::DynamicArray => dynamic.push(formula.position),
            FormulaKind::DataTable { inputs } => {
                let mut table = Fields::default();
                table.set("range", formula.range.as_str());
                table.list("input_cells", inputs.clone());
                tables.push(table.into());
            }
        }
    }
    arrays.sort_by_key(|range| start_of(range));
    fields.list(
        "array_formulas",
        arrays.into_iter().map(str::to_string).collect(),
    );
    fields.list("dynamic_array_formulas", compact(dynamic));
    if !tables.is_empty() {
        fields.set("what_if_tables", tables);
    }

    for (key, likeness) in [
        ("text_that_looks_like_a_number", Likeness::Number),
        ("text_that_looks_like_a_formula", Likeness::Formula),
        ("text_that_looks_like_an_error", Likeness::Error),
        ("text_that_looks_like_a_date", Likeness::Date),
    ] {
        let cells = sheet
            .notes
            .iter()
            .filter(|(_, note)| note.likeness == Some(likeness))
            .map(|(position, _)| *position)
            .collect();
        fields.list(key, compact(cells));
    }

    let mut spaces = Map::new();
    for ((row, column), note) in &sheet.notes {
        if let Some(text) = &note.outer_space {
            let cell = crate::coordinate_from_numbers(*column, *row);
            spaces.insert(cell, text.as_str().into());
        }
    }
    if !spaces.is_empty() {
        fields.set("text_with_outer_spaces", spaces);
    }
    fields.into_option()
}

/// The cells of each number format. A whole row or column is listed once, and its cells
/// only where they differ from it.
pub fn describe_number_formats(sheet: &Sheet, styles: &Styles) -> Option<Value> {
    let mut lists: BTreeMap<&str, Vec<String>> = BTreeMap::new();

    let of_columns: Vec<((u32, u32), &str)> = columns(&sheet.root)
        .map(|(range, column)| {
            (
                range,
                styles.number_format(column.number("style").unwrap_or(0)),
            )
        })
        .collect();
    let mut by_format: BTreeMap<&str, Vec<(u32, u32)>> = BTreeMap::new();
    for (range, format) in &of_columns {
        by_format.entry(format).or_default().push(*range);
    }
    for (format, ranges) in by_format {
        lists
            .entry(format)
            .or_default()
            .extend(column_ranges(&ranges));
    }

    let mut of_rows: BTreeMap<u32, &str> = BTreeMap::new();
    let mut by_format: BTreeMap<&str, Vec<(u32, u32)>> = BTreeMap::new();
    for row in &sheet.rows {
        if let Some(style) = row.style {
            let format = styles.number_format(style);
            of_rows.insert(row.number, format);
            by_format
                .entry(format)
                .or_default()
                .push((row.number, row.number));
        }
    }
    for (format, ranges) in by_format {
        lists.entry(format).or_default().extend(row_ranges(&ranges));
    }
    // General says nothing about a whole row or column.
    lists.remove(GENERAL);

    let mut by_format: BTreeMap<&str, Vec<Position>> = BTreeMap::new();
    for cell in &sheet.cells {
        let (row, column) = cell.position;
        let of_column = || {
            of_columns
                .iter()
                .find(|((first, last), _)| (*first..=*last).contains(&column))
                .map(|(_, format)| *format)
        };
        let around = of_rows
            .get(&row)
            .copied()
            .or_else(of_column)
            .unwrap_or(GENERAL);
        let format = styles.number_format(cell.style);
        if format != around {
            by_format.entry(format).or_default().push(cell.position);
        }
    }
    for (format, cells) in by_format {
        lists.entry(format).or_default().extend(compact(cells));
    }

    let mut fields = Fields::default();
    for (format, ranges) in lists {
        fields.list(format, ranges);
    }
    fields.into_option()
}

#[cfg(test)]
mod tests {
    use super::{Likeness, TextNote, parse_shared_strings};

    #[test]
    fn texts_that_could_be_something_else_are_noticed() {
        let like = |text: &str| TextNote::of(text).likeness;
        for text in ["12", "-1.5", "1,5", "1e5", "00123", " 7 "] {
            assert_eq!(like(text), Some(Likeness::Number), "{text}");
        }
        for text in [
            "", "=", "e", "-", "inf", "NaN", "1.2.3", "A1", "TRUE", "#Hashtag", "12 %",
        ] {
            assert_eq!(like(text), None, "{text}");
        }
        assert_eq!(like("=A1"), Some(Likeness::Formula));
        assert_eq!(like("#N/A"), Some(Likeness::Error));
        assert_eq!(like("2023-03-15T00:00:00"), Some(Likeness::Date));
        assert_eq!(like("12:00:00"), Some(Likeness::Date));
    }

    #[test]
    fn shared_strings_are_counted_and_joined() {
        let xml = "<sst><si><t>a</t></si><si/><si><r><t>1</t></r><r><t>2</t></r><rPh><t>x</t></rPh></si>\
            <si><t xml:space=\"preserve\"> b</t></si></sst>";
        let notes = parse_shared_strings(xml).unwrap();
        assert_eq!(notes.len(), 2);
        assert_eq!(notes[&2].likeness, Some(Likeness::Number));
        assert_eq!(notes[&3].outer_space.as_deref(), Some(" b"));
    }
}
