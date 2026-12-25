//! `layout.json`: what is hidden, merged, frozen, filtered and protected on a sheet.

use std::collections::HashSet;

use anyhow::{Context, Result};
use serde_json::{Map, Value};

use super::fields::Fields;
use super::sheet::Sheet;
use super::styles::Styles;
use crate::package::Package;
use crate::ranges::{Position, column_ranges, compact, parse_cell, row_ranges, start_of};
use crate::xml::{self, Node};
use crate::{column_number_to_letters, coordinate_from_numbers};

const LAST_COLUMN: u32 = 16_384;

pub fn read(package: &mut Package, sheet: &Sheet, styles: &Styles) -> Result<Option<Value>> {
    let mut fields = Fields::default();
    let root = &sheet.root;

    let frozen = root
        .child("sheetViews")
        .and_then(|views| views.all("sheetView").find_map(frozen_at));
    fields.text("frozen_above_and_left_of", frozen.as_deref());

    let hidden_columns: Vec<(u32, u32)> = columns(root)
        .filter(|(_, column)| column.is_set("hidden"))
        .map(|(range, _)| range)
        .collect();
    fields.list("hidden_columns", column_ranges(&hidden_columns));
    if root
        .child("sheetFormatPr")
        .is_some_and(|format| format.is_set("zeroHeight"))
    {
        // Then only the rows that say otherwise are visible.
        fields.set("rows_hidden_by_default", true);
        let visible: Vec<(u32, u32)> = rows(sheet, false);
        fields.list("visible_rows", row_ranges(&visible));
    } else {
        fields.list("hidden_rows", row_ranges(&rows(sheet, true)));
    }

    let mut merged: Vec<String> = root
        .child("mergeCells")
        .iter()
        .flat_map(|merged| merged.all("mergeCell"))
        .filter_map(|cell| cell.attr("ref"))
        .map(str::to_string)
        .collect();
    merged.sort_by_key(|range| start_of(range));
    fields.list("merged_cells", merged);

    let filters = read_filters(package, sheet, styles)?;
    if !filters.is_empty() {
        fields.set("filters", filters);
    }

    if let Some(protection) = root.child("sheetProtection").and_then(sheet_protection) {
        fields.set("protection", protection);
    }
    let editable: Vec<Value> = root
        .descendants("protectedRange")
        .into_iter()
        .map(|range| {
            let mut fields = Fields::default();
            fields.text("name", range.attr("name"));
            fields.text("range", range.attr("sqref").or(text_of(range, "sqref")));
            fields.flag("password", has_password(range).then_some(true));
            // The accounts themselves are identifiers of Windows users.
            let restricted = range.filled("securityDescriptor").is_some()
                || range.child("securityDescriptor").is_some();
            fields.flag("only_for_some_users", restricted.then_some(true));
            fields.into()
        })
        .collect();
    if !editable.is_empty() {
        fields.set("editable_ranges", editable);
    }

    let unlocked: Vec<(u32, u32)> = columns(root)
        .filter(|(_, column)| styles.is_unlocked(column.number("style").unwrap_or(0)))
        .map(|(range, _)| range)
        .collect();
    fields.list("unlocked_columns", column_ranges(&unlocked));
    let unlocked_rows: Vec<u32> = sheet
        .rows
        .iter()
        .filter(|row| row.style.is_some_and(|style| styles.is_unlocked(style)))
        .map(|row| row.number)
        .collect();
    let ranges: Vec<(u32, u32)> = unlocked_rows.iter().map(|row| (*row, *row)).collect();
    fields.list("unlocked_rows", row_ranges(&ranges));
    let unlocked_rows: HashSet<u32> = unlocked_rows.into_iter().collect();
    let is_covered = |(row, column): Position| {
        unlocked_rows.contains(&row)
            || unlocked
                .iter()
                .any(|(first, last)| (*first..=*last).contains(&column))
    };
    let (open, locked): (Vec<_>, Vec<_>) = sheet
        .cells
        .iter()
        .partition(|cell| styles.is_unlocked(cell.style));
    let positions = |cells: Vec<&super::sheet::Cell>, covered: bool| {
        compact(
            cells
                .iter()
                .map(|cell| cell.position)
                .filter(|position| is_covered(*position) == covered)
                .collect(),
        )
    };
    fields.list("unlocked_cells", positions(open, false));
    fields.list(
        "locked_cells_in_unlocked_rows_and_columns",
        positions(locked, true),
    );

    Ok(fields.into_option())
}

/// The first cell that still scrolls. `topLeftCell` of the pane is no help: it says how far the
/// sheet was scrolled when it was saved. That of the view is where the fixed part begins.
fn frozen_at(view: &Node) -> Option<String> {
    let pane = view.child("pane")?;
    if !pane.attr("state")?.starts_with("frozen") {
        return None;
    }
    let (row, column) = view
        .attr("topLeftCell")
        .and_then(parse_cell)
        .unwrap_or((1, 1));
    let split = |name| {
        let cells: f64 = pane.attr(name)?.trim().parse().ok()?;
        (0.0..=1_048_576.0).contains(&cells).then_some(cells as u32)
    };
    let row = row + split("ySplit").unwrap_or(0);
    let column = column + split("xSplit").unwrap_or(0);
    (column <= LAST_COLUMN).then(|| coordinate_from_numbers(column, row))
}

/// The first and last column of each `col`, in order, without impossible ones.
pub fn columns(root: &Node) -> impl Iterator<Item = ((u32, u32), &Node)> {
    root.all("cols")
        .flat_map(|columns| columns.all("col"))
        .filter_map(|column| {
            let first = column.number("min")? as u32;
            let last = (column.number("max")? as u32).min(LAST_COLUMN);
            (1..=last)
                .contains(&first)
                .then_some(((first, last), column))
        })
}

fn rows(sheet: &Sheet, hidden: bool) -> Vec<(u32, u32)> {
    sheet
        .rows
        .iter()
        .filter(|row| row.hidden == hidden)
        .map(|row| (row.number, row.number))
        .collect()
}

fn text_of<'a>(node: &'a Node, child: &str) -> Option<&'a str> {
    node.child(child).map(|child| child.text.as_str())
}

fn has_password(node: &Node) -> bool {
    node.filled("password").is_some() || node.filled("hashValue").is_some()
}

/// The file says what is forbidden, with a different default for each action. People think
/// in what is allowed.
fn sheet_protection(node: &Node) -> Option<Value> {
    const ACTIONS: [(&str, &str, bool); 15] = [
        ("selectLockedCells", "select_locked_cells", true),
        ("selectUnlockedCells", "select_unlocked_cells", true),
        ("formatCells", "format_cells", false),
        ("formatColumns", "format_columns", false),
        ("formatRows", "format_rows", false),
        ("insertColumns", "insert_columns", false),
        ("insertRows", "insert_rows", false),
        ("insertHyperlinks", "insert_hyperlinks", false),
        ("deleteColumns", "delete_columns", false),
        ("deleteRows", "delete_rows", false),
        ("sort", "sort", false),
        ("autoFilter", "use_filters", false),
        ("pivotTables", "use_pivot_tables", false),
        ("objects", "edit_objects", true),
        ("scenarios", "edit_scenarios", true),
    ];
    // A chart sheet says `content` instead.
    let is_on = node.is_set("sheet") || node.is_set("content");
    if !is_on {
        return None;
    }
    let mut fields = Fields::default();
    fields.set("password", has_password(node));
    let allowed: Vec<&str> = ACTIONS
        .iter()
        .filter(|(attribute, _, allowed)| {
            node.flag(attribute)
                .map_or(*allowed, |forbidden| !forbidden)
        })
        .map(|(_, name, _)| *name)
        .collect();
    fields.set("allowed", allowed);
    Some(fields.into())
}

/// `protection` in `workbook.json`. Says that there is a password, never its hash: the old
/// ones are broken in a second.
pub fn workbook_protection(workbook: &Node) -> Option<Value> {
    let mut fields = Fields::default();
    if let Some(protection) = workbook.child("workbookProtection") {
        fields.flag(
            "structure_locked",
            protection.is_set("lockStructure").then_some(true),
        );
        fields.flag(
            "windows_locked",
            protection.is_set("lockWindows").then_some(true),
        );
        let password = ["workbookPassword", "workbookHashValue"]
            .iter()
            .any(|name| protection.filled(name).is_some());
        fields.flag("password", password.then_some(true));
    }
    if let Some(sharing) = workbook.child("fileSharing") {
        let recommended = sharing.is_set("readOnlyRecommended");
        fields.flag("read_only_recommended", recommended.then_some(true));
        let password = ["reservationPassword", "hashValue"]
            .iter()
            .any(|name| sharing.filled(name).is_some());
        fields.flag("password_to_modify", password.then_some(true));
    }
    fields.into_option()
}

/// The filter of the sheet and those of its tables, where one is in use.
fn read_filters(package: &mut Package, sheet: &Sheet, styles: &Styles) -> Result<Vec<Value>> {
    let mut filters: Vec<Value> = sheet
        .root
        .child("autoFilter")
        .and_then(|filter| describe_filter(filter, None, styles))
        .into_iter()
        .collect();
    let mut of_tables = Vec::new();
    for part in sheet.parts("table") {
        let Some(text) = package.text(&part)? else {
            continue;
        };
        let table = xml::parse(&text, &[]).with_context(|| format!("{part} is damaged"))?;
        let name = table.attr("displayName").unwrap_or_default().to_string();
        if let Some(filter) = table.child("autoFilter")
            && filter.child("filterColumn").is_some()
            && let Some(described) = describe_filter(filter, Some(&name), styles)
        {
            of_tables.push((name.to_lowercase(), described));
        }
    }
    of_tables.sort_by(|left, right| left.0.cmp(&right.0));
    filters.extend(of_tables.into_iter().map(|(_, filter)| filter));
    Ok(filters)
}

fn describe_filter(filter: &Node, table: Option<&str>, styles: &Styles) -> Option<Value> {
    let range = filter.attr("ref")?;
    let (_, first_column) = start_of(range);
    let mut fields = Fields::default();
    fields.text("table", table);
    fields.set("range", range);
    let mut criteria = Map::new();
    for column in filter.all("filterColumn") {
        let conditions = filter_conditions(column, styles);
        let number = column.number("colId").unwrap_or(0) as u32;
        if !conditions.is_empty() && first_column <= LAST_COLUMN && number <= LAST_COLUMN {
            let letters = column_number_to_letters(first_column + number);
            criteria.insert(letters, conditions.into());
        }
    }
    if !criteria.is_empty() {
        fields.set("columns", criteria);
    }
    Some(fields.into())
}

/// What a column has to match, one text for each condition.
pub fn filter_conditions(column: &Node, styles: &Styles) -> Vec<String> {
    let mut conditions = Vec::new();
    for kind in &column.children {
        match kind.name.as_str() {
            "filters" => {
                if kind.is_set("blank") {
                    conditions.push("blank".to_string());
                }
                for value in &kind.children {
                    if value.name == "filter" {
                        conditions.push(format!("= {}", value.attr("val").unwrap_or_default()));
                    } else if value.name == "dateGroupItem" {
                        let parts = ["year", "month", "day", "hour", "minute", "second"];
                        let parts: Vec<&str> =
                            parts.iter().filter_map(|part| value.attr(part)).collect();
                        conditions.push(format!("date {}", parts.join("-")));
                    }
                }
            }
            "customFilters" => {
                let parts: Vec<String> = kind
                    .all("customFilter")
                    .map(|part| {
                        let sign = comparison(part.attr("operator").unwrap_or("equal"));
                        format!("{sign} {}", part.attr("val").unwrap_or_default())
                    })
                    .collect();
                let word = if kind.is_set("and") { " and " } else { " or " };
                conditions.push(parts.join(word));
            }
            "top10" => conditions.push(format!(
                "{} {}{}",
                if kind.flag("top") == Some(false) {
                    "bottom"
                } else {
                    "top"
                },
                kind.attr("val").unwrap_or_default(),
                if kind.is_set("percent") {
                    " percent"
                } else {
                    ""
                }
            )),
            "dynamicFilter" => {
                conditions.push(kind.attr("type").unwrap_or("dynamic").to_string());
            }
            "colorFilter" => {
                let place = match kind.flag("cellColor") {
                    Some(false) => "font",
                    _ => "cell",
                };
                let format = kind
                    .number("dxfId")
                    .and_then(|index| styles.difference(index));
                // Excel writes the wanted color as the fill, for the font as well.
                let color = format.as_ref().and_then(|format| {
                    let color = ["fill", "font_color", "pattern_color"];
                    color.iter().find_map(|key| format.get(key)?.as_str())
                });
                conditions.push(format!("{place} color {}", color.unwrap_or("none")));
            }
            "iconFilter" => conditions.push(match kind.attr("iconId") {
                Some(icon) => {
                    format!(
                        "icon {icon} of {}",
                        kind.attr("iconSet").unwrap_or("3Arrows")
                    )
                }
                None => "no icon".to_string(),
            }),
            _ => {}
        }
    }
    conditions
}

pub fn comparison(operator: &str) -> &str {
    match operator {
        "equal" => "=",
        "notEqual" => "<>",
        "greaterThan" => ">",
        "greaterThanOrEqual" => ">=",
        "lessThan" => "<",
        "lessThanOrEqual" => "<=",
        other => other,
    }
}
