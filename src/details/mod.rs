//! What a person can change in Excel beyond values, tables, names and code.
//!
//! All of it is read from the workbook file, on Windows too, so that both systems write the
//! same bytes. A file is written only when there is something to say: a workbook without
//! connections gets no `connections.json`.

mod cells;
mod charts;
mod connections;
mod drawings;
mod fields;
mod layout;
mod notes;
mod pivots;
mod rules;
mod sheet;
mod styles;
mod vba;

use std::collections::{BTreeMap, HashMap, HashSet};
use std::path::Path;

use anyhow::{Context, Result};
use serde_json::Value;

use crate::package::{Package, WORKBOOK_PART};
use crate::{make_safe_filename, secrets, uniquify_filename, write_json, write_text, xml};
use cells::TextNote;
use sheet::Sheet;
use styles::Styles;
pub use vba::export as export_vba_project;

/// What the sheets of a workbook share.
pub struct Workbook {
    styles: Styles,
    connections: BTreeMap<usize, String>,
    people: HashMap<String, String>,
    shared_strings: BTreeMap<usize, TextNote>,
    /// For `workbook.json`.
    pub protection: Option<Value>,
}

/// Writes what belongs to the workbook as a whole.
pub fn export_workbook(package: &mut Package, output_dir: &Path) -> Result<Workbook> {
    let connections = connections::read(package)?;
    let (external_links, link_has_secret) = connections::read_external_links(package)?;
    if !connections.with_secret.is_empty() {
        warn_about_secret(&format!(
            "in these connections: {}",
            connections.with_secret.join(", ")
        ));
    }
    if link_has_secret {
        warn_about_secret("in a link to another file");
    }
    if let Some(document) = connections::document(connections.entries, external_links) {
        write_json(&output_dir.join("connections.json"), &document)?;
    }
    export_ribbon(package, output_dir)?;

    let book = package.text(WORKBOOK_PART)?.unwrap_or_default();
    let book = xml::parse(&book, &[]).context("xl/workbook.xml is damaged")?;
    Ok(Workbook {
        styles: Styles::read(package)?,
        connections: connections.names,
        people: notes::read_people(package)?,
        shared_strings: cells::read_shared_strings(package)?,
        protection: layout::workbook_protection(&book),
    })
}

/// Buttons a workbook adds to the ribbon. They are XML that somebody wrote by hand.
fn export_ribbon(package: &mut Package, output_dir: &Path) -> Result<()> {
    let mut seen_files = HashSet::new();
    for relationship in package.relationships("")? {
        if relationship.kind == "extensibility"
            && !relationship.is_external
            && let Some(text) = package.text(&relationship.target)?
        {
            let name = relationship.target.rsplit('/').next().unwrap_or("customUI");
            let name = name.strip_suffix(".xml").unwrap_or(name);
            let file_name = uniquify_filename(make_safe_filename(name, ".xml"), &mut seen_files);
            if secrets::clean_text(&text).found {
                eprintln!(
                    "warning: a password or token seems to be written into the ribbon of the \
                     workbook. It is in ribbon/{file_name} as well."
                );
            }
            let text = text.replace("\r\n", "\n");
            write_text(&output_dir.join("ribbon").join(file_name), &text)?;
        }
    }
    Ok(())
}

/// Writes the files of one sheet beside its `sheet.json`.
pub fn export_sheet(
    package: &mut Package,
    workbook: &Workbook,
    name: &str,
    part: &str,
    sheet_dir: &Path,
) -> Result<()> {
    let Some(sheet) = Sheet::read(package, part, &workbook.shared_strings)? else {
        return Ok(());
    };
    let write_one = |file: &str, content: Option<Value>| match content {
        None => Ok(()),
        Some(content) => write_json(&sheet_dir.join(file), &content),
    };
    let write = |file: &str, entries: Vec<Value>| match entries.is_empty() {
        true => Ok(()),
        false => write_json(&sheet_dir.join(file), &entries),
    };

    let styles = &workbook.styles;
    write_one("layout.json", layout::read(package, &sheet, styles)?)?;
    write_one("cells.json", cells::describe_cells(&sheet))?;
    let formats = cells::describe_number_formats(&sheet, styles);
    write_one("number_formats.json", formats)?;
    let rules = rules::read_conditional_formats(&sheet.root, styles);
    write("conditional_formats.json", rules)?;
    write("validations.json", rules::read_validations(&sheet.root))?;
    let (links, link_has_secret) = notes::read_links(&sheet);
    write("links.json", links)?;
    let comments = notes::read_comments(package, &sheet, &workbook.people)?;
    write("comments.json", comments)?;
    let drawings = drawings::read(package, &sheet)?;
    write("shapes.json", drawings.shapes)?;
    write("charts.json", drawings.charts)?;
    let pivots = pivots::read(package, &sheet, styles, &workbook.connections)?;
    write("pivot_tables.json", pivots)?;
    if link_has_secret || drawings.has_secret {
        warn_about_secret(&format!("in a link or description on the sheet '{name}'"));
    }
    Ok(())
}

fn warn_about_secret(place: &str) {
    eprintln!(
        "warning: a password or token is saved in the workbook, {place}.\n\
         warning: the snapshot does not show it, but everybody who has the workbook can read it."
    );
}

#[cfg(test)]
mod tests {
    use std::fs;
    use std::path::Path;

    /// Runs where the golden test cannot: on Windows without Excel. The Linux half of
    /// `tests/golden.rs` compares the whole export.
    #[test]
    fn matches_the_committed_files() {
        let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("tests");
        let folder = crate::snapshot_dir::create_work_folder(&std::env::temp_dir()).unwrap();
        crate::export_files(&root.join("details.xlsx"), &folder).unwrap();

        let compared = compare(&root.join("expected-details"), &folder);
        fs::remove_dir_all(&folder).unwrap();
        assert!(compared > 10, "only {compared} files");
    }

    /// Every file of the export has to be as committed; returns how many there are.
    fn compare(expected: &Path, actual: &Path) -> usize {
        let mut compared = 0;
        for entry in fs::read_dir(actual).unwrap() {
            let path = entry.unwrap().path();
            let expected = expected.join(path.file_name().unwrap());
            if path.is_dir() {
                compared += compare(&expected, &path);
                continue;
            }
            let read = |path: &Path| fs::read_to_string(path).unwrap_or_default();
            assert_eq!(read(&expected), read(&path), "{}", expected.display());
            compared += 1;
        }
        compared
    }
}
