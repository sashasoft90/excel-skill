//! The workbook as `umya-spreadsheet` gets it: cells and tables, nothing else.
//!
//! umya reads everything a workbook holds and panics on much of it, on an ordinary icon set
//! in a conditional format for example. The exporter takes only cells and tables from it,
//! so everything else is left out before, and no longer makes a good workbook unreadable.

use std::collections::HashSet;
use std::io::{Cursor, Write};

use anyhow::{Context, Result};
use quick_xml::Reader;
use quick_xml::events::Event;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

use crate::package::Package;

/// What umya has to see of a worksheet.
const KEPT: [&[u8]; 3] = [b"dimension", b"sheetData", b"tableParts"];
/// Folders only things that are left out refer to.
const LEFT_OUT: [&str; 13] = [
    "customxml/",
    "xl/activex/",
    "xl/charts/",
    "xl/comments",
    "xl/ctrlprops/",
    "xl/drawings/",
    "xl/embeddings/",
    "xl/media/",
    "xl/pivotcache/",
    "xl/pivottables/",
    "xl/printersettings/",
    "xl/threadedcomments/",
    "xl/vbaproject",
];

pub fn workbook(package: &mut Package, sheet_parts: &[String]) -> Result<Cursor<Vec<u8>>> {
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    let mut slim = ZipWriter::new(Cursor::new(Vec::new()));
    let sheets: HashSet<String> = sheet_parts.iter().map(|part| part.to_lowercase()).collect();
    let sheet_rels: HashSet<String> = sheet_parts
        .iter()
        .map(|part| crate::package::relationships_part(part).to_lowercase())
        .collect();

    for name in package.names() {
        let key = name.to_lowercase();
        if LEFT_OUT.iter().any(|folder| key.starts_with(folder)) || sheet_rels.contains(&key) {
            continue;
        }
        if !sheets.contains(&key) {
            package.copy_to(&name, &mut slim)?;
            continue;
        }
        let xml = package.text(&name)?.unwrap_or_default();
        let sheet = only_cells(&xml)
            .map_err(crate::xml::without_content)
            .with_context(|| format!("{name} is damaged"))?;
        slim.start_file(name.as_str(), options)?;
        slim.write_all(sheet.as_bytes())?;
        drop(xml);

        let mut tables = String::from(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        );
        for relationship in package.relationships(&name)? {
            if relationship.kind == "table" && !relationship.is_external {
                tables.push_str(&format!(
                    r#"<Relationship Id="{}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="/{}"/>"#,
                    quick_xml::escape::escape(&relationship.id),
                    quick_xml::escape::escape(&relationship.target),
                ));
            }
        }
        tables.push_str("</Relationships>");
        slim.start_file(crate::package::relationships_part(&name), options)?;
        slim.write_all(tables.as_bytes())?;
    }
    Ok(slim.finish()?)
}

/// The worksheet with only the elements in `KEPT`, each as it is written.
fn only_cells(xml: &str) -> Result<String> {
    let mut reader = Reader::from_str(xml);
    let mut sheet = String::with_capacity(xml.len());
    let mut is_open = false;

    loop {
        let start = reader.buffer_position() as usize;
        match reader.read_event()? {
            Event::Start(element) if is_open => {
                let keep = KEPT.contains(&element.local_name().as_ref());
                reader.read_to_end(element.name())?;
                if keep {
                    sheet.push_str(&xml[start..reader.buffer_position() as usize]);
                }
            }
            Event::Empty(element) => {
                if !is_open || KEPT.contains(&element.local_name().as_ref()) {
                    sheet.push_str(&xml[start..reader.buffer_position() as usize]);
                }
            }
            Event::Start(_) => {
                is_open = true;
                sheet.push_str(&xml[start..reader.buffer_position() as usize]);
            }
            Event::End(_) => sheet.push_str(&xml[start..reader.buffer_position() as usize]),
            Event::Decl(_) => sheet.push_str(&xml[start..reader.buffer_position() as usize]),
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(sheet)
}

#[cfg(test)]
mod tests {
    use super::only_cells;

    #[test]
    fn only_cells_and_tables_remain() {
        let xml = "<?xml version=\"1.0\"?>\n<worksheet a=\"1\"><sheetPr/><cols><col/></cols>\
            <sheetData><row><c><v>ä</v></c></row></sheetData><x>y</x>\n<tableParts><t/></tableParts></worksheet>";
        assert_eq!(
            only_cells(xml).unwrap(),
            "<?xml version=\"1.0\"?><worksheet a=\"1\"><sheetData><row><c><v>ä</v></c></row></sheetData>\
             <tableParts><t/></tableParts></worksheet>"
        );
        assert_eq!(only_cells("<worksheet/>").unwrap(), "<worksheet/>");
        assert!(only_cells("<worksheet><sheetData>").is_err());
    }
}
