//! What a person can change in Excel beyond values, tables, names and code.
//!
//! All of it is read from the workbook file, on Windows too, so that both systems write the
//! same bytes. A file is written only when there is something to say: a workbook without
//! connections gets no `connections.json`.

mod connections;
mod fields;

use std::path::Path;

use anyhow::Result;

use crate::package::Package;
use crate::write_json;

/// Writes what belongs to the workbook as a whole.
pub fn export_workbook(package: &mut Package, output_dir: &Path) -> Result<()> {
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
    Ok(())
}

fn warn_about_secret(place: &str) {
    eprintln!(
        "warning: a password or token is saved in the workbook, {place}.\n\
         warning: the snapshot does not show it, but everybody who has the workbook can read it."
    );
}
