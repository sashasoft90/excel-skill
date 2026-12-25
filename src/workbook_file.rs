//! Reads VBA and Power Query straight from the workbook file, for systems without Excel.
//!
//! On Windows `excel.rs` does this through Excel automation. Both must write the same
//! snapshot, so whatever cannot be reproduced here is refused or reported on stderr
//! rather than approximated.

use std::collections::HashSet;
use std::fs::{self, File};
use std::io::Read;
use std::path::Path;

use anyhow::{Context, Result, bail};
use quick_xml::Reader;
use quick_xml::events::Event;
use serde_json::Value;
use zip::ZipArchive;
use zip::result::ZipError;

use crate::components::{
    DOCUMENT_MODULE, FORM, PowerQueryEntry, VbaComponentEntry, component_suffix,
    component_type_name, warn_about_secrets_in_queries,
};
use crate::mashup::{self, QUERY_LIMIT, Query};
use crate::ovba::{self, Project};
use crate::package::{attribute, read_limited};
use crate::secrets;
use crate::{make_safe_filename, uniquify_filename, write_text};

/// For the VBA project, and again for all custom XML parts together. Far above real ones.
const PARTS_LIMIT: u64 = 256 << 20;
/// How a compound file starts. A workbook that is one is either encrypted or a `.xls`.
const COMPOUND_FILE_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

/// What Excel automation would have been asked for, already read into memory.
pub struct WorkbookSources {
    pub project: Option<Project>,
    queries: Vec<Query>,
}

impl WorkbookSources {
    pub fn read(workbook_path: &Path) -> Result<Self> {
        let mut magic = Vec::new();
        File::open(workbook_path)
            .and_then(|file| file.take(8).read_to_end(&mut magic))
            .with_context(|| format!("Failed to open {}", workbook_path.display()))?;
        if magic == COMPOUND_FILE_MAGIC {
            bail!(
                "{} is encrypted with a password or is an old .xls file; neither can be read \
                 without Excel. Save it as .xlsm or .xlsx without a password to open.",
                workbook_path.display()
            );
        }

        let mut archive = ZipArchive::new(File::open(workbook_path)?)
            .with_context(|| format!("Not a readable xlsx package: {}", workbook_path.display()))?;

        let mut parts_left = PARTS_LIMIT;
        let project = match vba_project_part(&mut archive, &mut parts_left)? {
            Some(part) => {
                let bytes = read_part(&mut archive, &part, &mut parts_left)?
                    .with_context(|| format!("The workbook refers to {part}, which is missing"))?;
                let project = ovba::read_project(bytes)
                    .with_context(|| format!("Cannot read the VBA project ({part})"))?;
                Some(project)
            }
            None => None,
        };

        let mut queries = Vec::new();
        let mut parts_left = PARTS_LIMIT;
        let mut queries_left = QUERY_LIMIT;
        for part in custom_xml_parts(&archive) {
            let bytes = read_part(&mut archive, &part, &mut parts_left)?.unwrap_or_default();
            let found = mashup::read_custom_xml(&bytes, &mut queries_left)
                .with_context(|| format!("Cannot read the Power Query data ({part})"))?;
            queries.extend(found.unwrap_or_default());
        }

        Ok(Self { project, queries })
    }

    /// Refuses to replace a snapshot from Windows that holds the files of this workbook's
    /// forms: they cannot be written again here.
    pub fn refuse_to_drop_forms(&self, output_dir: &Path) -> Result<()> {
        let has_forms = self
            .project
            .iter()
            .flat_map(|project| &project.modules)
            .any(|module| module.component_type == FORM);
        let Ok(entries) = fs::read_dir(output_dir.join("macros")) else {
            return Ok(());
        };
        let holds_forms = entries.flatten().any(|entry| {
            let extension = entry
                .path()
                .extension()
                .map(|text| text.to_ascii_lowercase());
            extension.is_some_and(|text| text == "frm" || text == "frx")
        });
        if has_forms && holds_forms {
            bail!(
                "{} holds UserForms exported on Windows, and only Excel can write those files. \
                 Export into another folder, or export on Windows.",
                output_dir.display()
            );
        }
        Ok(())
    }

    /// Writes `macros\`; returns the `vba_components` of the manifest.
    pub fn export_vba_components(&self, output_dir: &Path) -> Result<Vec<Value>> {
        let macros_dir = output_dir.join("macros");
        fs::create_dir_all(&macros_dir)?;

        let Some(project) = &self.project else {
            return Ok(Vec::new());
        };
        let mut exported = Vec::new();
        let mut seen_files = HashSet::new();
        let mut forms = Vec::new();
        let mut misread_on_import = Vec::new();

        for module in &project.modules {
            // A form needs its .frx, which only Excel can write. A .frm without one
            // fails to import after the old form was already removed, so a form gets no
            // file and no manifest entry: import-vba then leaves it alone.
            if module.component_type == FORM {
                forms.push(module.name.as_str());
                continue;
            }

            let file_name = uniquify_filename(
                make_safe_filename(&module.name, component_suffix(module.component_type)),
                &mut seen_files,
            );
            let source = module.exported_source();
            // import-vba takes valid UTF-8 for UTF-8, and the code of a document module
            // otherwise for Windows-1252.
            if !source.is_ascii()
                && (std::str::from_utf8(&source).is_ok()
                    || module.component_type == DOCUMENT_MODULE && project.code_page != 1252)
            {
                misread_on_import.push(module.name.as_str());
            }
            // Bytes, not text: the source is in the project's code page, like Excel's.
            fs::write(macros_dir.join(&file_name), source)
                .with_context(|| format!("Cannot write module '{}'", module.name))?;

            exported.push(serde_json::to_value(VbaComponentEntry {
                name: module.name.clone(),
                component_type: component_type_name(module.component_type),
                path: format!("macros/{file_name}"),
            })?);
        }

        if !forms.is_empty() {
            eprintln!(
                "warning: UserForms are not in this snapshot: {}.\n\
                 warning: only Excel can write the .frx file a form needs. import-vba leaves these forms\n\
                 warning: as they are in the workbook. Export on Windows to have them in the snapshot.\n\
                 warning: their code is in forms/, to read and compare only.",
                forms.join(", ")
            );
        }
        if !misread_on_import.is_empty() {
            eprintln!(
                "warning: these modules hold non-ASCII text in code page {}: {}.\n\
                 warning: import-vba reads such files as UTF-8 or Windows-1252 and would garble that text.",
                project.code_page,
                misread_on_import.join(", ")
            );
        }
        Ok(exported)
    }

    /// Writes `power_query\`; returns the `power_queries` of the manifest.
    pub fn export_power_queries(&self, output_dir: &Path) -> Result<Vec<Value>> {
        let power_query_dir = output_dir.join("power_query");
        fs::create_dir_all(&power_query_dir)?;

        let mut exported = Vec::new();
        let mut seen_files = HashSet::new();
        let mut with_secret = Vec::new();
        for query in &self.queries {
            if secrets::is_written_into(&query.formula) {
                with_secret.push(query.name.clone());
            }
            let file_name =
                uniquify_filename(make_safe_filename(&query.name, ".pq"), &mut seen_files);
            write_text(&power_query_dir.join(&file_name), &query.formula)
                .with_context(|| format!("Cannot write query '{}'", query.name))?;
            exported.push(serde_json::to_value(PowerQueryEntry {
                name: query.name.clone(),
                path: format!("power_query/{file_name}"),
            })?);
        }
        warn_about_secrets_in_queries(&with_secret);
        Ok(exported)
    }
}

/// Reads one part, or `None` when the package has no such part.
fn read_part(
    archive: &mut ZipArchive<File>,
    name: &str,
    remaining: &mut u64,
) -> Result<Option<Vec<u8>>> {
    let entry = match archive.by_name(name) {
        Ok(entry) => entry,
        Err(ZipError::FileNotFound) => return Ok(None),
        Err(error) => return Err(error).with_context(|| format!("Failed to read {name}")),
    };
    read_limited(entry, remaining)
        .map(Some)
        .with_context(|| format!("Failed to read {name}"))
}

/// The part name of the VBA project, found by relationship type as Excel does.
fn vba_project_part(archive: &mut ZipArchive<File>, remaining: &mut u64) -> Result<Option<String>> {
    let Some(rels) = read_part(archive, "xl/_rels/workbook.xml.rels", remaining)? else {
        return Ok(None);
    };
    let rels = String::from_utf8(rels).context("xl/_rels/workbook.xml.rels is not UTF-8")?;
    let mut reader = Reader::from_str(&rels);

    loop {
        match reader.read_event()? {
            Event::Empty(element) | Event::Start(element)
                if element.local_name().as_ref() == b"Relationship" =>
            {
                let kind = attribute(&element, b"Type")?.unwrap_or_default();
                if kind.ends_with("/vbaProject") {
                    let target = attribute(&element, b"Target")?.unwrap_or_default();
                    return Ok(Some(match target.strip_prefix('/') {
                        Some(absolute) => absolute.to_string(),
                        None => format!("xl/{target}"),
                    }));
                }
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// The `customXml/item<N>.xml` parts, in numeric order.
fn custom_xml_parts(archive: &ZipArchive<File>) -> Vec<String> {
    let mut parts: Vec<(u32, String)> = archive
        .file_names()
        .filter_map(|name| {
            let number = name.strip_prefix("customXml/item")?.strip_suffix(".xml")?;
            Some((number.parse().ok()?, name.to_string()))
        })
        .collect();
    parts.sort();
    parts.into_iter().map(|(_, name)| name).collect()
}
