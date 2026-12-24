use std::collections::HashSet;
use std::fs;
use std::path::{Path, PathBuf};

use anyhow::{Context, Result, bail};
use encoding_rs::WINDOWS_1252;
use serde::Deserialize;
use serde_json::Value;
use windows::Win32::System::Com::IDispatch;

use crate::com::{
    ComGuard, call_get, call_method, call_method_with_args, find_running_object, get_property,
    get_property_opt, put_property, to_dispatch, to_i32, to_string, var_bool, var_dispatch,
    var_i32, var_str,
};
use crate::components::{
    DOCUMENT_MODULE, PowerQueryEntry, VbaComponentEntry, component_suffix, component_type_name,
};
use crate::import_file::ImportFile;
use crate::{make_safe_filename, uniquify_filename, write_text};

const EXCEL_APPLICATION: &str = "Excel.Application";
/// Prefix `Path::canonicalize` adds on Windows.
const VERBATIM_PREFIX: &str = r"\\?\";

#[derive(Deserialize)]
struct SnapshotManifest {
    /// Absent in snapshots written before the field existed, which report 0.
    #[serde(default)]
    format_version: u32,
    #[serde(default)]
    vba_components: Vec<SnapshotVbaComponentEntry>,
}

#[derive(Deserialize)]
struct SnapshotVbaComponentEntry {
    name: String,
    #[serde(rename = "type")]
    component_type: String,
    path: String,
}

struct ExcelWorkbook {
    excel: IDispatch,
    workbook: IDispatch,
    close_workbook: bool,
    quit_excel: bool,
}

impl ExcelWorkbook {
    fn save(&self) -> Result<()> {
        call_method(&self.workbook, "Save", Vec::new())?;
        Ok(())
    }
}

impl Drop for ExcelWorkbook {
    fn drop(&mut self) {
        if self.close_workbook {
            let _ = call_method(&self.workbook, "Close", vec![var_bool(false)]);
        }
        if self.quit_excel {
            let _ = call_method(&self.excel, "Quit", Vec::new());
        }
    }
}

/// Everything the snapshot can only get through Excel automation.
pub struct ComArtifacts {
    pub vba_components: Vec<Value>,
    pub power_queries: Vec<Value>,
}

/// Exports VBA components and Power Query queries in a single Excel session.
///
/// Both live behind COM, and starting Excel is by far the slowest part of an
/// export, so the workbook is opened once and reused for both.
pub fn export_com_artifacts(workbook_path: &Path, output_dir: &Path) -> Result<ComArtifacts> {
    let _com = ComGuard::init()?;
    let workbook = open_owned_workbook(workbook_path, true)?;

    Ok(ComArtifacts {
        vba_components: export_vba_components(&workbook.workbook, output_dir)?,
        power_queries: export_power_queries(&workbook.workbook, output_dir)?,
    })
}

fn export_vba_components(workbook: &IDispatch, output_dir: &Path) -> Result<Vec<Value>> {
    let vb_project = get_vb_project(workbook)?;
    let vb_components = to_dispatch(&get_property(&vb_project, "VBComponents")?)?;
    let count = to_i32(&get_property(&vb_components, "Count")?)?;

    let macros_dir = output_dir.join("macros");
    fs::create_dir_all(&macros_dir)?;

    let mut exported = Vec::new();
    let mut seen_files = HashSet::new();

    for index in 1..=count {
        let component = to_dispatch(&call_get(&vb_components, "Item", vec![var_i32(index)])?)?;
        let name = to_string(&get_property(&component, "Name")?)?;
        let component_type = to_i32(&get_property(&component, "Type")?)?;
        let file_name = uniquify_filename(
            make_safe_filename(&name, component_suffix(component_type)),
            &mut seen_files,
        );
        let export_path = macros_dir.join(&file_name);
        let export_path_str = export_path
            .to_str()
            .context("Export path is not valid UTF-8")?;
        call_method(&component, "Export", vec![var_str(export_path_str)])?;

        exported.push(serde_json::to_value(VbaComponentEntry {
            name,
            component_type: component_type_name(component_type),
            path: format!("macros/{file_name}"),
        })?);
    }

    Ok(exported)
}

fn export_power_queries(workbook: &IDispatch, output_dir: &Path) -> Result<Vec<Value>> {
    // Older Excel versions and non-xlsx formats have no Queries collection at
    // all; that is an absence of Power Query, not an export failure.
    let Some(queries) = get_property_opt(workbook, "Queries")? else {
        return Ok(Vec::new());
    };
    let queries = to_dispatch(&queries)?;
    let count = to_i32(&get_property(&queries, "Count")?)?;

    let power_query_dir = output_dir.join("power_query");
    fs::create_dir_all(&power_query_dir)?;

    let mut exported = Vec::new();
    let mut seen_files = HashSet::new();

    for index in 1..=count {
        let query = to_dispatch(&call_get(&queries, "Item", vec![var_i32(index)])?)?;
        let name = to_string(&get_property(&query, "Name")?)?;
        let file_name = uniquify_filename(make_safe_filename(&name, ".pq"), &mut seen_files);
        let formula = to_string(&get_property(&query, "Formula")?)?;
        write_text(&power_query_dir.join(&file_name), formula.trim())?;

        exported.push(serde_json::to_value(PowerQueryEntry {
            name,
            path: format!("power_query/{file_name}"),
        })?);
    }

    Ok(exported)
}

pub fn import_vba_project(workbook_path: &Path, input_dir: &Path) -> Result<()> {
    if !workbook_path.exists() {
        bail!("Workbook not found: {}", workbook_path.display());
    }
    if !input_dir.exists() {
        bail!("Input snapshot not found: {}", input_dir.display());
    }

    let manifest_path = input_dir.join("workbook.json");
    if !manifest_path.exists() {
        bail!("Snapshot manifest not found: {}", manifest_path.display());
    }

    let manifest: SnapshotManifest = serde_json::from_slice(&fs::read(&manifest_path)?)
        .with_context(|| format!("Failed to parse {}", manifest_path.display()))?;

    // Refuse rather than guess: a newer snapshot may describe components in a way
    // this build would misread, and a botched VBA import is destructive.
    if manifest.format_version > crate::SNAPSHOT_FORMAT_VERSION {
        bail!(
            "This snapshot is in format {} but this build only understands up to {}. \
             Update excel-skill-cli, or export the snapshot again with this version.",
            manifest.format_version,
            crate::SNAPSHOT_FORMAT_VERSION
        );
    }

    // Every file is checked before the first component is touched, so that a bad one does
    // not leave the workbook half imported.
    let components = manifest
        .vba_components
        .iter()
        .map(|entry| ComponentToImport::load(input_dir, entry))
        .collect::<Result<Vec<_>>>()?;

    let _com = ComGuard::init()?;
    let workbook = open_workbook_for_vba_import(workbook_path)?;
    let vb_project = get_vb_project(&workbook.workbook)?;

    for component in &components {
        import_vba_component(&vb_project, component)?;
    }

    workbook.save()?;
    Ok(())
}

fn open_owned_workbook(workbook_path: &Path, read_only: bool) -> Result<ExcelWorkbook> {
    let excel = create_excel_app()?;
    match open_excel_workbook(&excel, workbook_path, read_only) {
        Ok(workbook) => Ok(ExcelWorkbook {
            excel,
            workbook,
            close_workbook: true,
            quit_excel: true,
        }),
        Err(error) => {
            let _ = call_method(&excel, "Quit", Vec::new());
            Err(error)
        }
    }
}

fn open_workbook_for_vba_import(workbook_path: &Path) -> Result<ExcelWorkbook> {
    // A workbook the user already has open is imported into in place, leaving that
    // Excel instance running afterwards.
    if let Some(workbook) = find_open_workbook(workbook_path)? {
        return Ok(ExcelWorkbook {
            excel: to_dispatch(&get_property(&workbook, "Application")?)?,
            workbook,
            close_workbook: false,
            quit_excel: false,
        });
    }

    open_owned_workbook(workbook_path, false)
}

/// Looks for the workbook in *any* running Excel instance.
fn find_open_workbook(workbook_path: &Path) -> Result<Option<IDispatch>> {
    let workbook_key = normalize_path_key(workbook_path);

    let Some(candidate) = find_running_object(|display_name| {
        normalize_path_key(Path::new(display_name)) == workbook_key
    })?
    else {
        return Ok(None);
    };

    // The table holds more than workbooks, and a moniker's display name is not
    // proof of type: confirm through the object itself before writing to it.
    let Some(full_name) = get_property_opt(&candidate, "FullName")? else {
        return Ok(None);
    };
    if normalize_path_key(Path::new(&to_string(&full_name)?)) != workbook_key {
        return Ok(None);
    }

    Ok(Some(candidate))
}

fn create_excel_app() -> Result<IDispatch> {
    let excel = crate::com::create_instance(EXCEL_APPLICATION)?;
    put_property(&excel, "Visible", var_bool(false))?;
    put_property(&excel, "DisplayAlerts", var_bool(false))?;
    put_property(&excel, "EnableEvents", var_bool(false))?;
    let _ = put_property(&excel, "AutomationSecurity", var_i32(3));
    Ok(excel)
}

fn open_excel_workbook(
    excel: &IDispatch,
    workbook_path: &Path,
    read_only: bool,
) -> Result<IDispatch> {
    let workbooks = to_dispatch(&get_property(excel, "Workbooks")?)?;
    let workbook_path_str = excel_path_string(workbook_path)?;
    let workbook_path_str = workbook_path_str.as_str();
    let workbook = call_method_with_args(
        &workbooks,
        "Open",
        vec![var_str(workbook_path_str)],
        // Do not refresh external links, do not honour a "read-only recommended"
        // flag with a modal prompt, do not notify when the file is locked, and do
        // not touch the user's recent-files list.
        vec![
            ("UpdateLinks", var_i32(0)),
            ("ReadOnly", var_bool(read_only)),
            ("IgnoreReadOnlyRecommended", var_bool(true)),
            ("Notify", var_bool(false)),
            ("AddToMru", var_bool(false)),
        ],
    )?;
    to_dispatch(&workbook)
}

fn get_vb_project(workbook: &IDispatch) -> Result<IDispatch> {
    to_dispatch(&get_property(workbook, "VBProject").context(
        "Unable to access the VBA project. In Excel, enable 'Trust access to the VBA project object model' and make sure the workbook is not protected.",
    )?)
}

/// A component whose file has been read and found fit for import.
struct ComponentToImport<'a> {
    name: &'a str,
    component_type: &'a str,
    source: Source,
}

enum Source {
    /// The code of a document module, which is replaced in place.
    Code(String),
    File(ImportFile),
}

impl<'a> ComponentToImport<'a> {
    fn load(input_dir: &Path, entry: &'a SnapshotVbaComponentEntry) -> Result<Self> {
        let name = entry.name.trim();
        let component_type = entry.component_type.trim();
        let relative_path = entry.path.trim();

        if name.is_empty() {
            bail!("Invalid VBA component name in manifest entry");
        }
        if component_type.is_empty() {
            bail!("Invalid VBA component type in manifest entry");
        }
        if relative_path.is_empty() {
            bail!("Invalid VBA component path in manifest entry");
        }

        let source_path = input_dir.join(manifest_relative_path(relative_path));
        if !source_path.exists() {
            bail!("VBA component file not found: {}", source_path.display());
        }

        let source = if component_type == "document_module" {
            read_vba_source_text(&source_path)
                .map(|text| Source::Code(strip_vba_export_metadata(&text)))
        } else {
            ImportFile::prepare(&source_path).map(Source::File)
        };
        Ok(Self {
            name,
            component_type,
            source: source
                .with_context(|| format!("Cannot import '{name}'; the workbook was not changed"))?,
        })
    }
}

fn import_vba_component(vb_project: &IDispatch, component: &ComponentToImport) -> Result<()> {
    let component_name = component.name;
    let component_type = component.component_type;
    let import_file = match &component.source {
        Source::Code(code) => {
            return replace_document_module_code(vb_project, component_name, code);
        }
        Source::File(file) => file,
    };

    if let Some(existing_component) = find_vba_component(vb_project, component_name)? {
        let existing_type = to_i32(&get_property(&existing_component, "Type")?)?;
        if existing_type == DOCUMENT_MODULE {
            bail!(
                "Cannot replace document module '{}' with imported component type '{}'.",
                component_name,
                component_type
            );
        }

        let vb_components = to_dispatch(&get_property(vb_project, "VBComponents")?)?;
        call_method(
            &vb_components,
            "Remove",
            vec![var_dispatch(existing_component)],
        )?;
    }

    let vb_components = to_dispatch(&get_property(vb_project, "VBComponents")?)?;
    let source_path_str = import_file
        .path()
        .to_str()
        .context("VBA component path is not valid UTF-8")?;
    call_method(&vb_components, "Import", vec![var_str(source_path_str)])?;
    Ok(())
}

fn replace_document_module_code(
    vb_project: &IDispatch,
    component_name: &str,
    source_code: &str,
) -> Result<()> {
    let component = find_vba_component(vb_project, component_name)?
        .with_context(|| format!("Document module not found in workbook: {component_name}"))?;
    let code_module = to_dispatch(&get_property(&component, "CodeModule")?)?;

    let line_count = to_i32(&get_property(&code_module, "CountOfLines")?)?;

    if line_count > 0 {
        call_method(
            &code_module,
            "DeleteLines",
            vec![var_i32(1), var_i32(line_count)],
        )?;
    }
    if !source_code.is_empty() {
        call_method(&code_module, "AddFromString", vec![var_str(source_code)])?;
    }

    Ok(())
}

fn find_vba_component(vb_project: &IDispatch, component_name: &str) -> Result<Option<IDispatch>> {
    let vb_components = to_dispatch(&get_property(vb_project, "VBComponents")?)?;
    let count = to_i32(&get_property(&vb_components, "Count")?)?;

    for index in 1..=count {
        let component = to_dispatch(&call_get(&vb_components, "Item", vec![var_i32(index)])?)?;
        let name = to_string(&get_property(&component, "Name")?)?;
        if name.eq_ignore_ascii_case(component_name) {
            return Ok(Some(component));
        }
    }

    Ok(None)
}

fn read_vba_source_text(path: &Path) -> Result<String> {
    let raw = fs::read(path)?;

    if raw.starts_with(&[0xEF, 0xBB, 0xBF]) {
        return String::from_utf8(raw[3..].to_vec()).with_context(|| {
            format!(
                "Unable to decode VBA source file as UTF-8: {}",
                path.display()
            )
        });
    }

    if let Ok(value) = String::from_utf8(raw.clone()) {
        return Ok(value);
    }

    let (decoded, _, had_errors) = WINDOWS_1252.decode(&raw);
    if had_errors {
        bail!("Unable to decode VBA source file: {}", path.display());
    }

    Ok(decoded.into_owned())
}

fn strip_vba_export_metadata(content: &str) -> String {
    let lines: Vec<&str> = content
        .lines()
        .map(|line| line.strip_suffix('\r').unwrap_or(line))
        .collect();
    let mut result = Vec::new();
    let mut index = 0usize;

    if index < lines.len() && lines[index].starts_with("VERSION ") {
        index += 1;
    }

    if index < lines.len() && lines[index].trim() == "BEGIN" {
        index += 1;
        while index < lines.len() && lines[index].trim() != "END" {
            index += 1;
        }
        if index < lines.len() && lines[index].trim() == "END" {
            index += 1;
        }
    }

    while index < lines.len() {
        let line = lines[index];
        if line.starts_with("Attribute VB_") {
            index += 1;
            continue;
        }
        result.push(line);
        index += 1;
    }

    result.join("\n").trim().to_string()
}

fn manifest_relative_path(relative_path: &str) -> PathBuf {
    let mut path = PathBuf::new();
    for segment in relative_path.split('/') {
        if !segment.is_empty() {
            path.push(segment);
        }
    }
    path
}

/// Renders a path in the form Excel automation accepts.
///
/// Excel cannot open a `\\?\`-prefixed verbatim path — `Workbooks.Open` fails
/// with a bare "the Open method could not be executed" — so the prefix is
/// stripped. The path must already be absolute.
fn excel_path_string(path: &Path) -> Result<String> {
    let text = path
        .to_str()
        .with_context(|| format!("Path is not valid UTF-8: {}", path.display()))?;
    Ok(text
        .strip_prefix(VERBATIM_PREFIX)
        .unwrap_or(text)
        .to_string())
}

/// Builds a comparable key for a workbook path.
///
/// `canonicalize` resolves `..`, 8.3 short names and symlinks, but on Windows it
/// also prefixes the result with `\\?\`, which Excel's `Workbook.FullName` never
/// carries — so the prefix is stripped before comparing the two.
fn normalize_path_key(path: &Path) -> String {
    let canonical = path.canonicalize().unwrap_or_else(|_| path.to_path_buf());
    let text = canonical.to_string_lossy();
    text.strip_prefix(VERBATIM_PREFIX)
        .unwrap_or(&text)
        .to_lowercase()
}

#[cfg(test)]
mod tests {
    use super::{manifest_relative_path, strip_vba_export_metadata};

    #[test]
    fn strips_vba_export_headers() {
        let input = "VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1  'True\nEND\nAttribute VB_Name = \"Module1\"\nOption Explicit\nSub Test()\nEnd Sub\n";
        assert_eq!(
            strip_vba_export_metadata(input),
            "Option Explicit\nSub Test()\nEnd Sub"
        );
    }

    #[test]
    fn converts_manifest_relative_path() {
        let path = manifest_relative_path("macros/Module1.bas");
        assert_eq!(path.components().count(), 2);
    }
}
