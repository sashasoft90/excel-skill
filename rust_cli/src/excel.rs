use std::collections::HashSet;
use std::fs;
use std::path::{Path, PathBuf};

use anyhow::{Context, Result, bail};
use encoding_rs::WINDOWS_1252;
use serde::{Deserialize, Serialize};
use serde_json::Value;
use windows::Win32::System::Com::IDispatch;

use crate::com::{
    ComGuard, call_get, call_method, get_active_object, get_property, put_property, to_dispatch, to_i32,
    to_string, var_bool, var_dispatch, var_i32, var_str,
};
use crate::{make_safe_filename, uniquify_filename, write_text};

const EXCEL_APPLICATION: &str = "Excel.Application";
const VBEXT_DOCUMENT_MODULE: i32 = 100;

#[derive(Serialize)]
struct VbaComponentEntry {
    name: String,
    #[serde(rename = "type")]
    component_type: String,
    path: String,
}

#[derive(Serialize)]
struct PowerQueryEntry {
    name: String,
    path: String,
}

#[derive(Deserialize)]
struct SnapshotManifest {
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

pub fn export_vba_components(workbook_path: &Path, output_dir: &Path) -> Result<Vec<Value>> {
    let _com = ComGuard::init()?;
    let workbook = open_owned_workbook(workbook_path, true)?;
    let vb_project = get_vb_project(&workbook.workbook)?;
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
            make_safe_filename(&name, component_suffix(component_type))?,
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

pub fn export_power_queries(workbook_path: &Path, output_dir: &Path) -> Result<Vec<Value>> {
    let _com = ComGuard::init()?;
    let workbook = open_owned_workbook(workbook_path, true)?;
    let queries = to_dispatch(&get_property(&workbook.workbook, "Queries")?)?;
    let count = to_i32(&get_property(&queries, "Count")?)?;

    let power_query_dir = output_dir.join("power_query");
    fs::create_dir_all(&power_query_dir)?;

    let mut exported = Vec::new();
    let mut seen_files = HashSet::new();

    for index in 1..=count {
        let query = to_dispatch(&call_get(&queries, "Item", vec![var_i32(index)])?)?;
        let name = to_string(&get_property(&query, "Name")?)?;
        let file_name = uniquify_filename(make_safe_filename(&name, ".pq")?, &mut seen_files);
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

    let _com = ComGuard::init()?;
    let workbook = open_workbook_for_vba_import(workbook_path)?;
    let vb_project = get_vb_project(&workbook.workbook)?;

    for component in &manifest.vba_components {
        import_vba_component(&vb_project, input_dir, component)?;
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
    let workbook_key = normalize_path_key(workbook_path)?;

    if let Some(excel) = get_running_excel_app() {
        if let Some(workbook) = find_open_workbook(&excel, &workbook_key)? {
            return Ok(ExcelWorkbook {
                excel,
                workbook,
                close_workbook: false,
                quit_excel: false,
            });
        }
    }

    open_owned_workbook(workbook_path, false)
}

fn get_running_excel_app() -> Option<IDispatch> {
    get_active_object(EXCEL_APPLICATION)
}

fn create_excel_app() -> Result<IDispatch> {
    let excel = crate::com::create_instance(EXCEL_APPLICATION)?;
    put_property(&excel, "Visible", var_bool(false))?;
    put_property(&excel, "DisplayAlerts", var_bool(false))?;
    put_property(&excel, "EnableEvents", var_bool(false))?;
    let _ = put_property(&excel, "AutomationSecurity", var_i32(3));
    Ok(excel)
}

fn open_excel_workbook(excel: &IDispatch, workbook_path: &Path, read_only: bool) -> Result<IDispatch> {
    let workbooks = to_dispatch(&get_property(excel, "Workbooks")?)?;
    let absolute_workbook_path = workbook_path
        .canonicalize()
        .unwrap_or_else(|_| workbook_path.to_path_buf());
    let workbook_path_str = absolute_workbook_path
        .to_str()
        .context("Workbook path is not valid UTF-8")?;
    let workbook = call_method(
        &workbooks,
        "Open",
        vec![
            var_bool(read_only),
            var_i32(0),
            var_str(workbook_path_str),
        ],
    )?;
    to_dispatch(&workbook)
}

fn get_vb_project(workbook: &IDispatch) -> Result<IDispatch> {
    to_dispatch(&get_property(workbook, "VBProject").context(
        "Unable to access the VBA project. In Excel, enable 'Trust access to the VBA project object model' and make sure the workbook is not protected.",
    )?)
}

fn find_open_workbook(excel: &IDispatch, workbook_key: &str) -> Result<Option<IDispatch>> {
    let workbooks = to_dispatch(&get_property(excel, "Workbooks")?)?;
    let count = to_i32(&get_property(&workbooks, "Count")?)?;
    for index in 1..=count {
        let workbook = to_dispatch(&call_get(&workbooks, "Item", vec![var_i32(index)])?)?;
        let full_name = to_string(&get_property(&workbook, "FullName")?)?;
        if normalize_path_key(Path::new(&full_name))? == workbook_key {
            return Ok(Some(workbook));
        }
    }
    Ok(None)
}

fn import_vba_component(
    vb_project: &IDispatch,
    input_dir: &Path,
    component_entry: &SnapshotVbaComponentEntry,
) -> Result<()> {
    let component_name = component_entry.name.trim();
    let component_type = component_entry.component_type.trim();
    let relative_path = component_entry.path.trim();

    if component_name.is_empty() {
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

    if component_type == "document_module" {
        replace_document_module_code(vb_project, component_name, &source_path)?;
        return Ok(());
    }

    if let Some(existing_component) = find_vba_component(vb_project, component_name)? {
        let existing_type = to_i32(&get_property(&existing_component, "Type")?)?;
        if existing_type == VBEXT_DOCUMENT_MODULE {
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
    let source_path_str = source_path
        .to_str()
        .context("VBA component path is not valid UTF-8")?;
    call_method(&vb_components, "Import", vec![var_str(source_path_str)])?;
    Ok(())
}

fn replace_document_module_code(
    vb_project: &IDispatch,
    component_name: &str,
    source_path: &Path,
) -> Result<()> {
    let component = find_vba_component(vb_project, component_name)?
        .with_context(|| format!("Document module not found in workbook: {component_name}"))?;
    let code_module = to_dispatch(&get_property(&component, "CodeModule")?)?;

    let source_code = strip_vba_export_metadata(&read_vba_source_text(source_path)?);
    let line_count = to_i32(&get_property(&code_module, "CountOfLines")?)?;

    if line_count > 0 {
        call_method(
            &code_module,
            "DeleteLines",
            vec![var_i32(1), var_i32(line_count)],
        )?;
    }
    if !source_code.is_empty() {
        call_method(&code_module, "AddFromString", vec![var_str(&source_code)])?;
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
        return String::from_utf8(raw[3..].to_vec())
            .with_context(|| format!("Unable to decode VBA source file as UTF-8: {}", path.display()));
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

fn component_type_name(component_type: i32) -> String {
    match component_type {
        1 => "standard_module".to_string(),
        2 => "class_module".to_string(),
        3 => "form".to_string(),
        100 => "document_module".to_string(),
        other => format!("unknown:{other}"),
    }
}

fn component_suffix(component_type: i32) -> &'static str {
    match component_type {
        1 => ".bas",
        2 => ".cls",
        3 => ".frm",
        100 => ".cls",
        _ => ".txt",
    }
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

fn normalize_path_key(path: &Path) -> Result<String> {
    let canonical = path
        .canonicalize()
        .unwrap_or_else(|_| path.to_path_buf());
    Ok(canonical.to_string_lossy().to_lowercase())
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
