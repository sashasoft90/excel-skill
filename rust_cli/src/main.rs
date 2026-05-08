use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::fs;
use std::path::{Path, PathBuf};
use std::process::Command;

use anyhow::{Context, Result, bail};
use clap::{Parser, Subcommand};
use regex::Regex;
use serde::Serialize;
use serde_json::{Map, Number, Value};
use umya_spreadsheet::reader::xlsx;
use umya_spreadsheet::structs::{Cell, DefinedName, Spreadsheet, Table, Worksheet};

#[derive(Parser)]
#[command(
    name = "excel-vba-export-rs",
    about = "Experimental Rust version of the Excel snapshot exporter."
)]
struct Cli {
    #[command(subcommand)]
    command: Commands,
}

#[derive(Subcommand)]
enum Commands {
    Export {
        workbook: PathBuf,
        #[arg(short, long)]
        output: PathBuf,
    },
    ImportVba {
        workbook: PathBuf,
        #[arg(short, long)]
        input: PathBuf,
    },
}

#[derive(Clone, Copy)]
struct Rect {
    min_col: u32,
    min_row: u32,
    max_col: u32,
    max_row: u32,
}

impl Rect {
    fn contains(&self, row: u32, column: u32) -> bool {
        self.min_row <= row
            && row <= self.max_row
            && self.min_col <= column
            && column <= self.max_col
    }
}

#[derive(Serialize)]
struct WorksheetEntry {
    name: String,
    path: String,
    state: String,
    tables: Vec<String>,
}

#[derive(Serialize)]
struct WorkbookManifest {
    workbook: String,
    worksheets: Vec<WorksheetEntry>,
    vba_components: Vec<Value>,
    power_queries: Vec<Value>,
}

#[derive(Serialize)]
struct SheetTableManifest {
    name: String,
    #[serde(rename = "ref")]
    reference: String,
}

#[derive(Serialize)]
struct SheetManifest {
    name: String,
    path: String,
    state: String,
    dimensions: String,
    max_row: u32,
    max_column: u32,
    has_structured_ranges: bool,
    tables: Vec<SheetTableManifest>,
    pivot_ranges: Vec<String>,
}

#[derive(Serialize)]
struct FreeCell {
    cell: String,
    value: Value,
}

#[derive(Serialize)]
struct DefinedNameEntry {
    name: String,
    scope: String,
    formula: String,
    #[serde(rename = "type", skip_serializing_if = "Option::is_none")]
    defined_name_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    destinations: Option<Vec<DefinedNameDestination>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    hidden: Option<bool>,
}

#[derive(Serialize)]
struct DefinedNameDestination {
    sheet: String,
    #[serde(rename = "ref")]
    cell_ref: String,
}

fn main() {
    if let Err(error) = run() {
        eprintln!("Error: {error:#}");
        std::process::exit(1);
    }
}

fn run() -> Result<()> {
    let cli = Cli::parse();

    match cli.command {
        Commands::Export { workbook, output } => {
            export_workbook(&workbook, &output)?;
            println!("Exported workbook snapshot to {}", output.display());
        }
        Commands::ImportVba { workbook, input } => {
            import_vba_with_python_fallback(&workbook, &input)?;
            println!("Imported VBA components from {} into {}", input.display(), workbook.display());
        }
    }

    Ok(())
}

fn export_workbook(workbook_path: &Path, output_dir: &Path) -> Result<()> {
    if !workbook_path.exists() {
        bail!("Workbook not found: {}", workbook_path.display());
    }

    recreate_directory(output_dir)?;

    let mut workbook =
        xlsx::read(workbook_path).with_context(|| format!("Failed to read {}", workbook_path.display()))?;
    workbook.read_sheet_collection();

    let sheet_names: Vec<String> = workbook
        .get_sheet_collection()
        .iter()
        .map(|sheet| sheet.get_name().to_string())
        .collect();
    let sheet_directories = build_unique_names(&sheet_names)?;

    write_json(
        &output_dir.join("defined_names").join("data.json"),
        &export_defined_names(&workbook),
    )?;

    let mut manifest = WorkbookManifest {
        workbook: workbook_path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .unwrap_or_else(|| workbook_path.display().to_string()),
        worksheets: Vec::new(),
        vba_components: Vec::new(),
        power_queries: Vec::new(),
    };

    for sheet in workbook.get_sheet_collection() {
        let relative_path = format!(
            "worksheets/{}",
            sheet_directories
                .get(sheet.get_name())
                .context("Missing unique sheet directory")?
        );
        let sheet_dir = output_dir.join(&relative_path);
        fs::create_dir_all(&sheet_dir)?;

        let (tables_payload, table_refs, sheet_tables) = export_sheet_tables(sheet, &sheet_dir)?;
        let free_cells = export_sheet_free_cells(sheet, &table_refs);
        let sheet_manifest = build_sheet_manifest(sheet, relative_path.clone(), sheet_tables);

        write_json(&sheet_dir.join("tables.json"), &tables_payload)?;
        write_json(&sheet_dir.join("data.json"), &free_cells)?;
        write_json(&sheet_dir.join("sheet.json"), &sheet_manifest)?;

        manifest.worksheets.push(WorksheetEntry {
            name: sheet.get_name().to_string(),
            path: relative_path,
            state: normalize_sheet_state(sheet.get_sheet_state()),
            tables: sheet_manifest
                .tables
                .iter()
                .map(|table| table.name.clone())
                .collect(),
        });
    }

    manifest.vba_components = export_vba_components_with_python_fallback(workbook_path, output_dir)?;
    manifest.power_queries = export_power_queries_with_python_fallback(workbook_path, output_dir)?;

    write_json(&output_dir.join("workbook.json"), &manifest)?;
    Ok(())
}

fn recreate_directory(path: &Path) -> Result<()> {
    if path.exists() {
        if path.is_dir() {
            fs::remove_dir_all(path)?;
        } else {
            fs::remove_file(path)?;
        }
    }
    fs::create_dir_all(path)?;
    Ok(())
}

fn export_defined_names(workbook: &Spreadsheet) -> Vec<DefinedNameEntry> {
    let mut seen = BTreeSet::new();
    let mut entries = Vec::new();

    for defined_name in workbook.get_defined_names() {
        let entry = serialize_defined_name(defined_name, None);
        let key = (entry.name.clone(), entry.scope.clone(), entry.formula.clone());
        if seen.insert(key) {
            entries.push(entry);
        }
    }

    for sheet in workbook.get_sheet_collection() {
        for defined_name in sheet.get_defined_names() {
            let entry = serialize_defined_name(defined_name, Some(sheet.get_name()));
            let key = (entry.name.clone(), entry.scope.clone(), entry.formula.clone());
            if seen.insert(key) {
                entries.push(entry);
            }
        }
    }

    entries.sort_by(|left, right| {
        (
            left.name.to_lowercase(),
            left.scope.to_lowercase(),
            left.formula.to_lowercase(),
        )
            .cmp(&(
                right.name.to_lowercase(),
                right.scope.to_lowercase(),
                right.formula.to_lowercase(),
            ))
    });
    entries
}

fn serialize_defined_name(defined_name: &DefinedName, worksheet_scope: Option<&str>) -> DefinedNameEntry {
    let scope = if let Some(scope_name) = worksheet_scope {
        scope_name.to_string()
    } else if defined_name.has_local_sheet_id() {
        format!("sheet#{}", defined_name.get_local_sheet_id())
    } else {
        "workbook".to_string()
    };
    let formula = defined_name.get_address();
    let destinations = resolve_defined_name_destinations(&formula);
    let defined_name_type = resolve_defined_name_type(&formula, &destinations);

    DefinedNameEntry {
        name: defined_name.get_name().to_string(),
        scope,
        formula,
        defined_name_type,
        destinations: if destinations.is_empty() {
            None
        } else {
            Some(destinations)
        },
        hidden: if *defined_name.get_hidden() {
            Some(true)
        } else {
            None
        },
    }
}

fn export_sheet_tables(
    sheet: &Worksheet,
    sheet_dir: &Path,
) -> Result<(BTreeMap<String, Value>, Vec<Rect>, Vec<SheetTableManifest>)> {
    let table_names: Vec<String> = sheet.get_tables().iter().map(|table| table.get_name().to_string()).collect();
    let table_directories = build_unique_names(&table_names)?;

    let mut payload = BTreeMap::new();
    let mut rects = Vec::new();
    let mut manifest_tables = Vec::new();

    for table in sheet.get_tables() {
        let (reference, rect) = format_table_reference(table);
        rects.push(rect);

        let table_name = table.get_name().to_string();
        let table_folder_name = table_directories
            .get(&table_name)
            .context("Missing unique table directory")?;
        let table_value = serialize_table(sheet, sheet_dir, table, table_folder_name, rect)?;

        payload.insert(table_name.clone(), table_value);
        manifest_tables.push(SheetTableManifest {
            name: table_name,
            reference,
        });
    }

    Ok((payload, rects, manifest_tables))
}

fn serialize_table(
    sheet: &Worksheet,
    sheet_dir: &Path,
    table: &Table,
    table_folder_name: &str,
    rect: Rect,
) -> Result<Value> {
    let mut entry = Map::new();
    entry.insert("cell".to_string(), Value::String(rect_to_reference(rect)));

    if *table.get_totals_row_shown() {
        entry.insert("totals_row_shown".to_string(), Value::Bool(true));
    }

    let mut columns = Map::new();
    let mut overrides = Map::new();
    let mut seen_files = HashSet::new();

    for (offset, column) in table.get_columns().iter().enumerate() {
        let column_name = column.get_name().to_string();
        if let Some(formula) = column.get_calculated_column_formula() {
            let file_name = uniquify_filename(
                make_safe_filename(&column_name, ".txt")?,
                &mut seen_files,
            );
            let relative_formula_path = format!("{table_folder_name}/{file_name}");
            write_text(&sheet_dir.join(&relative_formula_path), formula)?;
            columns.insert(column_name.clone(), Value::String(relative_formula_path));

            let column_overrides = collect_manual_overrides(sheet, rect, offset as u32);
            if !column_overrides.is_empty() {
                overrides.insert(column_name.clone(), serde_json::to_value(column_overrides)?);
            }
        } else {
            let values = collect_table_column_values(sheet, rect, offset as u32);
            columns.insert(column_name.clone(), Value::Array(values));
        }
    }

    entry.insert("columns".to_string(), Value::Object(columns));
    if !overrides.is_empty() {
        entry.insert("overrides".to_string(), Value::Object(overrides));
    }

    Ok(Value::Object(entry))
}

fn collect_table_column_values(sheet: &Worksheet, rect: Rect, offset: u32) -> Vec<Value> {
    let mut values = Vec::new();
    let column = rect.min_col + offset;

    for row in (rect.min_row + 1)..=rect.max_row {
        if let Some(cell) = sheet.get_cell((column, row)) {
            if !cell_value_is_empty(cell) {
                values.push(normalize_cell_value(cell));
            }
        }
    }

    values
}

fn collect_manual_overrides(sheet: &Worksheet, rect: Rect, offset: u32) -> Vec<FreeCell> {
    let mut overrides = Vec::new();
    let column = rect.min_col + offset;

    for row in (rect.min_row + 1)..=rect.max_row {
        if let Some(cell) = sheet.get_cell((column, row)) {
            if !cell_value_is_empty(cell) && !cell.is_formula() {
                overrides.push(FreeCell {
                    cell: cell.get_coordinate().get_coordinate(),
                    value: normalize_cell_value(cell),
                });
            }
        }
    }

    overrides
}

fn export_sheet_free_cells(sheet: &Worksheet, excluded_ranges: &[Rect]) -> Vec<FreeCell> {
    let mut exported = Vec::new();

    for cell in sheet.get_cell_collection_sorted() {
        let row = *cell.get_coordinate().get_row_num();
        let column = *cell.get_coordinate().get_col_num();
        if excluded_ranges.iter().any(|rect| rect.contains(row, column)) {
            continue;
        }
        if cell_value_is_empty(cell) {
            continue;
        }
        exported.push(FreeCell {
            cell: cell.get_coordinate().get_coordinate(),
            value: normalize_cell_value(cell),
        });
    }

    exported
}

fn build_sheet_manifest(sheet: &Worksheet, relative_path: String, tables: Vec<SheetTableManifest>) -> SheetManifest {
    SheetManifest {
        name: sheet.get_name().to_string(),
        path: relative_path,
        state: normalize_sheet_state(sheet.get_sheet_state()),
        dimensions: sheet.calculate_worksheet_dimension(),
        max_row: sheet.get_highest_row(),
        max_column: sheet.get_highest_column(),
        has_structured_ranges: !tables.is_empty(),
        tables,
        pivot_ranges: Vec::new(),
    }
}

fn normalize_cell_value(cell: &Cell) -> Value {
    if cell.is_formula() {
        return Value::String(format!("={}", cell.get_formula()));
    }

    if let Some(number) = cell.get_value_number() {
        if let Some(json_number) = Number::from_f64(number) {
            return Value::Number(json_number);
        }
    }

    let value = cell.get_value().into_owned();
    match value.as_str() {
        "TRUE" => Value::Bool(true),
        "FALSE" => Value::Bool(false),
        _ => Value::String(value),
    }
}

fn cell_value_is_empty(cell: &Cell) -> bool {
    cell.get_value().is_empty() && !cell.is_formula()
}

fn normalize_sheet_state(state: &str) -> String {
    if state.trim().is_empty() {
        "visible".to_string()
    } else {
        state.to_string()
    }
}

fn export_vba_components_with_python_fallback(
    workbook_path: &Path,
    output_dir: &Path,
) -> Result<Vec<Value>> {
    run_python_json_helper(
        "main.export_vba_components",
        workbook_path,
        output_dir,
    )
}

fn export_power_queries_with_python_fallback(
    workbook_path: &Path,
    output_dir: &Path,
) -> Result<Vec<Value>> {
    run_python_json_helper(
        "main.export_power_queries",
        workbook_path,
        output_dir,
    )
}

fn import_vba_with_python_fallback(workbook_path: &Path, input_dir: &Path) -> Result<()> {
    run_python_void_helper("main.import_vba_project", workbook_path, input_dir)
}

fn run_python_json_helper(function_name: &str, first_path: &Path, second_path: &Path) -> Result<Vec<Value>> {
    let script = build_python_helper_script(function_name, first_path, second_path, true)?;
    let output = run_python_script(&script)?;
    let parsed: Vec<Value> = serde_json::from_slice(&output.stdout)
        .with_context(|| format!("Failed to parse JSON from Python helper {function_name}"))?;
    Ok(parsed)
}

fn run_python_void_helper(function_name: &str, first_path: &Path, second_path: &Path) -> Result<()> {
    let script = build_python_helper_script(function_name, first_path, second_path, false)?;
    run_python_script(&script)?;
    Ok(())
}

fn build_python_helper_script(
    function_name: &str,
    first_path: &Path,
    second_path: &Path,
    emit_json: bool,
) -> Result<String> {
    let repo_root = repo_root();
    let repo_root_literal = serde_json::to_string(&repo_root.to_string_lossy())?;
    let first_literal = serde_json::to_string(&first_path.to_string_lossy())?;
    let second_literal = serde_json::to_string(&second_path.to_string_lossy())?;

    let mut script = format!(
        "import json, sys\nfrom pathlib import Path\nsys.path.insert(0, {repo_root_literal})\nimport main\nresult = {function_name}(Path({first_literal}), Path({second_literal}))\n"
    );
    if emit_json {
        script.push_str("print(json.dumps(result, ensure_ascii=False))\n");
    }
    Ok(script)
}

fn run_python_script(script: &str) -> Result<std::process::Output> {
    let output = Command::new("uv")
        .args(["run", "python", "-c", script])
        .current_dir(repo_root())
        .output()
        .context("Failed to start Python fallback via uv")?;

    if !output.status.success() {
        let stderr = String::from_utf8_lossy(&output.stderr);
        let stdout = String::from_utf8_lossy(&output.stdout);
        bail!(
            "Python fallback failed.\nstdout:\n{}\nstderr:\n{}",
            stdout.trim(),
            stderr.trim()
        );
    }

    Ok(output)
}

fn repo_root() -> &'static Path {
    Path::new(env!("CARGO_MANIFEST_DIR")).parent().expect("rust_cli has repository parent")
}

fn resolve_defined_name_type(
    formula: &str,
    destinations: &[DefinedNameDestination],
) -> Option<String> {
    if !destinations.is_empty() || looks_like_range_formula(formula) {
        Some("RANGE".to_string())
    } else {
        None
    }
}

fn resolve_defined_name_destinations(formula: &str) -> Vec<DefinedNameDestination> {
    let sheet_range_re =
        Regex::new(r"'(?P<quoted>[^']+)'!(?P<cells>\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)|(?P<notquoted>[^'!,][^!,:]*)!(?P<plaincells>\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)")
            .expect("valid defined name regex");

    let mut destinations = Vec::new();
    for captures in sheet_range_re.captures_iter(formula) {
        let sheet_name = captures
            .name("quoted")
            .or_else(|| captures.name("notquoted"))
            .map(|value| value.as_str().trim().to_string());
        let cell_ref = captures
            .name("cells")
            .or_else(|| captures.name("plaincells"))
            .map(|value| value.as_str().to_string());

        if let (Some(sheet), Some(cell_ref)) = (sheet_name, cell_ref) {
            destinations.push(DefinedNameDestination { sheet, cell_ref });
        }
    }

    destinations
}

fn looks_like_range_formula(formula: &str) -> bool {
    let range_re =
        Regex::new(r"!'?\$?[A-Z]+\$?\d+|!\$?[A-Z]+\$?\d+").expect("valid range detection regex");
    range_re.is_match(formula)
}

fn format_table_reference(table: &Table) -> (String, Rect) {
    let (start, end) = table.get_area();
    let rect = Rect {
        min_col: *start.get_col_num(),
        min_row: *start.get_row_num(),
        max_col: *end.get_col_num(),
        max_row: *end.get_row_num(),
    };
    (rect_to_reference(rect), rect)
}

fn rect_to_reference(rect: Rect) -> String {
    format!(
        "{}:{}",
        coordinate_from_numbers(rect.min_col, rect.min_row),
        coordinate_from_numbers(rect.max_col, rect.max_row)
    )
}

fn coordinate_from_numbers(column: u32, row: u32) -> String {
    format!("{}{}", column_number_to_letters(column), row)
}

fn column_number_to_letters(mut value: u32) -> String {
    let mut letters = Vec::new();
    while value > 0 {
        let remainder = ((value - 1) % 26) as u8;
        letters.push((b'A' + remainder) as char);
        value = (value - 1) / 26;
    }
    letters.iter().rev().collect()
}

fn build_unique_names(names: &[String]) -> Result<BTreeMap<String, String>> {
    let mut seen = HashSet::new();
    let mut unique_names = BTreeMap::new();

    for name in names {
        let file_name = uniquify_filename(make_safe_filename(name, "")?, &mut seen);
        unique_names.insert(name.clone(), file_name);
    }

    Ok(unique_names)
}

fn uniquify_filename(file_name: String, seen: &mut HashSet<String>) -> String {
    let path = Path::new(&file_name);
    let stem = path
        .file_stem()
        .map(|value| value.to_string_lossy().into_owned())
        .unwrap_or_else(|| file_name.clone());
    let suffix = path
        .extension()
        .map(|value| format!(".{}", value.to_string_lossy()))
        .unwrap_or_default();

    let mut candidate = file_name.clone();
    let mut counter = 2;

    while seen.contains(&candidate.to_lowercase()) {
        candidate = format!("{stem}_{counter}{suffix}");
        counter += 1;
    }

    seen.insert(candidate.to_lowercase());
    candidate
}

fn make_safe_filename(name: &str, suffix: &str) -> Result<String> {
    let invalid_filename_chars = Regex::new(r#"[<>:"/\\|?*\x00-\x1F]"#)?;
    let whitespace = Regex::new(r"\s+")?;

    let mut stripped = invalid_filename_chars.replace_all(name, "_").into_owned();
    stripped = stripped.trim().trim_end_matches('.').to_string();
    stripped = whitespace.replace_all(&stripped, " ").into_owned();
    if stripped.is_empty() {
        stripped = "unnamed".to_string();
    }
    Ok(format!("{stripped}{suffix}"))
}

fn write_json<T: Serialize>(path: &Path, payload: &T) -> Result<()> {
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent)?;
    }
    let mut content = serde_json::to_string_pretty(payload)?;
    content.push('\n');
    fs::write(path, content)?;
    Ok(())
}

fn write_text(path: &Path, content: &str) -> Result<()> {
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent)?;
    }
    let mut normalized = content.to_string();
    if !normalized.ends_with('\n') {
        normalized.push('\n');
    }
    fs::write(path, normalized)?;
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{
        build_unique_names, column_number_to_letters, make_safe_filename,
        resolve_defined_name_destinations, resolve_defined_name_type,
    };

    #[test]
    fn safe_filename_replaces_invalid_characters() {
        let file_name = make_safe_filename("A:/bad*name?", ".txt").unwrap();
        assert_eq!(file_name, "A__bad_name_.txt");
    }

    #[test]
    fn unique_names_add_suffixes() {
        let names = vec!["A/B".to_string(), "A:B".to_string()];
        let unique = build_unique_names(&names).unwrap();
        assert_eq!(unique.get("A/B").unwrap(), "A_B");
        assert_eq!(unique.get("A:B").unwrap(), "A_B_2");
    }

    #[test]
    fn column_letters_are_excel_compatible() {
        assert_eq!(column_number_to_letters(1), "A");
        assert_eq!(column_number_to_letters(26), "Z");
        assert_eq!(column_number_to_letters(27), "AA");
    }

    #[test]
    fn defined_name_destinations_are_parsed() {
        let destinations = resolve_defined_name_destinations("'Config Sheet'!$B$2");
        assert_eq!(destinations.len(), 1);
        assert_eq!(destinations[0].sheet, "Config Sheet");
        assert_eq!(destinations[0].cell_ref, "$B$2");
        assert_eq!(
            resolve_defined_name_type("'Config Sheet'!$B$2", &destinations).as_deref(),
            Some("RANGE")
        );
    }
}
