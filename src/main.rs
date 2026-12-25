// Two readers for VBA and Power Query: Excel automation on Windows, the workbook file
// elsewhere. The latter is compiled for tests on Windows too, so both systems check it.
#[cfg(any(windows, test))]
mod busy;
#[cfg(windows)]
mod com;
mod components;
mod details;
#[cfg(windows)]
mod excel;
#[cfg(any(windows, test))]
mod frx;
#[cfg(any(windows, test))]
mod import_file;
#[cfg(any(not(windows), test))]
mod mashup;
mod ovba;
mod package;
mod ranges;
mod secrets;
mod skill;
mod slim;
mod snapshot_dir;
#[cfg(not(windows))]
mod workbook_file;
mod xml;

use std::collections::{BTreeMap, HashSet};
use std::fs;
use std::io::Cursor;
use std::path::{Path, PathBuf};
use std::sync::LazyLock;

use anyhow::{Context, Result, bail};
use clap::{Parser, Subcommand};
use regex::Regex;
use serde::Serialize;
use serde_json::{Map, Number, Value};
use snapshot_dir::SnapshotDir;
use umya_spreadsheet::helper::date::excel_to_date_time_object;
use umya_spreadsheet::reader::xlsx;
use umya_spreadsheet::structs::EnumTrait;
use umya_spreadsheet::structs::{Cell, CellRawValue, Spreadsheet, Table, Worksheet};

/// Characters Windows forbids in file names, plus control characters.
static INVALID_FILENAME_CHARS: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r#"[<>:"/\\|?*\x00-\x1F]"#).expect("valid filename regex"));
static WHITESPACE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"\s+").expect("valid whitespace regex"));
static SHEET_RANGE: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(
        r"'(?P<quoted>[^']+)'!(?P<cells>\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)|(?P<notquoted>[^'!,][^!,:]*)!(?P<plaincells>\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)",
    )
    .expect("valid defined name regex")
});
/// Anything openpyxl's tokenizer would call a RANGE operand: a sheet-qualified
/// reference, a bare reference standing alone, a structured table reference such as
/// `TabArea[Area]`, or a sheet-qualified `#REF!` left by a deleted range.
static RANGE_REFERENCE: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(
        r"!'?\$?[A-Z]+\$?\d+|^\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?$|^[A-Za-z_][A-Za-z0-9._]*\[|!#REF!",
    )
    .expect("valid range detection regex")
});
static FUNCTION_CALL: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"^[A-Za-z][A-Za-z0-9._]*\(").expect("valid function call regex"));
/// A reference into another workbook, written as a bracketed index.
static EXTERNAL_REFERENCE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"^\[\d+\]").expect("valid external reference regex"));

/// Names Excel reserves, stored with an `_xlnm.` prefix.
const RESERVED_NAMES: [&str; 7] = [
    "Print_Area",
    "Print_Titles",
    "Criteria",
    "_FilterDatabase",
    "Extract",
    "Consolidate_Area",
    "Sheet_Title",
];
/// An elapsed-time group such as `[h]` or `[ss]`, which marks a number format as
/// a duration rather than a point in time. Mirrors openpyxl's `TIMEDELTA_RE`.
static ELAPSED_TIME_GROUP: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"(?i)\[(hh?|mm?|ss?)\]").expect("valid elapsed time regex"));

const SECONDS_PER_DAY: f64 = 86_400.0;

/// Layout version of the exported snapshot.
///
/// Bump this whenever the exported files change shape, so an older binary refuses a
/// newer snapshot instead of silently rewriting it in the old format. It is written
/// into `workbook.json`, which is the only place a reader can find it.
const SNAPSHOT_FORMAT_VERSION: u32 = 2;

#[derive(Parser)]
#[command(
    name = "excel-skill-cli",
    version,
    about = "Put an Excel workbook under version control.\n\n\
             `export` writes the workbook out as diff-friendly files — VBA, Power \
             Query, defined names, sheet tables and populated non-table cells. \
             `import-vba` writes VBA source from such a snapshot back into a workbook."
)]
struct Cli {
    #[command(subcommand)]
    command: Commands,
}

#[derive(Subcommand)]
enum Commands {
    /// Export a workbook into a folder of diff-friendly files.
    ///
    /// The output folder is replaced as a whole on every run, so items deleted in
    /// Excel disappear from Git too — keep nothing of your own in it. The workbook is
    /// read from disk and never modified, so save it in Excel first. On Windows this needs
    /// Microsoft Excel; elsewhere everything is read from the file, without UserForms.
    Export {
        /// The .xlsm or .xlsx workbook to export.
        workbook: PathBuf,
        /// Destination folder for the snapshot. Recreated on every run.
        #[arg(short, long)]
        output: PathBuf,
    },

    /// Import VBA source from a snapshot back into a workbook.
    ///
    /// Works only on Windows with Microsoft Excel; elsewhere it stops with an error.
    ///
    /// Only VBA is imported: Power Query, sheet data, tables and defined names in a
    /// snapshot are export-only. The workbook does not need to be closed — if it is
    /// open, the import goes into that open copy. Either way the workbook is saved
    /// afterwards, which also commits any unsaved edits it had.
    ImportVba {
        /// The .xlsm workbook to import into.
        workbook: PathBuf,
        /// A folder produced by `export`, containing workbook.json and macros\.
        #[arg(short, long)]
        input: PathBuf,
    },

    /// Install the AI agent skill that teaches an agent to drive this tool.
    ///
    /// The skill is carried inside this binary, so it always matches the installed
    /// version. Re-running replaces the previous copy, which is what keeps an update
    /// from leaving a stale skill behind. By default it goes into
    /// `.claude/skills` of the current directory; agents pick it up on their next
    /// start, not while running.
    Skill {
        /// Install for every project, under .claude/skills in your home directory.
        #[arg(long, conflicts_with_all = ["dir", "print"])]
        global: bool,

        /// Install into this skills directory instead of the default.
        #[arg(long, conflicts_with = "print")]
        dir: Option<PathBuf>,

        /// Write the skill to stdout instead of installing it.
        #[arg(long)]
        print: bool,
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
    /// Kept first so it is trivially greppable, and so a reader can decide whether it
    /// understands the rest of the file before parsing it.
    format_version: u32,
    /// Which build produced this snapshot. Shows up as a one-line diff when a client
    /// upgrades, which is how a version change becomes visible in Git history.
    generated_by: String,
    workbook: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    protection: Option<Value>,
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

/// Field order is part of the snapshot format — changing it rewrites every
/// `defined_names/data.json` in every committed snapshot.
#[derive(Serialize)]
struct DefinedNameEntry {
    name: String,
    scope: String,
    formula: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    destinations: Option<Vec<DefinedNameDestination>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    comment: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    description: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    hidden: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    function: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    vb_procedure: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    xlm: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    workbook_parameter: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    is_external: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    is_reserved: Option<String>,
    #[serde(rename = "type", skip_serializing_if = "Option::is_none")]
    defined_name_type: Option<String>,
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
            let workbook = absolute_path(&workbook)?;
            let output = absolute_path(&output)?;
            export_workbook(&workbook, &output)?;
            println!("Exported workbook snapshot to {}", output.display());
        }
        Commands::ImportVba { workbook, input } => {
            let workbook = absolute_path(&workbook)?;
            let input = absolute_path(&input)?;
            import_vba_project(&workbook, &input)?;
            println!(
                "Imported VBA components from {} into {}",
                input.display(),
                workbook.display()
            );
        }
        Commands::Skill { global, dir, print } => {
            if print {
                skill::print_to_stdout();
                return Ok(());
            }

            let skills_dir = match dir {
                Some(dir) => absolute_path(&dir)?,
                None => skill::default_directory(global)?,
            };
            let installed = skill::install(&skills_dir)?;

            for removed in &installed.removed {
                println!("Removed the superseded skill at {}", removed.display());
            }
            println!("Installed the skill to {}", installed.path.display());
            println!("Agents pick up skills when they start, so restart yours.");
        }
    }

    Ok(())
}

#[cfg(windows)]
use excel::import_vba_project;

/// Writing a VBA project takes Excel; refuse before touching anything.
#[cfg(not(windows))]
fn import_vba_project(workbook_path: &Path, _input_dir: &Path) -> Result<()> {
    bail!(
        "import-vba works only on Windows with Microsoft Excel. {} was not changed. \
         Commit the snapshot and run import-vba on a Windows machine.",
        workbook_path.display()
    )
}

/// Resolves a path against the current directory without requiring it to exist,
/// the equivalent of Python's `Path.resolve()`.
///
/// Every path that reaches Excel must be absolute: Excel resolves relative paths
/// against its own working directory, so `--output .\snapshot` would otherwise
/// scatter exported VBA files somewhere else entirely.
pub(crate) fn absolute_path(path: &Path) -> Result<PathBuf> {
    std::path::absolute(path).with_context(|| format!("Failed to resolve path: {}", path.display()))
}

fn export_workbook(workbook_path: &Path, output_dir: &Path) -> Result<()> {
    if !workbook_path.exists() {
        bail!("Workbook not found: {}", workbook_path.display());
    }

    let snapshot = SnapshotDir::create(workbook_path, output_dir)?;
    #[cfg(not(windows))]
    let sources = workbook_file::WorkbookSources::read(workbook_path)?;
    #[cfg(not(windows))]
    sources.refuse_to_drop_forms(output_dir)?;
    // From here on everything goes into the new folder.
    let previous_dir = output_dir;
    let output_dir = snapshot.path();
    let mut manifest = export_files(workbook_path, output_dir)?;

    #[cfg(windows)]
    {
        let com_artifacts = excel::export_com_artifacts(workbook_path, output_dir)?;
        manifest.vba_components = com_artifacts.vba_components;
        manifest.power_queries = com_artifacts.power_queries;
        export_vba_project(workbook_path, output_dir);
    }
    #[cfg(not(windows))]
    {
        manifest.vba_components = sources.export_vba_components(output_dir)?;
        manifest.power_queries = sources.export_power_queries(output_dir)?;
        if let Some(project) = &sources.project {
            details::export_vba_project(project, output_dir)?;
        }
    }

    write_json(&output_dir.join("workbook.json"), &manifest)?;
    // Must happen before the old snapshot is replaced — that destroys the evidence.
    warn_on_format_change(previous_dir);
    snapshot.replace_previous()
}

/// References and the code of forms, from the file as on Linux. Excel has exported the
/// modules already, so a project this reader does not understand is no reason to fail.
#[cfg(windows)]
fn export_vba_project(workbook_path: &Path, output_dir: &Path) {
    let export = || -> Result<()> {
        let mut package = package::Package::open(workbook_path)?;
        let part = package
            .relationships(package::WORKBOOK_PART)?
            .into_iter()
            .find(|relationship| relationship.kind == "vbaProject");
        let Some(part) = part else { return Ok(()) };
        let bytes = package
            .bytes(&part.target)?
            .with_context(|| format!("{} is missing", part.target))?;
        details::export_vba_project(&ovba::read_project(bytes)?, output_dir)
    };
    if let Err(error) = export() {
        eprintln!(
            "warning: the references of the VBA project and the code of its forms are not in \
             this snapshot: {error:#}"
        );
    }
}

/// Exports all that is read from the file itself on every system.
fn export_files(workbook_path: &Path, output_dir: &Path) -> Result<WorkbookManifest> {
    // Read the package itself for what umya cannot report; see the `package` module.
    let mut package = package::Package::open(workbook_path)?;
    let unreadable = || format!("Failed to read {}", workbook_path.display());
    let parts = package::read(&mut package).with_context(unreadable)?;
    let sheet_parts: Vec<String> = parts.sheet_parts.values().cloned().collect();
    let slim = slim::workbook(&mut package, &sheet_parts).with_context(unreadable)?;
    let workbook = read_spreadsheet(slim).with_context(unreadable)?;

    let sheet_names: Vec<String> = workbook
        .get_sheet_collection()
        .iter()
        .map(|sheet| sheet.get_name().to_string())
        .collect();
    let sheet_directories = build_unique_names(&sheet_names);

    write_json(
        &output_dir.join("defined_names").join("data.json"),
        &export_defined_names(&sheet_names, &parts),
    )?;

    let details = details::export_workbook(&mut package, output_dir)?;

    let mut manifest = WorkbookManifest {
        format_version: SNAPSHOT_FORMAT_VERSION,
        generated_by: format!("excel-skill-cli {}", env!("CARGO_PKG_VERSION")),
        workbook: workbook_path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .unwrap_or_else(|| workbook_path.display().to_string()),
        protection: details.protection.clone(),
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

        let empty_strings = EmptyStringCells::for_sheet(&parts, sheet.get_name());
        let tables = export_sheet_tables(sheet, &sheet_dir, &empty_strings)?;
        let free_cells = export_sheet_free_cells(sheet, &tables.areas, &empty_strings);
        let sheet_manifest = build_sheet_manifest(
            sheet,
            relative_path.clone(),
            tables.manifest,
            parts.pivot_ranges_for(sheet.get_name()),
        );

        write_json(&sheet_dir.join("tables.json"), &tables.payload)?;
        write_json(&sheet_dir.join("data.json"), &free_cells)?;
        write_json(&sheet_dir.join("sheet.json"), &sheet_manifest)?;
        if let Some(part) = parts.sheet_parts.get(sheet.get_name()) {
            details::export_sheet(&mut package, &details, sheet.get_name(), part, &sheet_dir)?;
        }

        manifest.worksheets.push(WorksheetEntry {
            name: sheet.get_name().to_string(),
            path: relative_path,
            state: sheet.get_state().get_value_string().to_string(),
            tables: sheet_manifest
                .tables
                .iter()
                .map(|table| table.name.clone())
                .collect(),
        });
    }

    Ok(manifest)
}

/// umya panics on many kinds of damage instead of returning an error.
fn read_spreadsheet(contents: Cursor<Vec<u8>>) -> Result<Spreadsheet> {
    let hook = std::panic::take_hook();
    std::panic::set_hook(Box::new(|_| {}));
    let result = std::panic::catch_unwind(|| {
        let mut workbook = xlsx::read_reader(contents, true)?;
        workbook.read_sheet_collection();
        anyhow::Ok(workbook)
    });
    std::panic::set_hook(hook);

    result.unwrap_or_else(|_| bail!("the workbook is damaged"))
}

/// Warns when the folder already holds a snapshot written in a different format.
///
/// Re-exporting rewrites every file, so a format change shows up in Git as if all the
/// content changed. Saying so up front is the difference between "expected, one-time"
/// and an afternoon spent hunting a phantom regression.
fn warn_on_format_change(output_dir: &Path) {
    let Ok(contents) = fs::read(output_dir.join("workbook.json")) else {
        return;
    };
    let Ok(existing) = serde_json::from_slice::<Value>(&contents) else {
        return;
    };

    // A snapshot written before the field existed reports 0.
    let existing_version = existing
        .get("format_version")
        .and_then(Value::as_u64)
        .unwrap_or(0);

    if existing_version != u64::from(SNAPSHOT_FORMAT_VERSION) {
        eprintln!(
            "warning: the existing snapshot is in format {existing_version}, writing format {SNAPSHOT_FORMAT_VERSION}.\n\
             warning: the resulting diff is a one-time format change, not necessarily a change to the workbook."
        );
    }
}

/// Defined names come straight from `xl/workbook.xml` rather than from umya, which
/// drops most of their attributes and rewrites the formula.
fn export_defined_names(
    sheet_names: &[String],
    parts: &package::WorkbookParts,
) -> Vec<DefinedNameEntry> {
    let mut entries: Vec<DefinedNameEntry> = parts
        .defined_names
        .iter()
        .map(|defined_name| serialize_defined_name(sheet_names, defined_name))
        .collect();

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

fn serialize_defined_name(
    sheet_names: &[String],
    defined_name: &package::RawDefinedName,
) -> DefinedNameEntry {
    let scope = match defined_name.local_sheet_id {
        None => "workbook".to_string(),
        Some(index) => sheet_names
            .get(index)
            .cloned()
            .unwrap_or_else(|| format!("sheet#{index}")),
    };
    let formula = defined_name.formula.clone();
    let destinations = resolve_defined_name_destinations(&formula);
    let defined_name_type = resolve_defined_name_type(&formula, &destinations);

    DefinedNameEntry {
        name: defined_name.name.clone(),
        scope,
        destinations: if destinations.is_empty() {
            None
        } else {
            Some(destinations)
        },
        comment: defined_name.comment.clone(),
        description: defined_name.description.clone(),
        hidden: flag_or_none(defined_name.hidden),
        function: flag_or_none(defined_name.function),
        vb_procedure: flag_or_none(defined_name.vb_procedure),
        xlm: flag_or_none(defined_name.xlm),
        workbook_parameter: flag_or_none(defined_name.workbook_parameter),
        is_external: flag_or_none(EXTERNAL_REFERENCE.is_match(&formula)),
        is_reserved: resolve_reserved_name(&defined_name.name),
        defined_name_type,
        formula,
    }
}

/// The exporter omits false flags, matching how the Python side skips values in
/// `(None, False, "")`.
fn flag_or_none(value: bool) -> Option<bool> {
    value.then_some(true)
}

/// openpyxl reports the bare reserved name behind an `_xlnm.` prefix.
fn resolve_reserved_name(name: &str) -> Option<String> {
    let reserved = name.strip_prefix("_xlnm.")?;
    RESERVED_NAMES
        .contains(&reserved)
        .then(|| reserved.to_string())
}

/// The cells on one worksheet that hold an empty string.
///
/// umya reports those as blank, so their coordinates are read from the package and
/// re-applied here. Without it the value is lost outright, and inside a table column
/// every later value shifts up a row.
#[derive(Clone, Copy, Default)]
struct EmptyStringCells<'a> {
    coordinates: Option<&'a HashSet<String>>,
}

impl<'a> EmptyStringCells<'a> {
    fn for_sheet(parts: &'a package::WorkbookParts, sheet_name: &str) -> Self {
        Self {
            coordinates: parts.empty_string_cells.get(sheet_name),
        }
    }

    fn contains(&self, coordinate: &str) -> bool {
        self.coordinates
            .is_some_and(|coordinates| coordinates.contains(coordinate))
    }
}

/// What a cell contributes to the snapshot, or `None` when it is genuinely blank.
fn resolve_cell_value(
    sheet: &Worksheet,
    column: u32,
    row: u32,
    empty_strings: &EmptyStringCells,
) -> Option<Value> {
    let populated = sheet
        .get_cell((column, row))
        .filter(|cell| !cell_value_is_empty(cell));

    if let Some(cell) = populated {
        return Some(normalize_cell_value(cell));
    }

    empty_strings
        .contains(&coordinate_from_numbers(column, row))
        .then(|| Value::String(String::new()))
}

/// What one worksheet's tables contribute to the snapshot.
struct SheetTables {
    /// The `tables.json` payload, keyed by table name.
    payload: Map<String, Value>,
    /// Areas covered by a table, which the free-cell export must skip.
    areas: Vec<Rect>,
    /// The table entries listed in `sheet.json`.
    manifest: Vec<SheetTableManifest>,
}

fn export_sheet_tables(
    sheet: &Worksheet,
    sheet_dir: &Path,
    empty_strings: &EmptyStringCells,
) -> Result<SheetTables> {
    // Sorting by name keeps the snapshot stable: adding one table then adds a
    // single entry instead of shifting everything that followed it in read order.
    let mut tables: Vec<&Table> = sheet.get_tables().iter().collect();
    tables.sort_by_key(|table| table.get_name().to_lowercase());

    let table_names: Vec<String> = tables
        .iter()
        .map(|table| table.get_name().to_string())
        .collect();
    let table_directories = build_unique_names(&table_names);

    let mut payload = Map::new();
    let mut areas = Vec::new();
    let mut manifest_tables = Vec::new();

    for table in tables {
        let (reference, rect) = format_table_reference(table);
        areas.push(rect);

        let table_name = table.get_name().to_string();
        let table_folder_name = table_directories
            .get(&table_name)
            .context("Missing unique table directory")?;
        let table_value = serialize_table(
            sheet,
            sheet_dir,
            table,
            table_folder_name,
            rect,
            empty_strings,
        )?;

        payload.insert(table_name.clone(), table_value);
        manifest_tables.push(SheetTableManifest {
            name: table_name,
            reference,
        });
    }

    Ok(SheetTables {
        payload,
        areas,
        manifest: manifest_tables,
    })
}

fn serialize_table(
    sheet: &Worksheet,
    sheet_dir: &Path,
    table: &Table,
    table_folder_name: &str,
    rect: Rect,
    empty_strings: &EmptyStringCells,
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
            let file_name =
                uniquify_filename(make_safe_filename(&column_name, ".txt"), &mut seen_files);
            let relative_formula_path = format!("{table_folder_name}/{file_name}");
            // Multi-line calculated formulas carry leading whitespace and CRLF.
            let formula_text = normalize_newlines(formula);
            write_text(&sheet_dir.join(&relative_formula_path), formula_text.trim()).with_context(
                || {
                    format!(
                        "Cannot write column '{column_name}' of table '{}'",
                        table.get_name()
                    )
                },
            )?;
            columns.insert(column_name.clone(), Value::String(relative_formula_path));

            let column_overrides =
                collect_manual_overrides(sheet, rect, offset as u32, empty_strings);
            if !column_overrides.is_empty() {
                overrides.insert(column_name.clone(), serde_json::to_value(column_overrides)?);
            }
        } else {
            let values = collect_table_column_values(sheet, rect, offset as u32, empty_strings);
            columns.insert(column_name.clone(), Value::Array(values));
        }
    }

    entry.insert("columns".to_string(), Value::Object(columns));
    if !overrides.is_empty() {
        entry.insert("overrides".to_string(), Value::Object(overrides));
    }

    Ok(Value::Object(entry))
}

/// A table column's values, positionally, with the blank tail removed.
///
/// A blank inside the data stays as null so every value keeps the row it belongs
/// to. Tables are routinely sized far beyond their content, so the trailing run of
/// blanks is dropped rather than padding the snapshot with hundreds of nulls.
fn collect_table_column_values(
    sheet: &Worksheet,
    rect: Rect,
    offset: u32,
    empty_strings: &EmptyStringCells,
) -> Vec<Value> {
    let mut values = Vec::new();
    let column = rect.min_col + offset;

    for row in (rect.min_row + 1)..=rect.max_row {
        values.push(resolve_cell_value(sheet, column, row, empty_strings).unwrap_or(Value::Null));
    }

    while values.last().is_some_and(Value::is_null) {
        values.pop();
    }

    values
}

fn collect_manual_overrides(
    sheet: &Worksheet,
    rect: Rect,
    offset: u32,
    empty_strings: &EmptyStringCells,
) -> Vec<FreeCell> {
    let mut overrides = Vec::new();
    let column = rect.min_col + offset;

    for row in (rect.min_row + 1)..=rect.max_row {
        // A formula is the column's own calculated one, not a manual override.
        if sheet
            .get_cell((column, row))
            .is_some_and(|cell| cell.is_formula())
        {
            continue;
        }

        if let Some(value) = resolve_cell_value(sheet, column, row, empty_strings) {
            overrides.push(FreeCell {
                cell: coordinate_from_numbers(column, row),
                value,
            });
        }
    }

    overrides
}

fn export_sheet_free_cells(
    sheet: &Worksheet,
    excluded_ranges: &[Rect],
    empty_strings: &EmptyStringCells,
) -> Vec<FreeCell> {
    let mut exported = Vec::new();

    for cell in sheet.get_cell_collection_sorted() {
        let row = *cell.get_coordinate().get_row_num();
        let column = *cell.get_coordinate().get_col_num();
        if excluded_ranges
            .iter()
            .any(|rect| rect.contains(row, column))
        {
            continue;
        }

        let coordinate = cell.get_coordinate().get_coordinate();
        let value = if cell_value_is_empty(cell) {
            if !empty_strings.contains(&coordinate) {
                continue;
            }
            Value::String(String::new())
        } else {
            normalize_cell_value(cell)
        };

        exported.push(FreeCell {
            cell: coordinate,
            value,
        });
    }

    exported
}

fn build_sheet_manifest(
    sheet: &Worksheet,
    relative_path: String,
    tables: Vec<SheetTableManifest>,
    pivot_ranges: Vec<String>,
) -> SheetManifest {
    let bounds = sheet_bounds(sheet);

    SheetManifest {
        name: sheet.get_name().to_string(),
        path: relative_path,
        state: sheet.get_state().get_value_string().to_string(),
        dimensions: format!(
            "{}:{}",
            coordinate_from_numbers(bounds.min_col, bounds.min_row),
            coordinate_from_numbers(bounds.max_col, bounds.max_row)
        ),
        max_row: bounds.max_row,
        max_column: bounds.max_col,
        has_structured_ranges: !tables.is_empty(),
        tables,
        pivot_ranges,
    }
}

/// The populated range of a worksheet, following openpyxl rather than umya:
/// openpyxl spans the cells that actually exist instead of always anchoring at
/// A1, and reports a 1x1 range for a sheet with no cells at all.
fn sheet_bounds(sheet: &Worksheet) -> Rect {
    let mut bounds: Option<Rect> = None;

    for cell in sheet.get_cell_collection_sorted() {
        let row = *cell.get_coordinate().get_row_num();
        let column = *cell.get_coordinate().get_col_num();

        bounds = Some(match bounds {
            None => Rect {
                min_col: column,
                min_row: row,
                max_col: column,
                max_row: row,
            },
            Some(current) => Rect {
                min_col: current.min_col.min(column),
                min_row: current.min_row.min(row),
                max_col: current.max_col.max(column),
                max_row: current.max_row.max(row),
            },
        });
    }

    bounds.unwrap_or(Rect {
        min_col: 1,
        min_row: 1,
        max_col: 1,
        max_row: 1,
    })
}

fn normalize_cell_value(cell: &Cell) -> Value {
    if cell.is_formula() {
        return Value::String(format!("={}", normalize_newlines(cell.get_formula())));
    }

    match cell.get_raw_value() {
        // Booleans are typed in the sheet XML, so they must be read from the raw
        // value: a text cell containing the word "TRUE" is a string, not `true`.
        CellRawValue::Bool(value) => Value::Bool(*value),
        CellRawValue::Numeric(number) => normalize_numeric_value(cell, *number),
        CellRawValue::Empty => Value::Null,
        // Strings, rich text and error values all export as their text; going
        // through `get_value` keeps lazily-loaded shared strings working.
        _ => Value::String(normalize_newlines(&cell.get_value())),
    }
}

/// Collapses CRLF to LF in text that came out of the sheet XML.
///
/// XML parsers are required to normalize line endings, which openpyxl gets for
/// free; the quick-xml reader under umya returns them as written, so multi-line
/// formulas arrive with Excel's CRLF. Text that came from COM is deliberately
/// left alone — the Python exporter does not normalize that either.
fn normalize_newlines(text: &str) -> String {
    if !text.contains('\r') {
        return text.to_string();
    }
    text.replace("\r\n", "\n").replace('\r', "\n")
}

/// Excel stores dates as serial numbers, and only the cell's number format says
/// whether a number *is* a date. openpyxl resolves this while reading, so the
/// Python exporter writes ISO-8601 strings — this reproduces that decision.
fn normalize_numeric_value(cell: &Cell, number: f64) -> Value {
    let Some(number_format) = cell.get_style().get_number_format() else {
        return json_number(number);
    };
    let format_code = number_format.get_format_code();

    if !is_date_format(format_code) {
        return json_number(number);
    }
    if is_timedelta_format(format_code) {
        // An elapsed-time format is a duration, not a point in time: openpyxl
        // reads it as a timedelta, which the exporter records as seconds — and
        // `total_seconds()` is always a float, so keep it one here too.
        return Number::from_f64(number * SECONDS_PER_DAY).map_or(Value::Null, Value::Number);
    }
    Value::String(format_excel_serial(number))
}

/// Only the first section of a `positive;negative;zero;text` format applies to
/// the positive numbers that date serials are.
fn first_format_section(format_code: &str) -> &str {
    format_code.split(';').next().unwrap_or(format_code)
}

/// Ported from openpyxl's `is_date_format` so both exporters classify a cell the
/// same way: a format is a date if it contains an unescaped date letter outside
/// quoted literals and locale groups.
fn is_date_format(format_code: &str) -> bool {
    let stripped = strip_number_format_literals(first_format_section(format_code));

    let mut previous = '\0';
    for character in stripped.chars() {
        // `_` and `\` escape the following character into literal text.
        let escaped = previous == '_' || previous == '\\';
        if !escaped && matches!(character.to_ascii_lowercase(), 'd' | 'm' | 'y' | 'h' | 's') {
            return true;
        }
        previous = character;
    }

    false
}

fn is_timedelta_format(format_code: &str) -> bool {
    ELAPSED_TIME_GROUP.is_match(first_format_section(format_code))
}

/// Removes the parts of a number format that must not be scanned for date
/// letters: quoted literals like `" days"` and bracketed locale or colour groups
/// like `[$-409]`. Elapsed-time groups such as `[h]` are kept on purpose — those
/// letters *are* date parts. Mirrors openpyxl's `STRIP_RE`, which relies on a
/// lookahead the `regex` crate does not support.
fn strip_number_format_literals(section: &str) -> String {
    let mut kept = String::with_capacity(section.len());
    let mut rest = section;

    while let Some(position) = rest.find(['"', '[']) {
        kept.push_str(&rest[..position]);
        let tail = &rest[position..];

        let quoted = tail.starts_with('"');
        let group_end = match tail.strip_prefix('"') {
            Some(after_quote) => after_quote.find('"').map(|index| index + 2),
            None => tail.find(']').map(|index| index + 1),
        };

        let Some(group_end) = group_end else {
            // Unterminated literal: everything left is literal text.
            return kept;
        };

        if !quoted && is_elapsed_time_group(&tail[..group_end]) {
            kept.push_str(&tail[..group_end]);
        }
        rest = &tail[group_end..];
    }

    kept.push_str(rest);
    kept
}

fn is_elapsed_time_group(group: &str) -> bool {
    let inner = group
        .trim_start_matches('[')
        .trim_end_matches(']')
        .to_ascii_lowercase();
    matches!(inner.as_str(), "h" | "hh" | "m" | "mm" | "s" | "ss")
}

/// Formats a date serial the way `datetime.isoformat()` does, so both exporters
/// agree: a value below one whole day is a bare time, anything else a timestamp.
fn format_excel_serial(serial: f64) -> String {
    if (0.0..1.0).contains(&serial) {
        let total_seconds = (serial * SECONDS_PER_DAY).round() as i64;
        return format!(
            "{:02}:{:02}:{:02}",
            total_seconds / 3600,
            (total_seconds / 60) % 60,
            total_seconds % 60
        );
    }

    excel_to_date_time_object(&serial, None)
        .format("%Y-%m-%dT%H:%M:%S")
        .to_string()
}

/// Keeps integral values as JSON integers so snapshots do not grow a `.0`
/// suffix, matching how openpyxl casts numbers out of the sheet XML.
fn json_number(number: f64) -> Value {
    if number.fract() == 0.0 && number >= i64::MIN as f64 && number <= i64::MAX as f64 {
        return Value::Number(Number::from(number as i64));
    }
    Number::from_f64(number).map_or(Value::Null, Value::Number)
}

fn cell_value_is_empty(cell: &Cell) -> bool {
    !cell.is_formula() && matches!(cell.get_raw_value(), CellRawValue::Empty)
}

/// Classifies a defined name the way openpyxl's `DefinedName.type` does, by the
/// kind of the formula's first token.
///
/// openpyxl runs a full formula tokenizer for this; reproducing that is out of
/// scope, so this recognises the operand kinds that actually occur in workbooks
/// and reports nothing when the formula is something more elaborate.
fn resolve_defined_name_type(
    formula: &str,
    destinations: &[DefinedNameDestination],
) -> Option<String> {
    let formula = formula.trim();
    let kind = if !destinations.is_empty() || looks_like_range_formula(formula) {
        "RANGE"
    } else if formula.starts_with('"') {
        "TEXT"
    } else if formula.starts_with('#') {
        "ERROR"
    } else if formula.eq_ignore_ascii_case("TRUE") || formula.eq_ignore_ascii_case("FALSE") {
        "LOGICAL"
    } else if starts_with_number(formula) {
        "NUMBER"
    } else if FUNCTION_CALL.is_match(formula) {
        "FUNC"
    } else {
        return None;
    };

    Some(kind.to_string())
}

fn starts_with_number(formula: &str) -> bool {
    formula
        .chars()
        .next()
        .is_some_and(|character| character.is_ascii_digit() || character == '.')
}

fn resolve_defined_name_destinations(formula: &str) -> Vec<DefinedNameDestination> {
    let mut destinations = Vec::new();
    for captures in SHEET_RANGE.captures_iter(formula) {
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
    RANGE_REFERENCE.is_match(formula)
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

pub(crate) fn coordinate_from_numbers(column: u32, row: u32) -> String {
    format!("{}{}", column_number_to_letters(column), row)
}

pub(crate) fn column_number_to_letters(mut value: u32) -> String {
    let mut letters = Vec::new();
    while value > 0 {
        let remainder = ((value - 1) % 26) as u8;
        letters.push((b'A' + remainder) as char);
        value = (value - 1) / 26;
    }
    letters.iter().rev().collect()
}

pub(crate) fn build_unique_names(names: &[String]) -> BTreeMap<String, String> {
    let mut seen = HashSet::new();
    let mut unique_names = BTreeMap::new();

    for name in names {
        let file_name = uniquify_filename(make_safe_filename(name, ""), &mut seen);
        unique_names.insert(name.clone(), file_name);
    }

    unique_names
}

pub(crate) fn uniquify_filename(file_name: String, seen: &mut HashSet<String>) -> String {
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

pub(crate) fn make_safe_filename(name: &str, suffix: &str) -> String {
    let mut stripped = INVALID_FILENAME_CHARS.replace_all(name, "_").into_owned();
    stripped = stripped.trim().trim_end_matches('.').to_string();
    stripped = WHITESPACE.replace_all(&stripped, " ").into_owned();
    if stripped.is_empty() {
        stripped = "unnamed".to_string();
    }
    format!("{stripped}{suffix}")
}

pub(crate) fn write_json<T: Serialize>(path: &Path, payload: &T) -> Result<()> {
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent)?;
    }
    let mut content = serde_json::to_string_pretty(payload)?;
    content.push('\n');
    fs::write(path, content)?;
    Ok(())
}

pub(crate) fn write_text(path: &Path, content: &str) -> Result<()> {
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
        build_unique_names, column_number_to_letters, format_excel_serial, is_date_format,
        is_timedelta_format, json_number, make_safe_filename, resolve_defined_name_destinations,
        resolve_defined_name_type,
    };

    #[test]
    fn safe_filename_replaces_invalid_characters() {
        let file_name = make_safe_filename("A:/bad*name?", ".txt");
        assert_eq!(file_name, "A__bad_name_.txt");
    }

    #[test]
    fn unique_names_add_suffixes() {
        let names = vec!["A/B".to_string(), "A:B".to_string()];
        let unique = build_unique_names(&names);
        assert_eq!(unique.get("A/B").unwrap(), "A_B");
        assert_eq!(unique.get("A:B").unwrap(), "A_B_2");
    }

    #[test]
    fn date_formats_are_recognised() {
        assert!(is_date_format("yyyy-mm-dd"));
        assert!(is_date_format("mm-dd-yy"));
        assert!(is_date_format("h:mm:ss"));
        // A locale prefix must not make the format look non-date, an elapsed-time
        // group must still count as one, and a trailing `@` does not disqualify it.
        assert!(is_date_format("[$-409]dd/mm/yyyy"));
        assert!(is_date_format("[h]:mm"));
        assert!(is_date_format("yy/mm/dd@"));
    }

    #[test]
    fn non_date_formats_are_rejected() {
        assert!(!is_date_format("General"));
        assert!(!is_date_format("#,##0.00"));
        assert!(!is_date_format("@"));
        // Date letters inside a quoted literal are text, and an escaped one is
        // literal too — openpyxl ignores both.
        assert!(!is_date_format(r#"0" days""#));
        assert!(!is_date_format(r"0\d"));
        assert!(!is_date_format(
            r#"_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)"#
        ));
    }

    #[test]
    fn elapsed_time_formats_are_durations() {
        assert!(is_timedelta_format("[h]:mm"));
        assert!(is_timedelta_format("[mm]:ss"));
        // A plain time is a point in time, not a duration.
        assert!(!is_timedelta_format("h:mm:ss"));
        assert!(!is_timedelta_format("yyyy-mm-dd"));
    }

    #[test]
    fn date_serials_match_python_isoformat() {
        // Integral serials become timestamps at midnight, fractions below one
        // day become bare times, and serial 1 is 1900-01-01 in Excel's calendar.
        assert_eq!(format_excel_serial(45000.0), "2023-03-15T00:00:00");
        assert_eq!(format_excel_serial(45000.5), "2023-03-15T12:00:00");
        assert_eq!(format_excel_serial(0.5), "12:00:00");
        assert_eq!(format_excel_serial(0.0), "00:00:00");
        assert_eq!(format_excel_serial(1.0), "1900-01-01T00:00:00");
    }

    #[test]
    fn integral_numbers_stay_integers() {
        assert_eq!(json_number(5.0).to_string(), "5");
        assert_eq!(json_number(-5.0).to_string(), "-5");
        assert_eq!(json_number(2.5).to_string(), "2.5");
        assert!(json_number(f64::NAN).is_null());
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
