from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any, Iterable

import openpyxl
from openpyxl.formula import Tokenizer
from openpyxl.utils.cell import SHEETRANGE_RE
from openpyxl.workbook import Workbook
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.formula import ArrayFormula
import win32com.client


INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1F]')
WHITESPACE_RE = re.compile(r"\s+")

VBEXT_COMPONENT_TYPES = {
    1: "standard_module",
    2: "class_module",
    3: "form",
    100: "document_module",
}

VBEXT_FILE_SUFFIXES = {
    1: ".bas",
    2: ".cls",
    3: ".frm",
    100: ".cls",
}


@dataclass(frozen=True)
class Rect:
    min_col: int
    min_row: int
    max_col: int
    max_row: int

    def contains(self, row: int, column: int) -> bool:
        return (
            self.min_row <= row <= self.max_row
            and self.min_col <= column <= self.max_col
        )


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.command is None:
        parser.print_help()
        return 1

    try:
        if args.command == "export":
            workbook_path = Path(args.workbook).expanduser().resolve()
            output_dir = Path(args.output).expanduser().resolve()
            export_workbook(workbook_path=workbook_path, output_dir=output_dir)
            print(f"Exported workbook snapshot to {output_dir}")
            return 0

        if args.command == "import-vba":
            workbook_path = Path(args.workbook).expanduser().resolve()
            input_dir = Path(args.input).expanduser().resolve()
            import_vba_project(workbook_path=workbook_path, input_dir=input_dir)
            print(f"Imported VBA components from {input_dir} into {workbook_path}")
            return 0
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    parser.print_help()
    return 1


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Export an Excel workbook into diff-friendly files: VBA, Power Query, "
            "named ranges, sheet tables, and populated non-table cells."
        )
    )
    subparsers = parser.add_subparsers(dest="command")

    export_parser = subparsers.add_parser(
        "export",
        help="Export workbook contents into a folder structure that works well with Git diff.",
    )
    export_parser.add_argument("workbook", help="Path to the source .xlsm/.xlsx workbook.")
    export_parser.add_argument(
        "-o",
        "--output",
        required=True,
        help="Destination folder for the exported workbook snapshot.",
    )

    import_parser = subparsers.add_parser(
        "import-vba",
        help="Import VBA components from an exported snapshot back into a workbook.",
    )
    import_parser.add_argument("workbook", help="Path to the target .xlsm workbook.")
    import_parser.add_argument(
        "-i",
        "--input",
        required=True,
        help="Source folder containing workbook.json and macros\\ from a previous export.",
    )

    return parser


def export_workbook(workbook_path: Path, output_dir: Path) -> None:
    if not workbook_path.exists():
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")

    recreate_directory(output_dir)

    workbook = openpyxl.load_workbook(
        workbook_path,
        data_only=False,
        keep_vba=True,
        keep_links=True,
    )

    try:
        sheet_directories = build_unique_names(workbook.sheetnames)

        workbook_manifest = {
            "workbook": workbook_path.name,
            "worksheets": [],
        }

        write_json(output_dir / "defined_names" / "data.json", export_defined_names(workbook))
        export_worksheets(
            workbook=workbook,
            output_dir=output_dir,
            sheet_directories=sheet_directories,
            workbook_manifest=workbook_manifest,
        )
    finally:
        workbook.close()

    workbook_manifest["vba_components"] = export_vba_components(
        workbook_path=workbook_path,
        output_dir=output_dir,
    )
    workbook_manifest["power_queries"] = export_power_queries(
        workbook_path=workbook_path,
        output_dir=output_dir,
    )

    write_json(output_dir / "workbook.json", workbook_manifest)


def recreate_directory(path: Path) -> None:
    if path.exists():
        if path.is_dir():
            shutil.rmtree(path)
        else:
            path.unlink()
    path.mkdir(parents=True, exist_ok=True)


def export_defined_names(workbook: Workbook) -> list[dict[str, Any]]:
    scoped_names = [("workbook", defined_name) for defined_name in workbook.defined_names.values()]

    # openpyxl keeps a sheet-scoped name on the worksheet itself rather than in
    # workbook.defined_names, so reading only the workbook loses all of them.
    for sheet in workbook.worksheets:
        scoped_names.extend(
            (sheet.title, defined_name) for defined_name in sheet.defined_names.values()
        )

    scoped_names.sort(
        key=lambda item: (
            str(getattr(item[1], "name", "")).lower(),
            item[0].lower(),
            str(getattr(item[1], "attr_text", "")).lower(),
        )
    )

    return [serialize_defined_name(scope, defined_name) for scope, defined_name in scoped_names]


def serialize_defined_name(scope: str, defined_name: Any) -> dict[str, Any]:
    defined_name_type = resolve_defined_name_type(defined_name)
    entry = {
        "name": defined_name.name,
        "scope": scope,
    }

    if defined_name.attr_text is not None:
        entry["formula"] = normalize_value(defined_name.attr_text)

    value = getattr(defined_name, "value", None)
    if value is not None and value != defined_name.attr_text:
        entry["value"] = normalize_value(value)

    destinations = resolve_defined_name_destinations(defined_name, defined_name_type)
    if destinations:
        entry["destinations"] = destinations

    optional_fields = {
        "comment": defined_name.comment,
        "description": defined_name.description,
        "hidden": defined_name.hidden,
        "function": defined_name.function,
        "vb_procedure": defined_name.vbProcedure,
        "xlm": defined_name.xlm,
        "workbook_parameter": defined_name.workbookParameter,
        "is_external": defined_name.is_external,
        "is_reserved": defined_name.is_reserved,
        "type": defined_name_type,
    }
    for key, field_value in optional_fields.items():
        if field_value not in (None, False, ""):
            entry[key] = normalize_value(field_value)

    return entry


def resolve_defined_name_type(defined_name: Any) -> str | None:
    try:
        return defined_name.type
    except Exception:
        return None


def resolve_defined_name_destinations(
    defined_name: Any,
    defined_name_type: str | None,
) -> list[dict[str, str]]:
    if defined_name_type != "RANGE":
        return []

    value = getattr(defined_name, "value", None)
    if not isinstance(value, str) or not value:
        return []

    try:
        tokens = Tokenizer("=" + value).items
    except Exception:
        return []

    destinations: list[dict[str, str]] = []
    for token in tokens:
        if token.subtype != "RANGE":
            continue

        match = SHEETRANGE_RE.match(token.value)
        if match is None:
            continue

        sheet_name = match.group("notquoted") or match.group("quoted")
        cell_ref = match.group("cells")
        if sheet_name and cell_ref:
            destinations.append({"sheet": sheet_name, "ref": cell_ref})

    return destinations


def export_worksheets(
    workbook: Workbook,
    output_dir: Path,
    sheet_directories: dict[str, str],
    workbook_manifest: dict[str, Any],
) -> None:
    for sheet_name in workbook.sheetnames:
        sheet = workbook[sheet_name]
        sheet_dir = output_dir / "worksheets" / sheet_directories[sheet_name]
        sheet_dir.mkdir(parents=True, exist_ok=True)

        # Must happen before anything reads cells; see capture_used_range().
        used_range = capture_used_range(sheet)

        tables_payload, table_refs = export_sheet_tables(sheet=sheet, sheet_dir=sheet_dir)
        free_cells = export_sheet_free_cells(sheet=sheet, excluded_ranges=table_refs)
        sheet_manifest = build_sheet_manifest(
            sheet=sheet,
            relative_path=f"worksheets/{sheet_directories[sheet_name]}",
            table_refs=table_refs,
            used_range=used_range,
        )

        write_json(sheet_dir / "sheet.json", sheet_manifest)
        write_json(sheet_dir / "tables.json", tables_payload)
        write_json(sheet_dir / "data.json", free_cells)

        workbook_manifest["worksheets"].append(
            {
                "name": sheet.title,
                "path": sheet_manifest["path"],
                "state": sheet.sheet_state,
                "tables": [table["name"] for table in sheet_manifest["tables"]],
            }
        )


def export_sheet_tables(sheet: Any, sheet_dir: Path) -> tuple[dict[str, Any], list[Rect]]:
    exported: dict[str, Any] = {}
    table_refs: list[Rect] = []
    # Sorting by name keeps the snapshot stable: adding one table then adds a single
    # entry instead of shifting everything that followed it in read order.
    sorted_table_names = sorted(sheet.tables.keys(), key=str.lower)
    table_names = build_unique_names(sorted_table_names)

    for table_name in sorted_table_names:
        table = sheet.tables[table_name]
        bounds = CellRange(table.ref)
        table_rect = Rect(
            min_col=bounds.min_col,
            min_row=bounds.min_row,
            max_col=bounds.max_col,
            max_row=bounds.max_row,
        )
        table_refs.append(table_rect)

        table_folder_name = table_names[table_name]
        table_entry: dict[str, Any] = {
            "cell": table.ref,
            "columns": {},
        }

        if table.totalsRowShown:
            table_entry["totals_row_shown"] = True

        seen_column_files: set[str] = set()
        for offset, column in enumerate(table.tableColumns):
            column_cells = iter_table_column_cells(sheet=sheet, table_ref=bounds, offset=offset)
            formula = getattr(column, "calculatedColumnFormula", None)
            if formula is not None:
                formula_text = normalize_formula_text(formula.text)
                column_file_name = uniquify_filename(
                    make_safe_filename(column.name, suffix=".txt"),
                    seen=seen_column_files,
                )
                relative_formula_path = (
                    f"{table_folder_name}/{column_file_name}"
                )
                write_text(sheet_dir / relative_formula_path, formula_text)
                table_entry["columns"][column.name] = relative_formula_path

                overrides = collect_manual_overrides(
                    cells=column_cells,
                )
                if overrides:
                    table_entry.setdefault("overrides", {})[column.name] = overrides
            else:
                table_entry["columns"][column.name] = collect_column_values(column_cells)

        exported[table_name] = table_entry

    return exported, table_refs


def capture_used_range(sheet: Any) -> dict[str, Any]:
    """Snapshot the worksheet's used range before anything reads a cell.

    openpyxl creates cells on access, so ``sheet["A1"]`` and ``sheet.iter_rows(...)``
    permanently enlarge ``max_row``, ``max_column`` and ``calculate_dimension()``.
    Read after exporting tables and cells, they describe the range this exporter
    produced rather than the one in the workbook.
    """
    return {
        "dimensions": sheet.calculate_dimension(),
        "max_row": sheet.max_row,
        "max_column": sheet.max_column,
    }


def export_sheet_free_cells(sheet: Any, excluded_ranges: list[Rect]) -> list[dict[str, Any]]:
    exported: list[dict[str, Any]] = []

    # Walk the cells that exist rather than iter_rows(), which would create every
    # cell in the used range on the way past. openpyxl offers no public
    # non-mutating iteration for a normal (non read-only) worksheet.
    for row, column in sorted(sheet._cells):
        cell = sheet._cells[(row, column)]
        if cell.value is None:
            continue
        if any(rect.contains(row, column) for rect in excluded_ranges):
            continue
        exported.append({"cell": cell.coordinate, "value": normalize_value(cell.value)})

    return exported


def build_sheet_manifest(
    sheet: Any,
    relative_path: str,
    table_refs: list[Rect],
    used_range: dict[str, Any],
) -> dict[str, Any]:
    pivot_ranges = []
    for pivot in getattr(sheet, "_pivots", []):
        location = getattr(getattr(pivot, "location", None), "ref", None)
        if location:
            pivot_ranges.append(location)

    tables = [
        {"name": table_name, "ref": sheet.tables[table_name].ref}
        for table_name in sorted(sheet.tables.keys(), key=str.lower)
    ]

    return {
        "name": sheet.title,
        "path": relative_path,
        "state": sheet.sheet_state,
        "dimensions": used_range["dimensions"],
        "max_row": used_range["max_row"],
        "max_column": used_range["max_column"],
        "has_structured_ranges": bool(table_refs),
        "tables": tables,
        "pivot_ranges": pivot_ranges,
    }


def export_vba_components(workbook_path: Path, output_dir: Path) -> list[dict[str, Any]]:
    excel = None
    workbook = None

    try:
        excel = create_excel_app()
        workbook = open_excel_workbook(excel=excel, workbook_path=workbook_path)
        vb_project = workbook.VBProject
    except Exception as exc:
        raise RuntimeError(
            "Unable to export VBA components. In Excel, enable "
            "'Trust access to the VBA project object model' and make sure the workbook is not protected."
        ) from exc

    try:
        macros_dir = output_dir / "macros"
        macros_dir.mkdir(parents=True, exist_ok=True)

        components = []
        seen_files: set[str] = set()

        for index in range(1, vb_project.VBComponents.Count + 1):
            component = vb_project.VBComponents.Item(index)
            suffix = VBEXT_FILE_SUFFIXES.get(component.Type, ".txt")
            file_name = uniquify_filename(
                make_safe_filename(component.Name, suffix=suffix),
                seen=seen_files,
            )
            export_path = macros_dir / file_name
            component.Export(str(export_path))
            components.append(
                {
                    "name": component.Name,
                    "type": VBEXT_COMPONENT_TYPES.get(component.Type, f"unknown:{component.Type}"),
                    "path": f"macros/{file_name}",
                }
            )

        return components
    finally:
        close_excel_resources(workbook=workbook, excel=excel)


def export_power_queries(workbook_path: Path, output_dir: Path) -> list[dict[str, Any]]:
    excel = None
    workbook = None

    try:
        excel = create_excel_app()
        workbook = open_excel_workbook(excel=excel, workbook_path=workbook_path)

        queries = getattr(workbook, "Queries", None)
        if queries is None:
            return []

        power_query_dir = output_dir / "power_query"
        power_query_dir.mkdir(parents=True, exist_ok=True)

        exported = []
        seen_files: set[str] = set()
        for index in range(1, queries.Count + 1):
            query = queries.Item(index)
            file_name = uniquify_filename(
                make_safe_filename(query.Name, suffix=".pq"),
                seen=seen_files,
            )
            write_text(power_query_dir / file_name, str(query.Formula).strip() + "\n")
            exported.append(
                {
                    "name": query.Name,
                    "path": f"power_query/{file_name}",
                }
            )

        return exported
    finally:
        close_excel_resources(workbook=workbook, excel=excel)


def import_vba_project(workbook_path: Path, input_dir: Path) -> None:
    if not workbook_path.exists():
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")
    if not input_dir.exists():
        raise FileNotFoundError(f"Input snapshot not found: {input_dir}")

    manifest_path = input_dir / "workbook.json"
    if not manifest_path.exists():
        raise FileNotFoundError(f"Snapshot manifest not found: {manifest_path}")

    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    components = manifest.get("vba_components")
    if not isinstance(components, list):
        raise RuntimeError(f"Snapshot manifest has no vba_components list: {manifest_path}")

    excel = None
    workbook = None
    should_close_workbook = False
    should_quit_excel = False

    try:
        excel, workbook, should_close_workbook, should_quit_excel = open_workbook_for_vba_import(
            workbook_path=workbook_path,
        )

        try:
            vb_project = workbook.VBProject
        except Exception as exc:
            raise RuntimeError(
                "Unable to import VBA components. In Excel, enable "
                "'Trust access to the VBA project object model' and make sure the workbook is not protected."
            ) from exc

        for component_entry in components:
            import_vba_component(
                vb_project=vb_project,
                input_dir=input_dir,
                component_entry=component_entry,
            )

        workbook.Save()
    finally:
        close_excel_resources(
            workbook=workbook,
            excel=excel,
            close_workbook=should_close_workbook,
            quit_excel=should_quit_excel,
        )


def import_vba_component(vb_project: Any, input_dir: Path, component_entry: dict[str, Any]) -> None:
    component_name = component_entry.get("name")
    component_type = component_entry.get("type")
    relative_path = component_entry.get("path")

    if not isinstance(component_name, str) or not component_name:
        raise RuntimeError(f"Invalid VBA component name in manifest entry: {component_entry!r}")
    if not isinstance(component_type, str) or not component_type:
        raise RuntimeError(f"Invalid VBA component type in manifest entry: {component_entry!r}")
    if not isinstance(relative_path, str) or not relative_path:
        raise RuntimeError(f"Invalid VBA component path in manifest entry: {component_entry!r}")

    source_path = input_dir / Path(relative_path)
    if not source_path.exists():
        raise FileNotFoundError(f"VBA component file not found: {source_path}")

    if component_type == "document_module":
        replace_document_module_code(
            vb_project=vb_project,
            component_name=component_name,
            source_path=source_path,
        )
        return

    existing_component = find_vba_component(vb_project=vb_project, component_name=component_name)
    if existing_component is not None:
        if existing_component.Type == 100:
            raise RuntimeError(
                f"Cannot replace document module '{component_name}' with imported component type '{component_type}'."
            )
        vb_project.VBComponents.Remove(existing_component)

    vb_project.VBComponents.Import(str(source_path))


def replace_document_module_code(vb_project: Any, component_name: str, source_path: Path) -> None:
    component = find_vba_component(vb_project=vb_project, component_name=component_name)
    if component is None:
        raise RuntimeError(f"Document module not found in workbook: {component_name}")

    source_code = strip_vba_export_metadata(read_vba_source_text(source_path))
    code_module = component.CodeModule
    line_count = code_module.CountOfLines

    if line_count > 0:
        code_module.DeleteLines(1, line_count)
    if source_code:
        code_module.AddFromString(source_code)


def find_vba_component(vb_project: Any, component_name: str) -> Any | None:
    for index in range(1, vb_project.VBComponents.Count + 1):
        component = vb_project.VBComponents.Item(index)
        if str(component.Name).lower() == component_name.lower():
            return component
    return None


def strip_vba_export_metadata(content: str) -> str:
    lines = content.splitlines()
    result: list[str] = []
    index = 0

    if index < len(lines) and lines[index].startswith("VERSION "):
        index += 1

    if index < len(lines) and lines[index].strip() == "BEGIN":
        index += 1
        while index < len(lines) and lines[index].strip() != "END":
            index += 1
        if index < len(lines) and lines[index].strip() == "END":
            index += 1

    while index < len(lines):
        line = lines[index]
        if line.startswith("Attribute VB_"):
            index += 1
            continue
        result.append(line)
        index += 1

    return "\n".join(result).strip()


def read_vba_source_text(path: Path) -> str:
    raw = path.read_bytes()

    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue

    raise RuntimeError(f"Unable to decode VBA source file: {path}")


def open_workbook_for_vba_import(workbook_path: Path) -> tuple[Any, Any, bool, bool]:
    workbook_key = normalize_path_key(workbook_path)
    excel = get_running_excel_app()

    if excel is not None:
        workbook = find_open_workbook(excel=excel, workbook_key=workbook_key)
        if workbook is not None:
            return excel, workbook, False, False

    excel = create_excel_app()
    workbook = open_excel_workbook(
        excel=excel,
        workbook_path=workbook_path,
        read_only=False,
    )
    return excel, workbook, True, True


def get_running_excel_app() -> Any | None:
    try:
        return win32com.client.GetActiveObject("Excel.Application")
    except Exception:
        return None


def find_open_workbook(excel: Any, workbook_key: str) -> Any | None:
    for index in range(1, excel.Workbooks.Count + 1):
        workbook = excel.Workbooks.Item(index)
        if normalize_path_key(workbook.FullName) == workbook_key:
            return workbook
    return None


def normalize_path_key(path_value: Any) -> str:
    return os.path.normcase(os.path.normpath(str(path_value)))


def create_excel_app() -> Any:
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.EnableEvents = False

    try:
        excel.AutomationSecurity = 3
    except Exception:
        pass

    return excel


def open_excel_workbook(excel: Any, workbook_path: Path, read_only: bool = True) -> Any:
    return excel.Workbooks.Open(
        str(workbook_path),
        UpdateLinks=0,
        ReadOnly=read_only,
        IgnoreReadOnlyRecommended=True,
        AddToMru=False,
        Notify=False,
    )


def close_excel_resources(
    workbook: Any,
    excel: Any,
    close_workbook: bool = True,
    quit_excel: bool = True,
) -> None:
    if workbook is not None and close_workbook:
        workbook.Close(SaveChanges=False)
    if excel is not None and quit_excel:
        excel.Quit()


def iter_table_column_cells(sheet: Any, table_ref: CellRange, offset: int) -> Iterable[Any]:
    return (
        cell
        for row in sheet.iter_rows(
            min_row=table_ref.min_row + 1,
            max_row=table_ref.max_row,
            min_col=table_ref.min_col + offset,
            max_col=table_ref.min_col + offset,
        )
        for cell in row
    )


def collect_column_values(cells: Iterable[Any]) -> list[Any]:
    """Return a table column's values positionally, with the blank tail removed.

    A blank inside the data stays as null so every value keeps the row it belongs
    to. Tables are routinely sized far beyond their content, so the trailing run
    of blanks is dropped rather than padding the snapshot with hundreds of nulls.
    """
    values = [None if cell.value is None else normalize_value(cell.value) for cell in cells]

    while values and values[-1] is None:
        values.pop()

    return values


def collect_manual_overrides(cells: Iterable[Any]) -> list[dict[str, Any]]:
    overrides = []

    for cell in cells:
        if cell.value is None:
            continue

        value = normalize_value(cell.value)
        if not is_formula_value(cell.value):
            overrides.append({"cell": cell.coordinate, "value": value})

    return overrides


def is_formula_value(value: Any) -> bool:
    if isinstance(value, ArrayFormula):
        return True
    return isinstance(value, str) and value.lstrip().startswith("=")


def normalize_formula_text(value: str) -> str:
    return value.strip()


def normalize_value(value: Any) -> Any:
    if isinstance(value, ArrayFormula):
        return value.text
    if isinstance(value, datetime):
        return value.isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.isoformat()
    if isinstance(value, timedelta):
        return value.total_seconds()
    if isinstance(value, Decimal):
        return float(value)
    return value


def build_unique_names(names: list[str]) -> dict[str, str]:
    seen: set[str] = set()
    unique_names: dict[str, str] = {}

    for name in names:
        file_name = uniquify_filename(make_safe_filename(name), seen)
        unique_names[name] = file_name

    return unique_names


def uniquify_filename(file_name: str, seen: set[str]) -> str:
    candidate = file_name
    stem = Path(file_name).stem
    suffix = Path(file_name).suffix
    counter = 2

    while candidate.lower() in seen:
        candidate = f"{stem}_{counter}{suffix}"
        counter += 1

    seen.add(candidate.lower())
    return candidate


def make_safe_filename(name: str, suffix: str = "") -> str:
    stripped = INVALID_FILENAME_CHARS.sub("_", name).strip().rstrip(".")
    stripped = WHITESPACE_RE.sub(" ", stripped)
    if not stripped:
        stripped = "unnamed"
    return f"{stripped}{suffix}"


def write_json(path: Path, payload: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="\n") as file:
        json.dump(payload, file, indent=2, ensure_ascii=False)
        file.write("\n")


def write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="\n") as file:
        file.write(content)
        if content and not content.endswith("\n"):
            file.write("\n")


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
