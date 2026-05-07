from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any, Iterable

import openpyxl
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

    if args.command != "export":
        parser.print_help()
        return 1

    workbook_path = Path(args.workbook).expanduser().resolve()
    output_dir = Path(args.output).expanduser().resolve()

    try:
        export_workbook(workbook_path=workbook_path, output_dir=output_dir)
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    print(f"Exported workbook snapshot to {output_dir}")
    return 0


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


def export_defined_names(workbook: Workbook) -> dict[str, Any]:
    exported: dict[str, Any] = {}
    items = workbook.defined_names.items()

    for name, defined_name in sorted(items, key=lambda item: item[0].lower()):
        value = getattr(defined_name, "value", None)
        if value is not None:
            exported[name] = normalize_value(value)

    return exported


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

        tables_payload, table_refs = export_sheet_tables(sheet=sheet, sheet_dir=sheet_dir)
        free_cells = export_sheet_free_cells(sheet=sheet, excluded_ranges=table_refs)
        sheet_manifest = build_sheet_manifest(
            sheet=sheet,
            relative_path=f"worksheets/{sheet_directories[sheet_name]}",
            table_refs=table_refs,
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
    table_names = build_unique_names(list(sheet.tables.keys()))

    for table_name in sheet.tables.keys():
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
                values = []
                for cell in column_cells:
                    if cell.value is not None:
                        values.append(normalize_value(cell.value))
                table_entry["columns"][column.name] = values

        exported[table_name] = table_entry

    return exported, table_refs


def export_sheet_free_cells(sheet: Any, excluded_ranges: list[Rect]) -> list[dict[str, Any]]:
    if sheet.max_row == 1 and sheet.max_column == 1 and sheet["A1"].value is None:
        return []

    exported: list[dict[str, Any]] = []
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            if any(rect.contains(cell.row, cell.column) for rect in excluded_ranges):
                continue
            exported.append({"cell": cell.coordinate, "value": normalize_value(cell.value)})

    return exported


def build_sheet_manifest(
    sheet: Any,
    relative_path: str,
    table_refs: list[Rect],
) -> dict[str, Any]:
    pivot_ranges = []
    for pivot in getattr(sheet, "_pivots", []):
        location = getattr(getattr(pivot, "location", None), "ref", None)
        if location:
            pivot_ranges.append(location)

    tables = []
    for table_name in sheet.tables.keys():
        table = sheet.tables[table_name]
        tables.append({"name": table_name, "ref": table.ref})

    return {
        "name": sheet.title,
        "path": relative_path,
        "state": sheet.sheet_state,
        "dimensions": sheet.calculate_dimension(),
        "max_row": sheet.max_row,
        "max_column": sheet.max_column,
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


def open_excel_workbook(excel: Any, workbook_path: Path) -> Any:
    return excel.Workbooks.Open(
        str(workbook_path),
        UpdateLinks=0,
        ReadOnly=True,
        IgnoreReadOnlyRecommended=True,
        AddToMru=False,
        Notify=False,
    )


def close_excel_resources(workbook: Any, excel: Any) -> None:
    if workbook is not None:
        workbook.Close(SaveChanges=False)
    if excel is not None:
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
