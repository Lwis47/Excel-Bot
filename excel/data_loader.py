"""Load tabular input without modifying source files."""

from __future__ import annotations

import csv
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils.exceptions import CellCoordinatesException
from openpyxl.utils.cell import column_index_from_string, get_column_letter, coordinate_from_string

from .task import CellTask


SUPPORTED_SUFFIXES = {".csv", ".xlsx", ".txt"}


def list_worksheets(path: str | Path) -> list[str]:
    """Return worksheet names for an XLSX file, or an empty list otherwise."""
    source = Path(path)
    if source.suffix.lower() != ".xlsx":
        return []
    workbook = load_workbook(source, read_only=True, data_only=True)
    try:
        return list(workbook.sheetnames)
    finally:
        workbook.close()


def load_table(path: str | Path, sheet_name: str | None = None) -> list[list[Any]]:
    """Read CSV, XLSX, or TXT data into rows while preserving blank positions."""
    source = Path(path)
    suffix = source.suffix.lower()
    if not source.is_file():
        raise FileNotFoundError(f"Input file does not exist: {source}")
    if suffix not in SUPPORTED_SUFFIXES:
        raise ValueError(f"Unsupported input type {suffix!r}; choose CSV, XLSX, or TXT.")

    if suffix == ".csv":
        with source.open("r", encoding="utf-8-sig", newline="") as stream:
            return _trim_table([list(row) for row in csv.reader(stream)])
    if suffix == ".txt":
        with source.open("r", encoding="utf-8-sig", newline="") as stream:
            lines = stream.read().splitlines()
        return _trim_table([line.split("\t") if "\t" in line else [line] for line in lines])

    workbook = load_workbook(source, read_only=True, data_only=True)
    try:
        selected = sheet_name or workbook.active.title
        if selected not in workbook.sheetnames:
            raise ValueError(f"Worksheet {selected!r} was not found in {source.name}.")
        worksheet = workbook[selected]
        return _trim_table([list(row) for row in worksheet.iter_rows(values_only=True)])
    finally:
        workbook.close()


def _trim_table(rows: list[list[Any]]) -> list[list[Any]]:
    """Drop irrelevant trailing empty rows and cells but retain interior blanks."""
    def empty(value: Any) -> bool:
        return value is None or value == ""

    while rows and all(empty(value) for value in rows[-1]):
        rows.pop()
    for row in rows:
        while row and empty(row[-1]):
            row.pop()
    return rows


def build_tasks(
    rows: list[list[Any]], worksheet: str, start_cell: str = "A1"
) -> list[CellTask]:
    """Map non-empty source values to a worksheet, retaining source positions."""
    if not worksheet.strip():
        raise ValueError("A destination worksheet name is required.")
    try:
        column_letters, start_row = coordinate_from_string(start_cell.strip().upper())
        start_column = column_index_from_string(column_letters)
    except (CellCoordinatesException, TypeError, ValueError) as error:
        raise ValueError(f"Invalid starting cell: {start_cell!r}") from error
    if start_row > 1_048_576 or start_column > 16_384:
        raise ValueError(f"Starting cell is outside Excel worksheet limits: {start_cell!r}")
    if start_row + max(0, len(rows) - 1) > 1_048_576:
        raise ValueError("Input data extends beyond Excel's final worksheet row.")
    if any(start_column + len(row) - 1 > 16_384 for row in rows if row):
        raise ValueError("Input data extends beyond Excel's final worksheet column.")
    tasks: list[CellTask] = []
    for row_index, row in enumerate(rows):
        for column_index, value in enumerate(row):
            if value is None or (isinstance(value, str) and value == ""):
                continue
            target = f"{get_column_letter(start_column + column_index)}{start_row + row_index}"
            tasks.append(
                CellTask(
                    worksheet=worksheet,
                    coordinate=target,
                    value=value,
                    source_row=row_index + 1,
                    source_column=column_index + 1,
                )
            )
    return tasks
