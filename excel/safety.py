"""Preflight checks for destination workbooks and write tasks."""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from .task import CellTask


def inspect_destination(path: str | Path, tasks: list[CellTask]) -> list[CellTask]:
    """Validate the target workbook and return tasks that hit non-empty cells."""
    target = Path(path)
    if not target.is_file():
        raise FileNotFoundError(f"Destination workbook does not exist: {target}")
    if target.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("Destination must be an .xlsx or .xlsm workbook.")
    workbook = load_workbook(target, read_only=True, data_only=False, keep_vba=target.suffix.lower() == ".xlsm")
    occupied: list[CellTask] = []
    try:
        sheet_names = set(workbook.sheetnames)
        missing = sorted({task.worksheet for task in tasks} - sheet_names)
        if missing:
            raise ValueError("Destination worksheet not found: " + ", ".join(missing))
        for task in tasks:
            if workbook[task.worksheet][task.coordinate].value is not None:
                occupied.append(task)
    finally:
        workbook.close()
    return occupied


def inspect_recovery_cells(
    path: str | Path, tasks: list[CellTask]
) -> tuple[set[tuple[str, str]], list[CellTask]]:
    """Find already-written values that can be skipped safely on resume."""
    target = Path(path)
    if not target.is_file():
        raise FileNotFoundError(f"Recovery workbook does not exist: {target}")
    workbook = load_workbook(target, read_only=True, data_only=False, keep_vba=target.suffix.lower() == ".xlsm")
    already_written: set[tuple[str, str]] = set()
    conflicting: list[CellTask] = []
    try:
        for task in tasks:
            if task.worksheet not in workbook.sheetnames:
                raise ValueError(f"Recovery worksheet was not found: {task.worksheet}")
            current = workbook[task.worksheet][task.coordinate].value
            if current is None:
                continue
            if str(current) == task.display_value:
                already_written.add((task.worksheet, task.coordinate))
            else:
                conflicting.append(task)
    finally:
        workbook.close()
    return already_written, conflicting
