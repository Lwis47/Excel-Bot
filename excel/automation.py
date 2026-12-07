"""Human-paced Excel typing, row saves, backups, and recovery checkpoints."""

from __future__ import annotations

import random
import shutil
import subprocess
import threading
import time
import ctypes
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable

import pyautogui
import pyperclip
from openpyxl import load_workbook

from .file_manager import create_backup, wait_for_stable_file, workbook_fingerprint
from .task import CellTask


def find_excel_executable() -> Path:
    """Locate the installed desktop Excel executable from Windows registration."""
    import winreg

    registry_path = r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe"
    views = (
        winreg.KEY_READ | winreg.KEY_WOW64_64KEY,
        winreg.KEY_READ | winreg.KEY_WOW64_32KEY,
        winreg.KEY_READ,
    )
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        for access in views:
            try:
                with winreg.OpenKey(hive, registry_path, 0, access) as key:
                    registered_path = winreg.QueryValue(key, None)
                candidate = Path(str(registered_path).strip('"'))
                if candidate.is_file():
                    return candidate
            except OSError:
                continue
    located = shutil.which("EXCEL.EXE") or shutil.which("excel")
    if located:
        candidate = Path(located)
        if candidate.is_file():
            return candidate
    raise FileNotFoundError(
        "Microsoft Excel desktop could not be located. Install Excel or repair its Windows App Paths registration."
    )


def open_workbook_in_excel(path: str | Path) -> None:
    """Open a workbook with Microsoft Excel directly, not the file association."""
    workbook = Path(path)
    if not workbook.is_file():
        raise FileNotFoundError(f"Workbook to open was not found: {workbook}")
    excel = find_excel_executable()
    subprocess.Popen([str(excel), str(workbook)], close_fds=True)


def activate_excel_workbook(
    path: str | Path,
    timeout: float = 60.0,
    stop_event: threading.Event | None = None,
) -> None:
    """Wait for the Excel workbook window, foreground it, and verify focus."""
    workbook = Path(path)
    deadline = time.monotonic() + timeout
    last_title = ""
    while time.monotonic() < deadline:
        if stop_event and stop_event.is_set():
            raise InterruptedError("Stopped while waiting for Excel to open the workbook.")
        try:
            matches = pyautogui.getWindowsWithTitle(workbook.stem)
        except Exception:
            matches = []
        for window in matches:
            try:
                if window.isMinimized:
                    window.restore()
                window.activate()
                pyautogui.sleep(0.2)
                last_title = pyautogui.getActiveWindowTitle() or ""
                if workbook.stem.lower() in last_title.lower():
                    return
            except Exception:
                continue
        time.sleep(0.3)
    raise RuntimeError(
        f"Microsoft Excel did not open {workbook.name} within {timeout:g} seconds. "
        "Check that Excel is starting and that the workbook is open there."
    )


@dataclass(frozen=True, slots=True)
class RunSettings:
    typing_interval: float = 0.08
    delay_min: float = 3.0
    delay_max: float = 5.0
    autosave_minutes: float = 5.0

    def validate(self) -> None:
        if not 0 <= self.typing_interval <= 2:
            raise ValueError("Typing interval must be between 0 and 2 seconds per character.")
        if not 0 <= self.delay_min <= self.delay_max <= 60:
            raise ValueError("Delays must satisfy 0 ≤ minimum ≤ maximum ≤ 60 seconds.")
        if not 0.1 <= self.autosave_minutes <= 240:
            raise ValueError("Auto-save interval must be between 0.1 and 240 minutes.")


class DesktopRunner:
    """Types into Excel and commits each source row before recording recovery."""

    def __init__(
        self,
        settings: RunSettings,
        pause_event: threading.Event,
        stop_event: threading.Event,
        save_event: threading.Event,
        progress: Callable[[int, CellTask, str], None],
        log: Callable[[str], None],
        row_checkpoint: Callable[[int, str, int, str], None],
        output_path: str | Path,
        output_dir: str | Path,
        opened_workbook_path: str | Path,
        source_row_count: int,
        resume_row: int = 0,
        already_written: set[tuple[str, str]] | None = None,
        save_as: bool = False,
    ) -> None:
        settings.validate()
        self.settings = settings
        self.pause_event = pause_event
        self.stop_event = stop_event
        self.save_event = save_event
        self.progress = progress
        self.log = log
        self.row_checkpoint = row_checkpoint
        self.output_path = Path(output_path)
        self.output_dir = Path(output_dir)
        self.opened_workbook_path = Path(opened_workbook_path)
        self.source_row_count = source_row_count
        self.resume_row = resume_row
        self.already_written = already_written or set()
        self.save_as = save_as
        self.completed = 0
        self.last_completed_cell = ""
        self.last_saved_row = resume_row
        self.last_save_clock = time.monotonic()
        self._focus_paused = False
        self._focus_generation = 0
        self._active_task: CellTask | None = None

    def _excel_is_foreground(self) -> bool:
        """True only while this workbook's non-minimized Excel window is foreground."""
        try:
            hwnd = ctypes.windll.user32.GetForegroundWindow()
            if not hwnd or ctypes.windll.user32.IsIconic(hwnd):
                return False
            length = ctypes.windll.user32.GetWindowTextLengthW(hwnd)
            title = ctypes.create_unicode_buffer(length + 1)
            ctypes.windll.user32.GetWindowTextW(hwnd, title, length + 1)
            return self.output_path.stem.casefold() in title.value.casefold()
        except Exception:
            # On unsupported platforms, retain a conservative title-based check.
            try:
                return self.output_path.stem.casefold() in (pyautogui.getActiveWindowTitle() or "").casefold()
            except Exception:
                return False

    def _wait_for_excel_foreground(self) -> bool:
        while not self.stop_event.is_set():
            if not self.pause_event.is_set():
                self.stop_event.wait(0.1)
                continue
            if self._excel_is_foreground():
                if self._focus_paused:
                    self.log("Excel is active again; resuming from the current cell.")
                    if self._active_task:
                        self.progress(self.completed, self._active_task, "Resuming")
                    self._focus_paused = False
                return True
            if not self._focus_paused:
                self.log("Paused because Excel is minimized or another application is active. Switch back to Excel to resume.")
                if self._active_task:
                    self.progress(self.completed, self._active_task, "Waiting for Excel")
                self._focus_paused = True
                self._focus_generation += 1
            self.stop_event.wait(0.15)
        return False

    def _goto(self, task: CellTask) -> None:
        if not self._wait_for_excel_foreground():
            raise InterruptedError("Stopped while waiting for Excel to return to the foreground.")
        sheet = task.worksheet.replace("'", "''")
        reference = f"'{sheet}'!{task.coordinate}"
        try:
            previous_clipboard = pyperclip.paste()
        except Exception:
            previous_clipboard = ""
        try:
            pyautogui.hotkey("ctrl", "g")
            if not self._wait_for_active_title("Go To", timeout=3.0):
                raise RuntimeError("Excel did not open its Go To dialog; refusing to type into an unverified cell.")
            pyautogui.sleep(0.15)
            pyperclip.copy(reference)
            pyautogui.hotkey("ctrl", "a")
            pyautogui.hotkey("ctrl", "v")
            pyautogui.sleep(0.15)
            pyautogui.press("enter")
            if not self._wait_for_active_title("Go To", timeout=3.0, should_match=False):
                raise RuntimeError("Excel's Go To dialog did not close; refusing to type a cell value into it.")
            pyautogui.sleep(0.15)
        finally:
            try:
                pyperclip.copy(previous_clipboard)
            except Exception:
                pass

    @staticmethod
    def _wait_for_active_title(text: str, timeout: float, should_match: bool = True) -> bool:
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            title = pyautogui.getActiveWindowTitle() or ""
            matched = text.casefold() in title.casefold()
            if matched is should_match:
                return True
            time.sleep(0.05)
        return False

    @staticmethod
    def _expected_excel_value(task: CellTask):
        value = task.value
        if isinstance(value, str):
            # A leading apostrophe makes Excel retain source text exactly (including
            # dates, leading zeroes, and formula-looking strings) without changing
            # the visible cell contents.
            return value
        return value

    @staticmethod
    def _values_match(expected, actual) -> bool:
        if isinstance(expected, str) and isinstance(actual, datetime):
            try:
                return datetime.strptime(expected, "%d/%m/%Y").date() == actual.date()
            except ValueError:
                return False
        return expected == actual

    def _verify_row(self, row_tasks: list[CellTask]) -> list[CellTask]:
        """Return cells that Excel did not persist as expected after a save."""
        if not row_tasks:
            return []
        workbook = load_workbook(self.output_path, read_only=True, data_only=False)
        try:
            mismatched: list[CellTask] = []
            for task in row_tasks:
                if task.worksheet not in workbook.sheetnames:
                    mismatched.append(task)
                    continue
                actual = workbook[task.worksheet][task.coordinate].value
                if not self._values_match(self._expected_excel_value(task), actual):
                    mismatched.append(task)
            return mismatched
        finally:
            workbook.close()

    def _type_cell_safely(
        self, task: CellTask, value: str, typing_interval: float | None = None
    ) -> bool:
        """Type one cell, recovering from PyAutoGUI's corner failsafe without disabling it."""
        while not self.stop_event.is_set():
            try:
                self._active_task = task
                if not self._wait_for_excel_foreground():
                    return False
                # Cancel any partially entered edit or open dialog before retrying.
                pyautogui.press("esc")
                self._goto(task)
                interval = self.settings.typing_interval if typing_interval is None else typing_interval
                interrupted = False
                typing_generation = self._focus_generation
                for char in value:
                    if not self._wait_for_excel_foreground():
                        return False
                    if self._focus_generation != typing_generation or not self._excel_is_foreground():
                        interrupted = True
                        break
                    pyautogui.write(char, interval=0)
                    deadline = time.monotonic() + interval
                    while interval and time.monotonic() < deadline:
                        if not self._wait_for_excel_foreground():
                            return False
                        if self._focus_generation != typing_generation:
                            interrupted = True
                            break
                        if self.stop_event.wait(min(0.1, max(0.0, deadline - time.monotonic()))):
                            return False
                    if interrupted:
                        break
                if interrupted or not self._excel_is_foreground():
                    # Wait for Excel, cancel the partial in-cell edit, and retry this cell.
                    if not self._wait_for_excel_foreground():
                        return False
                    pyautogui.press("esc")
                    continue
                pyautogui.press("enter")
                return True
            except InterruptedError:
                return False
            except pyautogui.FailSafeException:
                self.pause_event.clear()
                self.log(
                    "Safety pause: the mouse reached a screen corner. Move it away from the corner, "
                    "then click RESUME. The current cell will be retried from the beginning."
                )
                while not self.stop_event.is_set() and not self.pause_event.wait(timeout=0.1):
                    pass
        return False

    def _save_as_output(self) -> None:
        path_text = str(self.output_path)
        try:
            previous_clipboard = pyperclip.paste()
        except Exception:
            previous_clipboard = ""
        try:
            activate_excel_workbook(self.opened_workbook_path, stop_event=self.stop_event)
            pyautogui.press("f12")
            pyautogui.sleep(1.5)
            pyautogui.hotkey("ctrl", "a")
            pyperclip.copy(path_text)
            pyautogui.hotkey("ctrl", "v")
            pyautogui.press("enter")
            pyautogui.sleep(1.5)
            # If Excel asks to replace the explicitly approved output, Enter accepts Yes.
            pyautogui.press("enter")
            wait_for_stable_file(self.output_path)
            activate_excel_workbook(self.output_path, stop_event=self.stop_event)
        finally:
            pyperclip.copy(previous_clipboard)
        self.log(f"Workbook saved to {self.output_path}")

    def _save_and_backup(self, row_for_checkpoint: int | None = None) -> str:
        if not self._wait_for_excel_foreground():
            raise InterruptedError("Stopped while waiting for Excel before saving.")
        pyautogui.hotkey("ctrl", "s")
        wait_for_stable_file(self.output_path)
        create_backup(self.output_path, self.output_dir)
        fingerprint = workbook_fingerprint(self.output_path)
        self.last_save_clock = time.monotonic()
        if row_for_checkpoint is not None:
            self.last_saved_row = row_for_checkpoint
        self.log(f"Saved workbook and created a timestamped backup (through row {self.last_saved_row}).")
        return fingerprint

    def _wait_until_resumed(self, fingerprint: str) -> tuple[bool, str]:
        while not self.stop_event.is_set():
            if self.save_event.is_set():
                self.save_event.clear()
                fingerprint = self._save_and_backup()
                self.row_checkpoint(self.last_saved_row, self.last_completed_cell, self.completed, fingerprint)
            if not self.pause_event.is_set():
                self.stop_event.wait(0.1)
                continue
            if self._wait_for_excel_foreground():
                return True, fingerprint
        return False, fingerprint

    def _delay(self, seconds: float, fingerprint: str) -> tuple[bool, str]:
        remaining = seconds
        while not self.stop_event.is_set():
            ok, fingerprint = self._wait_until_resumed(fingerprint)
            if not ok:
                return False, fingerprint
            deadline = time.monotonic() + remaining
            while self.pause_event.is_set() and not self.stop_event.is_set():
                if not self._excel_is_foreground():
                    remaining = max(0.0, deadline - time.monotonic())
                    ok, fingerprint = self._wait_until_resumed(fingerprint)
                    if not ok:
                        return False, fingerprint
                    deadline = time.monotonic() + remaining
                    break
                if self.save_event.is_set():
                    self.save_event.clear()
                    fingerprint = self._save_and_backup()
                    self.row_checkpoint(
                        self.last_saved_row, self.last_completed_cell, self.completed, fingerprint
                    )
                if self.stop_event.wait(min(0.1, max(0.0, deadline - time.monotonic()))):
                    return False, fingerprint
                if time.monotonic() >= deadline:
                    return True, fingerprint
            remaining = max(0.0, deadline - time.monotonic())
        return False, fingerprint

    def run(self, tasks: list[CellTask], total_rows: int) -> int:
        if self.save_as:
            self._save_as_output()
            fingerprint = workbook_fingerprint(self.output_path)
            self.row_checkpoint(0, "", 0, fingerprint)
        elif not self.output_path.is_file():
            raise FileNotFoundError(f"Recovery workbook does not exist: {self.output_path}")

        rows: dict[int, list[CellTask]] = {}
        for task in tasks:
            rows.setdefault(task.source_row or 1, []).append(task)

        fingerprint = workbook_fingerprint(self.output_path)
        for source_row in range(1, total_rows + 1):
            if self.stop_event.is_set():
                break
            ok, fingerprint = self._wait_until_resumed(fingerprint)
            if not ok:
                break
            row_tasks = rows.get(source_row, [])
            if source_row <= self.resume_row:
                for task in row_tasks:
                    self.completed += 1
                    self.last_completed_cell = f"{task.worksheet}!{task.coordinate}"
                    self.progress(self.completed, task, "Recovered")
                continue

            wrote_in_row = False
            for task in row_tasks:
                if self.stop_event.is_set():
                    break
                ok, fingerprint = self._wait_until_resumed(fingerprint)
                if not ok:
                    break
                cell_key = (task.worksheet, task.coordinate)
                if cell_key in self.already_written:
                    self.completed += 1
                    self.last_completed_cell = f"{task.worksheet}!{task.coordinate}"
                    self.progress(self.completed, task, "Recovered")
                    continue
                value = task.display_value
                if any(char in value for char in "\r\n\t"):
                    raise ValueError(
                        f"{task.worksheet}!{task.coordinate} contains a tab or line break. "
                        "Split it into separate cells before running."
                    )
                try:
                    value.encode("ascii")
                except UnicodeEncodeError as error:
                    raise ValueError(
                        f"{task.worksheet}!{task.coordinate} contains non-ASCII text. "
                        "PyAutoGUI keyboard typing cannot reliably enter it."
                    ) from error
                self.progress(self.completed, task, "Navigating")
                # Preserve text as text in Excel; this avoids automatic date/number
                # conversion and prevents source text beginning with '=' from becoming
                # an executable formula.
                text_to_type = f"'{value}" if isinstance(task.value, str) else value
                if not self._type_cell_safely(task, text_to_type):
                    break
                wrote_in_row = True
                self.completed += 1
                self.last_completed_cell = f"{task.worksheet}!{task.coordinate}"
                self.progress(self.completed, task, "Completed")
                self.log(f"Typed {task.worksheet}!{task.coordinate}")
                if self.save_event.is_set() or (
                    time.monotonic() - self.last_save_clock >= self.settings.autosave_minutes * 60
                ):
                    fingerprint = self._save_and_backup()
                    self.row_checkpoint(self.last_saved_row, self.last_completed_cell, self.completed, fingerprint)
                delay_ok, fingerprint = self._delay(
                    random.uniform(self.settings.delay_min, self.settings.delay_max), fingerprint
                )
                if not delay_ok:
                    break
            if self.stop_event.is_set():
                break

            if wrote_in_row:
                fingerprint = self._save_and_backup(row_for_checkpoint=source_row)
                mismatched = self._verify_row(row_tasks)
                if mismatched:
                    self.log(
                        f"Row {source_row} verification found {len(mismatched)} cell(s) not saved correctly; retrying once."
                    )
                    retry_interval = max(self.settings.typing_interval, 0.05)
                    for task in mismatched:
                        value = task.display_value
                        text_to_type = f"'{value}" if isinstance(task.value, str) else value
                        if not self._type_cell_safely(task, text_to_type, typing_interval=retry_interval):
                            break
                    fingerprint = self._save_and_backup(row_for_checkpoint=source_row)
                    still_mismatched = self._verify_row(row_tasks)
                    if still_mismatched:
                        cells = ", ".join(f"{task.worksheet}!{task.coordinate}" for task in still_mismatched)
                        raise RuntimeError(f"Excel did not save row {source_row} correctly after retry: {cells}")
            self.row_checkpoint(source_row, self.last_completed_cell, self.completed, fingerprint)
            self.log(f"Recovery checkpoint recorded after source row {source_row}.")

        if self.stop_event.is_set() and self.output_path.is_file():
            fingerprint = self._save_and_backup()
            self.row_checkpoint(self.last_saved_row, self.last_completed_cell, self.completed, fingerprint)
        return self.completed
