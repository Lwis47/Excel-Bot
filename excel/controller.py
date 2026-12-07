"""Background worker and cross-thread message bridge for the Tkinter UI."""

from __future__ import annotations

import queue
import threading
from typing import Any

from pynput import keyboard

from .automation import DesktopRunner, RunSettings
from .task import CellTask


class AutomationController:
    def __init__(self) -> None:
        self.messages: queue.Queue[tuple[str, Any]] = queue.Queue()
        self._pause = threading.Event()
        self._pause.set()
        self._stop = threading.Event()
        self._save = threading.Event()
        self._thread: threading.Thread | None = None
        self._hotkey = keyboard.GlobalHotKeys({"<ctrl>+<alt>+<esc>": self.stop})
        self._hotkey.start()

    @property
    def running(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def start(
        self,
        tasks: list[CellTask],
        settings: RunSettings,
        *,
        output_path: str,
        output_dir: str,
        opened_workbook_path: str,
        source_row_count: int,
        resume_row: int = 0,
        already_written: set[tuple[str, str]] | None = None,
        save_as: bool = False,
        checkpoint: Any,
        checkpoint_store: Any,
    ) -> None:
        if self.running:
            raise RuntimeError("An automation run is already active.")
        if not tasks:
            raise ValueError("There are no non-empty cells to type.")
        settings.validate()
        self._pause.set()
        self._stop.clear()
        self._save.clear()
        completed_count = 0

        def report_progress(completed: int, task: CellTask, state: str) -> None:
            nonlocal completed_count
            if state == "Completed":
                completed_count = completed
            self.messages.put(("progress", (completed, task, state)))

        def log(message: str) -> None:
            if message.startswith("Safety pause:"):
                self.messages.put(("status", "Safety pause"))
            self.messages.put(("log", message))

        def row_checkpoint(row: int, cell: str, completed: int, fingerprint: str) -> None:
            checkpoint.last_completed_row = row
            checkpoint.last_completed_cell = cell
            checkpoint.completed_rows = row
            checkpoint.remaining_rows = max(0, source_row_count - row)
            checkpoint.completed_tasks = completed
            checkpoint.workbook_fingerprint = fingerprint
            checkpoint_store.save(checkpoint)
            self.messages.put(("checkpoint", checkpoint.to_dict()))

        def worker() -> None:
            self.messages.put(("status", "Running"))
            try:
                runner = DesktopRunner(
                    settings, self._pause, self._stop, self._save, report_progress, log,
                    row_checkpoint, output_path, output_dir, opened_workbook_path, source_row_count,
                    resume_row=resume_row, already_written=already_written, save_as=save_as,
                )
                completed = runner.run(tasks, source_row_count)
                stopped = self._stop.is_set()
                self.messages.put(("status", "Stopped" if stopped else "Completed"))
                self.messages.put(("finished", (completed, stopped)))
            except Exception as error:  # Surface desktop and input failures in the UI.
                self.messages.put(("error", str(error)))
                self.messages.put(("status", "Error"))
                self.messages.put(("finished", (completed_count, True)))

        self._thread = threading.Thread(target=worker, name="excel-automation", daemon=True)
        self._thread.start()

    def pause(self) -> None:
        if self.running:
            self._pause.clear()
            self.messages.put(("status", "Paused"))

    def resume(self) -> None:
        if self.running:
            self._pause.set()
            self.messages.put(("status", "Running"))

    def stop(self) -> None:
        self._stop.set()
        self._pause.set()
        self.messages.put(("status", "Stopping"))

    def save_now(self) -> None:
        if self.running:
            self._save.set()

    def close(self) -> None:
        self.stop()
        self._hotkey.stop()
