"""Tkinter control panel for human-paced Excel automation and recovery."""

from __future__ import annotations

import queue
import threading
import time
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from uuid import uuid4

import pyautogui
from openpyxl import Workbook, load_workbook

from .automation import RunSettings, activate_excel_workbook, open_workbook_in_excel
from .controller import AutomationController
from .data_loader import build_tasks, list_worksheets, load_table
from .file_manager import create_backup, ensure_output_path, workbook_fingerprint
from .recovery import RecoveryCheckpoint, RecoveryStore
from .safety import inspect_destination, inspect_recovery_cells
from .task import CellTask


class ExcelBotApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Cyfix turtlle")
        self.root.geometry("960x850")
        self.root.minsize(820, 740)
        self.controller = AutomationController()
        self.recovery_store = RecoveryStore()
        self._pending_start: str | None = None
        self._pending_spec: dict[str, object] | None = None
        self._tasks: list[CellTask] = []
        self._completed = 0
        self._total = 0
        self._checkpoint: RecoveryCheckpoint | None = None
        self._closing = False
        self._latest_recovery: RecoveryCheckpoint | None = None

        self.source_path = tk.StringVar()
        self.target_path = tk.StringVar()
        self.output_dir = tk.StringVar()
        self.output_filename = tk.StringVar()
        self.source_sheet = tk.StringVar()
        self.target_sheet = tk.StringVar()
        self.start_cell = tk.StringVar(value="A1")
        self.typing_interval = tk.StringVar(value="0.08")
        self.delay_min = tk.StringVar(value="3")
        self.delay_max = tk.StringVar(value="5")
        self.autosave_minutes = tk.StringVar(value="5")
        self.allow_overwrite = tk.BooleanVar(value=False)
        self.allow_output_overwrite = tk.BooleanVar(value=False)
        self.status = tk.StringVar(value="Ready")
        self.current_cell = tk.StringVar(value="—")
        self.completed_text = tk.StringVar(value="0")
        self.remaining_text = tk.StringVar(value="0")
        self.progress_text = tk.StringVar(value="0%")
        self.save_location = tk.StringVar(value="Save location: not selected")
        self.last_saved = tk.StringVar(value="Last saved: —")
        self.dark_mode = tk.BooleanVar(value=True)

        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(100, self._poll_messages)
        self.root.after(500, self._check_recovery_on_startup)

    def _build_ui(self) -> None:
        style = ttk.Style()
        style.theme_use("clam")
        self._style = style
        colors = {
            "canvas": "#071426",
            "surface": "#0D2036",
            "input": "#09182A",
            "ink": "#E7F0FC",
            "muted": "#A8BBD2",
            "border": "#29435F",
            "accent": "#13B8C8",
            "accent_hover": "#0E9AAA",
            "blue": "#3478F6",
            "blue_hover": "#245FCC",
            "warning": "#C87913",
            "warning_hover": "#A85D0B",
            "danger": "#D94B55",
            "danger_hover": "#B93642",
            "track": "#1C3551",
            "button": "#19314B",
            "button_hover": "#244362",
            "button_pressed": "#2B5074",
        }
        self.root.configure(background=colors["canvas"])
        style.configure("TFrame", background=colors["canvas"])
        style.configure("Card.TFrame", background=colors["surface"])
        style.configure("TLabel", background=colors["surface"], foreground=colors["ink"], font=("Segoe UI", 9))
        style.configure("Canvas.TLabel", background=colors["canvas"], foreground=colors["muted"], font=("Segoe UI", 9))
        style.configure("Card.TLabel", background=colors["surface"], foreground=colors["ink"])
        style.configure(
            "Title.TLabel", background=colors["canvas"], foreground=colors["ink"],
            font=("Segoe UI", 20, "bold"),
        )
        style.configure(
            "Section.TLabelframe", background=colors["surface"], bordercolor=colors["border"],
            relief="solid", borderwidth=1,
        )
        style.configure(
            "Section.TLabelframe.Label", background=colors["surface"], foreground=colors["ink"],
            font=("Segoe UI", 10, "bold"),
        )
        style.configure(
            "TEntry", fieldbackground=colors["input"], foreground=colors["ink"],
            insertcolor=colors["ink"], bordercolor=colors["border"], padding=(6, 5),
        )
        style.configure(
            "TCombobox", fieldbackground=colors["input"], foreground=colors["ink"],
            bordercolor=colors["border"], padding=(5, 4), arrowcolor=colors["muted"],
        )
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", colors["input"])],
            foreground=[("readonly", colors["ink"])],
        )
        style.configure(
            "TButton", background=colors["button"], foreground=colors["ink"], bordercolor=colors["border"],
            padding=(11, 7), font=("Segoe UI", 9, "bold"),
        )
        style.map(
            "TButton",
            background=[("active", colors["button_hover"]), ("pressed", colors["button_pressed"])],
            foreground=[("disabled", "#71869F")],
        )
        for name, background, hover in (
            ("Accent", colors["accent"], colors["accent_hover"]),
            ("Blue", colors["blue"], colors["blue_hover"]),
            ("Warning", colors["warning"], colors["warning_hover"]),
            ("Danger", colors["danger"], colors["danger_hover"]),
            ("Dark", "#17304A", "#214363"),
        ):
            style.configure(
                f"{name}.TButton", background=background, foreground="#FFFFFF",
                bordercolor=background, padding=(11, 7), font=("Segoe UI", 9, "bold"),
            )
            style.map(
                f"{name}.TButton", background=[("active", hover), ("pressed", hover)],
                foreground=[("disabled", "#E2E8F0")],
            )
        style.configure("TCheckbutton", background=colors["surface"], foreground=colors["ink"])
        style.map("TCheckbutton", background=[("active", colors["surface"])])
        style.configure(
            "Horizontal.TProgressbar", troughcolor=colors["track"], background=colors["accent"],
            bordercolor=colors["track"], lightcolor=colors["accent"], darkcolor=colors["accent"],
        )
        style.configure(
            "Vertical.TScrollbar", background=colors["surface"], troughcolor=colors["canvas"],
            bordercolor=colors["border"], arrowcolor=colors["muted"],
        )
        outer = ttk.Frame(self.root, padding=16)
        outer.pack(fill="both", expand=True)
        header = ttk.Frame(outer)
        header.pack(fill="x")
        ttk.Label(header, text="Cyfix turtlle", style="Title.TLabel").pack(side="left", anchor="w")
        ttk.Checkbutton(
            header, text="Dark mode", variable=self.dark_mode, command=self._toggle_theme,
            style="Theme.TCheckbutton",
        ).pack(side="right", padx=4)
        ttk.Label(
            outer,
            text="Enter data into an existing workbook or let the app create one automatically.",
            style="Canvas.TLabel",
        ).pack(
            anchor="w", pady=(2, 10)
        )

        files = ttk.LabelFrame(outer, text="Input, workbook, and output", style="Section.TLabelframe", padding=9)
        files.pack(fill="x", pady=(0, 8))
        self._file_row(files, 0, "Input file", self.source_path, self._browse_source)
        self._file_row(files, 1, "Starting workbook (optional)", self.target_path, self._browse_target)
        self._file_row(files, 2, "Output directory", self.output_dir, self._browse_output)
        ttk.Label(files, text="Output filename").grid(row=3, column=0, sticky="w", pady=4)
        ttk.Entry(files, textvariable=self.output_filename, width=55).grid(
            row=3, column=1, columnspan=2, sticky="ew", padx=6
        )
        ttk.Label(files, text="Source sheet").grid(row=4, column=0, sticky="w", pady=4)
        self.source_combo = ttk.Combobox(files, textvariable=self.source_sheet, state="readonly", width=24)
        self.source_combo.grid(row=4, column=1, sticky="w", padx=6)
        ttk.Label(files, text="Target sheet").grid(row=4, column=2, sticky="w", padx=(15, 0))
        self.target_combo = ttk.Combobox(files, textvariable=self.target_sheet, state="readonly", width=24)
        self.target_combo.grid(row=4, column=3, sticky="w", padx=6)
        ttk.Label(files, text="Start cell").grid(row=5, column=0, sticky="w", pady=4)
        ttk.Entry(files, textvariable=self.start_cell, width=12).grid(row=5, column=1, sticky="w", padx=6)
        ttk.Button(
            files, text="RESET SELECTIONS", command=self._reset_selections, style="Dark.TButton"
        ).grid(row=5, column=2, columnspan=2, sticky="e", padx=6)
        files.columnconfigure(1, weight=1)

        pacing = ttk.LabelFrame(outer, text="Typing pace and safety", style="Section.TLabelframe", padding=9)
        pacing.pack(fill="x", pady=(0, 8))
        ttk.Label(pacing, text="Seconds per character").grid(row=0, column=0, sticky="w")
        ttk.Entry(pacing, textvariable=self.typing_interval, width=8).grid(row=0, column=1, sticky="w", padx=5)
        ttk.Label(pacing, text="Pause after each cell").grid(row=0, column=2, sticky="w", padx=(12, 0))
        ttk.Entry(pacing, textvariable=self.delay_min, width=5).grid(row=0, column=3, padx=(5, 2))
        ttk.Label(pacing, text="to").grid(row=0, column=4)
        ttk.Entry(pacing, textvariable=self.delay_max, width=5).grid(row=0, column=5, padx=(2, 5))
        ttk.Label(pacing, text="Auto-save interval (minutes)").grid(row=0, column=6, padx=(12, 0))
        ttk.Entry(pacing, textvariable=self.autosave_minutes, width=7).grid(row=0, column=7, padx=5)
        ttk.Checkbutton(pacing, text="Allow overwriting existing cells (requires confirmation)", variable=self.allow_overwrite).grid(
            row=1, column=0, columnspan=4, sticky="w", pady=(7, 0)
        )
        ttk.Checkbutton(pacing, text="Allow replacing an existing output file (requires confirmation)", variable=self.allow_output_overwrite).grid(
            row=1, column=4, columnspan=4, sticky="w", pady=(7, 0)
        )
        ttk.Label(pacing, text="Emergency stop: Ctrl+Alt+Esc", foreground=colors["danger"], background=colors["surface"]).grid(
            row=2, column=0, columnspan=8, sticky="w", pady=(4, 0)
        )
        ttk.Label(
            pacing,
            text="If safety pause appears, move the pointer away from a screen corner, then click RESUME.",
        ).grid(row=3, column=0, columnspan=8, sticky="w", pady=(3, 0))

        controls = ttk.LabelFrame(outer, text="Run and recovery controls", style="Section.TLabelframe", padding=9)
        controls.pack(fill="x", pady=(0, 8))
        self.start_button = ttk.Button(controls, text="START NEW TASK", command=self._start, style="Accent.TButton")
        self.start_button.pack(side="left", padx=(0, 5))
        ttk.Button(controls, text="PAUSE", command=self.controller.pause, style="Warning.TButton").pack(side="left", padx=5)
        ttk.Button(controls, text="RESUME", command=self.controller.resume, style="Blue.TButton").pack(side="left", padx=5)
        ttk.Button(controls, text="STOP", command=self._stop, style="Danger.TButton").pack(side="left", padx=5)
        ttk.Button(controls, text="SAVE NOW", command=self._save_now, style="Dark.TButton").pack(side="left", padx=5)
        ttk.Button(controls, text="Resume Task", command=self._resume_latest).pack(side="left", padx=(15, 5))
        ttk.Button(controls, text="Restore Previous Session", command=self._restore_previous).pack(side="left", padx=5)
        ttk.Label(controls, text="Status:").pack(side="left", padx=(14, 4))
        ttk.Label(controls, textvariable=self.status, font=("Segoe UI", 10, "bold")).pack(side="left")

        save_frame = ttk.Frame(outer)
        save_frame.pack(fill="x", pady=(0, 7))
        ttk.Label(save_frame, textvariable=self.save_location, style="Canvas.TLabel").pack(anchor="w")
        ttk.Label(save_frame, textvariable=self.last_saved, style="Canvas.TLabel").pack(anchor="w")

        monitor = ttk.LabelFrame(outer, text="Progress", style="Section.TLabelframe", padding=9)
        monitor.pack(fill="x", pady=(0, 8))
        self.progressbar = ttk.Progressbar(monitor, maximum=100, mode="determinate")
        self.progressbar.pack(fill="x")
        stats = ttk.Frame(monitor, style="Card.TFrame")
        stats.pack(fill="x", pady=(6, 0))
        for label, variable, pad in (
            ("Progress:", self.progress_text, (4, 14)),
            ("Current worksheet / cell:", self.current_cell, (4, 14)),
            ("Completed:", self.completed_text, (4, 14)),
            ("Remaining:", self.remaining_text, (4, 4)),
        ):
            ttk.Label(stats, text=label).pack(side="left")
            ttk.Label(stats, textvariable=variable).pack(side="left", padx=pad)

        log_frame = ttk.LabelFrame(outer, text="Activity log", style="Section.TLabelframe", padding=7)
        log_frame.pack(fill="both", expand=True)
        self.log_text = tk.Text(
            log_frame, height=8, wrap="word", state="disabled", font=("Consolas", 9),
            background=colors["input"], foreground=colors["ink"], insertbackground=colors["ink"],
            selectbackground="#245078", relief="flat", padx=8, pady=7,
        )
        scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        self._apply_theme()

    def _toggle_theme(self) -> None:
        self._apply_theme()

    def _apply_theme(self) -> None:
        """Apply the selected high-contrast light or dark dashboard palette."""
        if self.dark_mode.get():
            c = {
                "canvas": "#071426", "surface": "#0D2036", "input": "#09182A",
                "ink": "#E7F0FC", "muted": "#A8BBD2", "border": "#29435F",
                "accent": "#13B8C8", "accent_hover": "#0E9AAA", "blue": "#3478F6",
                "blue_hover": "#245FCC", "warning": "#C87913", "warning_hover": "#A85D0B",
                "danger": "#D94B55", "danger_hover": "#B93642", "track": "#1C3551",
                "button": "#19314B", "button_hover": "#244362", "button_pressed": "#2B5074",
            }
        else:
            c = {
                "canvas": "#F2F5F9", "surface": "#FFFFFF", "input": "#FFFFFF",
                "ink": "#172B4D", "muted": "#52647A", "border": "#C8D3E0",
                "accent": "#087F8C", "accent_hover": "#066873", "blue": "#2862C5",
                "blue_hover": "#1F4F9F", "warning": "#A85D0B", "warning_hover": "#874A08",
                "danger": "#B93642", "danger_hover": "#982D37", "track": "#DCE5EF",
                "button": "#E7EDF4", "button_hover": "#D7E1EC", "button_pressed": "#CAD7E5",
            }
        self._colors = c
        style = self._style
        self.root.configure(background=c["canvas"])
        style.configure("TFrame", background=c["canvas"])
        style.configure("Card.TFrame", background=c["surface"])
        style.configure("TLabel", background=c["surface"], foreground=c["ink"], font=("Segoe UI", 9))
        style.configure("Canvas.TLabel", background=c["canvas"], foreground=c["muted"], font=("Segoe UI", 9))
        style.configure("Card.TLabel", background=c["surface"], foreground=c["ink"])
        style.configure("Title.TLabel", background=c["canvas"], foreground=c["ink"], font=("Segoe UI", 20, "bold"))
        style.configure("Section.TLabelframe", background=c["surface"], bordercolor=c["border"], relief="solid", borderwidth=1)
        style.configure("Section.TLabelframe.Label", background=c["surface"], foreground=c["ink"], font=("Segoe UI", 10, "bold"))
        style.configure("TEntry", fieldbackground=c["input"], foreground=c["ink"], insertcolor=c["ink"], bordercolor=c["border"], padding=(6, 5))
        style.configure("TCombobox", fieldbackground=c["input"], foreground=c["ink"], bordercolor=c["border"], padding=(5, 4), arrowcolor=c["muted"])
        style.map("TCombobox", fieldbackground=[("readonly", c["input"])], foreground=[("readonly", c["ink"])])
        style.configure("TButton", background=c["button"], foreground=c["ink"], bordercolor=c["border"], padding=(11, 7), font=("Segoe UI", 9, "bold"))
        style.map("TButton", background=[("active", c["button_hover"]), ("pressed", c["button_pressed"])], foreground=[("disabled", c["muted"])])
        for name, key, hover_key in (("Accent", "accent", "accent_hover"), ("Blue", "blue", "blue_hover"), ("Warning", "warning", "warning_hover"), ("Danger", "danger", "danger_hover")):
            style.configure(f"{name}.TButton", background=c[key], foreground="#FFFFFF", bordercolor=c[key], padding=(11, 7), font=("Segoe UI", 9, "bold"))
            style.map(f"{name}.TButton", background=[("active", c[hover_key]), ("pressed", c[hover_key])])
        style.configure("Dark.TButton", background=c["button"], foreground=c["ink"], bordercolor=c["border"], padding=(11, 7), font=("Segoe UI", 9, "bold"))
        style.map("Dark.TButton", background=[("active", c["button_hover"]), ("pressed", c["button_pressed"])])
        style.configure("TCheckbutton", background=c["surface"], foreground=c["ink"])
        style.map("TCheckbutton", background=[("active", c["surface"])])
        style.configure("Theme.TCheckbutton", background=c["canvas"], foreground=c["ink"], font=("Segoe UI", 9, "bold"))
        style.map("Theme.TCheckbutton", background=[("active", c["canvas"])])
        style.configure("Horizontal.TProgressbar", troughcolor=c["track"], background=c["accent"], bordercolor=c["track"], lightcolor=c["accent"], darkcolor=c["accent"])
        style.configure("Vertical.TScrollbar", background=c["surface"], troughcolor=c["canvas"], bordercolor=c["border"], arrowcolor=c["muted"])
        self.log_text.configure(background=c["input"], foreground=c["ink"], insertbackground=c["ink"], selectbackground=c["blue"])

    @staticmethod
    def _file_row(parent: ttk.LabelFrame, row: int, label: str, variable: tk.StringVar, command: object) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(parent, textvariable=variable, width=55).grid(row=row, column=1, columnspan=2, sticky="ew", padx=6)
        ttk.Button(parent, text="Browse…", command=command).grid(row=row, column=3, padx=6)

    def _reset_selections(self) -> None:
        """Clear workbook and output choices without deleting recovery data."""
        if self.controller.running or self._pending_start:
            messagebox.showwarning(
                "Automation is active",
                "Stop the current run before resetting its workbook selections.",
                parent=self.root,
            )
            return

        for variable in (
            self.source_path,
            self.target_path,
            self.output_dir,
            self.output_filename,
            self.source_sheet,
            self.target_sheet,
        ):
            variable.set("")
        self.source_combo["values"] = []
        self.target_combo["values"] = []
        self.target_combo.configure(state="readonly")
        self.start_cell.set("A1")
        self._update_save_location()
        self._set_status("Selections cleared")
        self._append_log("Cleared file and worksheet selections. Saved work and recovery checkpoints were kept.")

    def _browse_source(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose input data",
            filetypes=[("Supported files", "*.csv *.xlsx *.txt"), ("All files", "*.*")],
        )
        if not path:
            return
        self.source_path.set(path)
        source = Path(path)
        if not self.output_dir.get():
            self.output_dir.set(str(source.parent / "ExcelBotOutput"))
        if not self.output_filename.get():
            self.output_filename.set(f"{source.stem}_completed.xlsx")
        self._update_save_location()
        try:
            sheets = list_worksheets(path)
            self.source_combo["values"] = sheets
            self.source_sheet.set(sheets[0] if sheets else "")
        except Exception as error:
            messagebox.showerror("Input error", str(error))

    def _browse_target(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose starting workbook",
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not path:
            return
        self.target_path.set(path)
        self.target_combo.configure(state="readonly")
        target = Path(path)
        if not self.output_dir.get():
            self.output_dir.set(str(target.parent))
        if not self.output_filename.get():
            self.output_filename.set(f"{target.stem}_automated{target.suffix}")
        self._update_save_location()
        try:
            workbook = load_workbook(path, read_only=True, data_only=True, keep_vba=target.suffix.lower() == ".xlsm")
            try:
                sheets = list(workbook.sheetnames)
            finally:
                workbook.close()
            self.target_combo["values"] = sheets
            self.target_sheet.set(sheets[0] if sheets else "")
        except Exception as error:
            messagebox.showerror("Workbook error", str(error))

    def _browse_output(self) -> None:
        path = filedialog.askdirectory(title="Choose output directory", mustexist=False)
        if path:
            self.output_dir.set(path)
            self._update_save_location()

    def _output_path(self) -> Path:
        directory = self.output_dir.get().strip()
        filename = self.output_filename.get().strip()
        if not directory or not filename:
            raise ValueError("Choose an output directory and enter an output filename.")
        if Path(filename).name != filename:
            raise ValueError("Enter a filename only; choose its folder using Output directory.")
        return Path(directory) / filename

    def _update_save_location(self) -> None:
        try:
            self.save_location.set(f"Save location: {self._output_path()}")
        except ValueError:
            self.save_location.set("Save location: not selected")

    def _start(self) -> None:
        try:
            if self.controller.running or self._pending_start:
                raise ValueError("A run is already active or starting.")
            source = self.source_path.get().strip()
            target = self.target_path.get().strip()
            sheet = self.target_sheet.get().strip() or "Sheet1"
            if not source:
                raise ValueError("Choose an input data file to start.")
            if not target:
                self.target_combo.configure(state="normal")
                self.target_combo["values"] = [sheet]
                self.target_sheet.set(sheet)
            elif not self.target_sheet.get().strip():
                raise ValueError("Choose a target worksheet in the starting workbook.")
            source_path = Path(source).resolve()
            if not self.output_dir.get().strip():
                self.output_dir.set(str(source_path.parent / "ExcelBotOutput"))
            if not self.output_filename.get().strip():
                self.output_filename.set(f"{source_path.stem}_completed.xlsx")
            self._update_save_location()
            rows = load_table(source, self.source_sheet.get() or None)
            tasks = build_tasks(rows, sheet, self.start_cell.get())
            if not tasks:
                raise ValueError("The selected input contains no non-empty cells.")
            settings = RunSettings(
                typing_interval=float(self.typing_interval.get()),
                delay_min=float(self.delay_min.get()),
                delay_max=float(self.delay_max.get()),
                autosave_minutes=float(self.autosave_minutes.get()),
            )
            settings.validate()
            if not messagebox.askyesno(
                "Prepare Excel workbooks",
                "Save and close any already-open copies of the selected workbooks. If you chose a starting workbook, include it. "
                "The safety scan reads saved files and cannot inspect unsaved Excel edits. Continue?",
            ):
                return
            occupied = inspect_destination(target, tasks) if target else []
            if occupied and not self.allow_overwrite.get():
                preview = ", ".join(f"{item.worksheet}!{item.coordinate}" for item in occupied[:8])
                raise ValueError(
                    f"{len(occupied)} target cell(s) already contain data: {preview}. "
                    "Enable overwrite permission and confirm to continue."
                )
            if occupied and not messagebox.askyesno(
                "Confirm cell overwrite",
                f"{len(occupied)} target cell(s) contain data. Replace them?\n\n"
                + ", ".join(f"{item.worksheet}!{item.coordinate}" for item in occupied[:12]),
            ):
                return
            output = ensure_output_path(self._output_path(), self.allow_output_overwrite.get()).resolve()
            if target and output == Path(target).resolve():
                raise ValueError("Choose an output filename different from the starting workbook.")
            if target and output.suffix.lower() != Path(target).suffix.lower():
                raise ValueError("Use the same .xlsx or .xlsm extension as the starting workbook.")
            if not target and output.suffix.lower() != ".xlsx":
                raise ValueError("When creating a new workbook, use an .xlsx output filename.")
            if output.exists() and not messagebox.askyesno(
                "Confirm output replacement",
                f"This output file already exists and will be replaced:\n\n{output}\n\nContinue?",
            ):
                return
            if output.exists():
                prior_backup = create_backup(output, output.parent)
                self._append_log(f"Backed up the existing output before replacement: {prior_backup}")
            if target:
                source_backup = create_backup(target, output.parent)
                self._append_log(f"Created a timestamped backup of the starting workbook: {source_backup}")
            else:
                new_workbook = Workbook()
                new_workbook.active.title = sheet
                new_workbook.save(output)
                new_workbook.close()
                self._append_log(f"Created a new workbook with worksheet {sheet!r}.")
            discarded = self.recovery_store.clear_incomplete()
            self._latest_recovery = None
            if discarded:
                self._append_log(
                    f"Started a new task and cleared {discarded} unfinished recovery session(s)."
                )
            checkpoint = RecoveryCheckpoint(
                session_id=uuid4().hex,
                input_path=str(Path(source).resolve()),
                input_sheet=self.source_sheet.get() or None,
                workbook_name=output.name,
                workbook_path=str(output),
                worksheet=sheet,
                start_cell=self.start_cell.get().strip().upper(),
                source_rows=len(rows),
                total_tasks=len(tasks),
                remaining_rows=len(rows),
                input_fingerprint=workbook_fingerprint(source),
                settings={
                    "typing_interval": settings.typing_interval,
                    "delay_min": settings.delay_min,
                    "delay_max": settings.delay_max,
                    "autosave_minutes": settings.autosave_minutes,
                },
            )
            self.recovery_store.save(checkpoint)
            spec = {
                "tasks": tasks,
                "total_rows": len(rows),
                "settings": settings,
                "output_path": str(output),
                "output_dir": str(output.parent),
                "resume_row": 0,
                "already_written": set(),
                "save_as": bool(target),
                "checkpoint": checkpoint,
            }
            workbook_to_open = str(Path(target).resolve()) if target else str(output)
            self._queue_launch(spec, workbook_to_open, len(tasks))
        except Exception as error:
            messagebox.showerror("Cannot start", str(error))

    def _queue_launch(self, spec: dict[str, object], workbook_to_open: str, total_tasks: int) -> None:
        spec["opened_workbook_path"] = workbook_to_open
        self._pending_spec = spec
        self._tasks = spec["tasks"]  # type: ignore[assignment]
        self._total = total_tasks
        self._completed = 0
        self._refresh_counts()
        checkpoint = spec["checkpoint"]
        self._checkpoint = checkpoint  # type: ignore[assignment]
        self.save_location.set(f"Save location: {spec['output_path']}")
        self.last_saved.set("Last saved: waiting for Excel")
        self._set_status("Opening workbook in Excel…")
        self._append_log(f"Prepared {total_tasks} cell task(s). Waiting for Excel to open the workbook.")
        self.start_button.configure(state="disabled")
        open_workbook_in_excel(workbook_to_open)
        self._pending_start = self.root.after(500, self._launch_run)

    def _launch_run(self) -> None:
        self._pending_start = None
        spec = self._pending_spec
        self._pending_spec = None
        self.start_button.configure(state="normal")
        if spec is None:
            return
        try:
            self.controller.start(
                spec["tasks"], spec["settings"],  # type: ignore[arg-type]
                output_path=spec["output_path"], output_dir=spec["output_dir"],  # type: ignore[arg-type]
                opened_workbook_path=spec["opened_workbook_path"],  # type: ignore[arg-type]
                source_row_count=spec["total_rows"], resume_row=spec["resume_row"],  # type: ignore[arg-type]
                already_written=spec["already_written"], save_as=spec["save_as"],  # type: ignore[arg-type]
                checkpoint=spec["checkpoint"], checkpoint_store=self.recovery_store,
            )
        except Exception as error:
            self._set_status("Error")
            messagebox.showerror("Cannot start", str(error))

    def _resume_latest(self) -> None:
        checkpoint = self._latest_recovery or self.recovery_store.latest_incomplete()
        if checkpoint is None:
            messagebox.showinfo("Recovery", "No interrupted session was found.")
            return
        self._resume_checkpoint(checkpoint)

    def _resume_checkpoint(self, checkpoint: RecoveryCheckpoint) -> None:
        try:
            if self.controller.running or self._pending_start:
                raise ValueError("Stop the current task before restoring a session.")
            if not messagebox.askyesno(
                "Prepare recovery workbook",
                "Save and close any open copy of the recovery workbook before continuing. "
                "Recovery checks saved cell values and cannot inspect unsaved Excel edits. Continue?",
            ):
                return
            workbook_path = Path(checkpoint.workbook_path)
            input_path = Path(checkpoint.input_path)
            if not workbook_path.is_file():
                raise FileNotFoundError(f"The recovery workbook is missing: {workbook_path}")
            if not input_path.is_file():
                raise FileNotFoundError(f"The input file needed for recovery is missing: {input_path}")
            current_hash = workbook_fingerprint(workbook_path)
            if checkpoint.workbook_fingerprint and current_hash != checkpoint.workbook_fingerprint:
                if not messagebox.askyesno(
                    "Workbook changed",
                    "The recovery workbook was modified after the last checkpoint. Review its contents before resuming.\n\n"
                    "Continue and check destination cells for duplicates?",
                ):
                    return
                checkpoint.workbook_fingerprint = current_hash
            current_input_hash = workbook_fingerprint(input_path)
            if checkpoint.input_fingerprint and current_input_hash != checkpoint.input_fingerprint:
                if not messagebox.askyesno(
                    "Input file changed",
                    "The input data has changed since the checkpoint. Resume using the current input file?",
                ):
                    return
                checkpoint.input_fingerprint = current_input_hash

            rows = load_table(input_path, checkpoint.input_sheet)
            tasks = build_tasks(rows, checkpoint.worksheet, checkpoint.start_cell)
            already_written, conflicting = inspect_recovery_cells(workbook_path, tasks)
            if conflicting and not self.allow_overwrite.get():
                preview = ", ".join(f"{item.worksheet}!{item.coordinate}" for item in conflicting[:8])
                raise ValueError(
                    f"Recovery found {len(conflicting)} occupied cell(s) that do not match the input: {preview}. "
                    "Enable overwrite permission and confirm before continuing."
                )
            if conflicting and not messagebox.askyesno(
                "Confirm recovery overwrite",
                f"{len(conflicting)} occupied cell(s) differ from the input and will be replaced. Continue?",
            ):
                return
            settings = RunSettings(**checkpoint.settings)
            settings.validate()
            resume_row = checkpoint.last_completed_row
            if conflicting:
                first_conflict_row = min(item.source_row or 1 for item in conflicting)
                resume_row = min(resume_row, first_conflict_row - 1)
            checkpoint.source_rows = len(rows)
            checkpoint.total_tasks = len(tasks)
            checkpoint.remaining_rows = max(0, len(rows) - checkpoint.last_completed_row)
            self.source_path.set(str(input_path))
            self.target_path.set(checkpoint.workbook_path)
            self.output_dir.set(str(workbook_path.parent))
            self.output_filename.set(workbook_path.name)
            self.target_sheet.set(checkpoint.worksheet)
            self.start_cell.set(checkpoint.start_cell)
            self._latest_recovery = checkpoint
            checkpoint.completed = False
            self.recovery_store.save(checkpoint)
            spec = {
                "tasks": tasks,
                "total_rows": len(rows),
                "settings": settings,
                "output_path": str(workbook_path),
                "output_dir": str(workbook_path.parent),
                "resume_row": resume_row,
                "already_written": already_written,
                "save_as": False,
                "checkpoint": checkpoint,
            }
            self._queue_launch(spec, str(workbook_path), len(tasks))
            self.current_cell.set(
                f"{checkpoint.worksheet}!{checkpoint.last_completed_cell or '—'} "
                f"(last completed row {checkpoint.last_completed_row})"
            )
            self._append_log(
                f"Recovery started from {workbook_path.name}; checkpoint row {checkpoint.last_completed_row}."
            )
        except Exception as error:
            messagebox.showerror("Cannot resume", str(error))

    def _check_recovery_on_startup(self) -> None:
        checkpoint = self.recovery_store.latest_incomplete()
        if checkpoint is None:
            return
        self._latest_recovery = checkpoint
        workbook_exists = Path(checkpoint.workbook_path).is_file()
        if workbook_exists:
            self.save_location.set(f"Save location: {checkpoint.workbook_path}")
            self.last_saved.set(f"Last saved: {checkpoint.last_save_timestamp or 'unknown'}")
            messagebox.showinfo(
                "Interrupted session found",
                f"An unfinished task was found for {checkpoint.workbook_name}.\n"
                f"Last fully completed row: {checkpoint.last_completed_row}.\n\n"
                "Use Resume Task to continue after checking the workbook.",
            )
        else:
            messagebox.showwarning(
                "Recovery workbook missing",
                f"An unfinished session exists, but its workbook could not be found:\n{checkpoint.workbook_path}",
            )

    def _restore_previous(self) -> None:
        history = self.recovery_store.history()
        if not history:
            messagebox.showinfo("Session history", "No recovery history was found.")
            return
        window = tk.Toplevel(self.root)
        window.title("Restore Previous Session")
        window.geometry("720x360")
        ttk.Label(window, text="Choose a checkpoint to restore:").pack(anchor="w", padx=12, pady=8)
        listing = tk.Listbox(window, height=12, font=("Segoe UI", 9))
        listing.pack(fill="both", expand=True, padx=12, pady=5)
        for item in history:
            listing.insert(
                "end",
                f"{item.last_save_timestamp} | row {item.last_completed_row}/{item.source_rows} | {item.workbook_name}",
            )
        listing.selection_set(0)

        def restore() -> None:
            selected = listing.curselection()
            if not selected:
                return
            item = history[selected[0]]
            window.destroy()
            self._resume_checkpoint(item)

        ttk.Button(window, text="Restore Selected Session", command=restore).pack(pady=(0, 10))

    def _save_now(self) -> None:
        if self.controller.running:
            self.controller.save_now()
            self._append_log("Save Now requested; Excel will save after the current keystroke.")
            return
        checkpoint = self._checkpoint or self._latest_recovery
        path = checkpoint.workbook_path if checkpoint else ""
        if not path or not Path(path).is_file():
            messagebox.showinfo("Save Now", "There is no saved output workbook yet.")
            return
        threading.Thread(target=self._save_idle_workbook, args=(path, checkpoint), daemon=True).start()

    def _save_idle_workbook(self, path: str, checkpoint: RecoveryCheckpoint | None) -> None:
        try:
            open_workbook_in_excel(path)
            time.sleep(0.5)
            activate_excel_workbook(path)
            pyautogui.hotkey("ctrl", "s")
            time.sleep(0.8)
            create_backup(path, Path(path).parent)
            if checkpoint:
                checkpoint.workbook_fingerprint = workbook_fingerprint(path)
                self.recovery_store.save(checkpoint)
                self.controller.messages.put(("checkpoint", checkpoint.to_dict()))
            self.controller.messages.put(("log", "Saved the current workbook and created a timestamped backup."))
        except Exception as error:
            self.controller.messages.put(("error", str(error)))

    def _stop(self) -> None:
        if self._pending_start:
            self.root.after_cancel(self._pending_start)
            self._pending_start = None
            self._pending_spec = None
            self.start_button.configure(state="normal")
            self._set_status("Stopped before typing")
            if self._checkpoint:
                self._checkpoint.completed = True
                self.recovery_store.save(self._checkpoint)
        else:
            self.controller.stop()

    def _refresh_counts(self) -> None:
        remaining = max(0, self._total - self._completed)
        percent = round(100 * self._completed / self._total) if self._total else 0
        self.completed_text.set(str(self._completed))
        self.remaining_text.set(str(remaining))
        self.progress_text.set(f"{percent}%")
        self.progressbar["value"] = percent

    def _set_status(self, value: str) -> None:
        self.status.set(value)

    def _append_log(self, value: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"{datetime.now().strftime('%H:%M:%S')}  {value}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _poll_messages(self) -> None:
        while True:
            try:
                kind, payload = self.controller.messages.get_nowait()
            except queue.Empty:
                break
            if kind == "status":
                self._set_status(payload)
            elif kind == "progress":
                completed, task, state = payload
                self.current_cell.set(f"{task.worksheet}!{task.coordinate} ({state})")
                self._completed = completed
                self._refresh_counts()
                if state == "Waiting for Excel":
                    self._set_status("Waiting for Excel")
                elif state == "Resuming":
                    self._set_status("Working")
            elif kind == "log":
                self._append_log(payload)
            elif kind == "checkpoint":
                data = payload
                self.last_saved.set(f"Last saved: {data['last_save_timestamp']}")
                self.save_location.set(f"Save location: {data['workbook_path']}")
            elif kind == "error":
                self._append_log("ERROR: " + payload)
                messagebox.showerror("Automation error", payload)
            elif kind == "finished":
                completed, stopped = payload
                self._completed = completed
                self._refresh_counts()
                self.start_button.configure(state="normal")
                if self._checkpoint and not stopped and completed >= self._total:
                    self._checkpoint.completed = True
                    self.recovery_store.save(self._checkpoint)
                    self.last_saved.set(f"Last saved: {self._checkpoint.last_save_timestamp} (complete)")
        if self._closing:
            if self.controller.running:
                self.root.after(100, self._poll_messages)
                return
            self.controller.close()
            self.root.destroy()
            return
        self.root.after(100, self._poll_messages)

    def _on_close(self) -> None:
        if self.controller.running:
            if not messagebox.askyesno(
                "Stop and save?", "Stop the current run, save the workbook, and close the application?"
            ):
                return
            self._closing = True
            self.controller.stop()
            self._set_status("Saving before close…")
            return
        if self._pending_start:
            self._stop()
        self.controller.close()
        self.root.destroy()
