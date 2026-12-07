# Cyfix turtlle

A Windows desktop application that enters tabular data into Microsoft Excel through keyboard automation. It reads CSV, XLSX, and TXT files, types values into individual cells at a human-paced rate, saves the resulting workbook to a chosen folder, creates timestamped backups, and maintains atomic recovery checkpoints.

## Start the app

Double-click **`Cyfix turtlle.exe`** in this folder. This latest build allows you to leave Starting workbook blank; the app then creates a workbook automatically. The packaged app includes Python and its required libraries; Microsoft Excel desktop is still required.

For a test, select the included `sample_input.xlsx` as the Input file and choose `SampleData` as the Source sheet. It contains 50 fictional company records across 14 columns (staff ID, names, department, job title, office, hire date, employment type, manager ID, hours, salary, performance, training, and status). All names and details are invented for testing. Leave Starting workbook blank; the bot will create an output workbook for you.

To rebuild the executable after changing the Python source, install `requirements-build.txt` in `.venv`, then run `build_exe.ps1` from PowerShell. The rebuilt `Cyfix turtlle.exe` is written directly into this folder.

## What it does

- Loads CSV, XLSX, and TXT data. TXT lines are one-column rows unless they contain tabs, in which case tabs separate columns. XLSX formulas are read from their last cached values when available.
- Lets you choose an input worksheet, an optional starting workbook, a target worksheet, a starting cell, an output folder, and a custom output filename. Without a starting workbook, it creates a new blank workbook automatically.
- Uses the open Excel desktop application for typing, Save As, and workbook saves. It enters each non-empty source cell individually and retains the destination workbook's existing cell formatting.
- Provides configurable seconds per character and a random pause range after every entered cell. Defaults are 0.08 seconds per character and 3–5 seconds between cells.
- Saves the workbook after each completed source row. A configurable time interval also triggers a save when it elapses during a long row. **Save Now** requests a save after the current cell operation.
- Creates a timestamped workbook backup after row saves and manual saves, under `ExcelBotBackups` inside the selected output folder.
- Writes an atomic checkpoint after every source row and maintains timestamped checkpoint history. Checkpoints include source and workbook paths, worksheet, last completed row and cell, completed and remaining row counts, save time, settings, and file fingerprints.
- Offers **Resume Task** and **Restore Previous Session**. On restart it notifies you about the latest unfinished session and its last completed row. Resume verifies that the input and output workbooks exist, asks about files changed since the checkpoint, and skips cells whose saved values already match the input.
- Blocks occupied destination cells unless you enable overwrite and confirm. Existing output files also require explicit permission and a separate confirmation.
- Provides Start, Pause, Resume, Stop, global emergency stop (`Ctrl+Alt+Esc`), live progress, current cell, completed/remaining counts, and an activity log.
- Allows only one dashboard instance at a time. Launching the app again shows an “already open” message instead of creating another dashboard.

## What it does not do

- It does not run on macOS or Linux, or without the Microsoft Excel desktop application. This version is built for Windows 10/11.
- It does not make the task invisible: Excel must be in the foreground when typing. Avoid using the keyboard or mouse in the workbook during a run. Moving the pointer is fine. If it reaches a screen corner, PyAutoGUI's safety stop pauses the bot; move the pointer away and click Resume to retry the current cell from the beginning. The control panel may be behind Excel; use its taskbar button to monitor it.
- It does not type non-ASCII text, tabs, or embedded line breaks reliably. Such values stop the run with an error. Split tabular fields into separate cells and convert unsupported text before starting. Unicode file paths are supported for Save As.
- It does not reproduce formatting from the input file or provide formatting commands. It preserves the formatting already present in the target workbook while changing cell values.
- It cannot checkpoint a partially typed row as complete. It saves and checkpoints after each full row. On resume, it checks already-saved cell values to avoid repeating completed entries; unsaved work from a crash during the current row may need to be entered again.
- It cannot guarantee recovery if the workbook file itself is corrupted, deleted, or inaccessible. Timestamped backups are provided so you can restore a prior saved copy.
- It does not protect against another person editing the workbook during a live run. It detects changes before recovery and asks before continuing, but keep the output workbook closed in other applications while the bot is running.
- It does not automatically remove old backups or recovery history. Review and delete them manually when they are no longer needed.

## Requirements

- Windows 10 or 11
- Python 3.10 or newer
- Microsoft Excel desktop installed and associated with `.xlsx` / `.xlsm` files

Python is only required when running from source or rebuilding the executable.

## Install and run

Open PowerShell in this folder and run:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python main.py
```

If PowerShell blocks activation, use `.venv\Scripts\python.exe -m pip install -r requirements.txt` followed by `.venv\Scripts\python.exe main.py`.

## Use a new run

1. Select the input data file and, for XLSX input, its worksheet. This is the only required file.
2. Optionally select a starting workbook if you want to fill in an existing formatted workbook. If you leave it blank, the app creates a new workbook with a `Sheet1` tab; you can type a different target sheet name.
3. Choose the target worksheet and first destination cell. Choose an output folder and filename, or keep the defaults: an `ExcelBotOutput` folder beside the input file and `<input>_completed.xlsx`. When you use a starting workbook, the app also makes a timestamped backup of it in the output folder's `ExcelBotBackups` directory.
4. Choose typing pace, per-cell delay range, and auto-save interval. The bot always saves after every completed source row for recovery; the interval is an additional time-based save trigger.
5. If any destination cell already contains a value, enable overwrite and accept the cell-overwrite confirmation. If the output filename already exists, separately enable output replacement and confirm it. The app launches the selected workbook directly in Microsoft Excel and waits for Excel's workbook window before typing; a slow Excel startup no longer triggers an early typing error.
6. Keep Excel in the foreground. Use Pause, Resume, Stop, or `Ctrl+Alt+Esc` as needed. **Save Now** saves the current output and creates a backup.

When a starting workbook is selected, Excel opens it and saves it as the selected output workbook. The output path must differ from the starting workbook path, so the original remains as the source copy. When no starting workbook is selected, the app creates the output workbook and opens it in Excel. Excel handles all cell entry and subsequent workbook saves.

## Recovery and files

- Current checkpoints and timestamped recovery history are stored under `%LOCALAPPDATA%\ExcelAutomationBot\recovery` (typically `C:\Users\<user>\AppData\Local\ExcelAutomationBot\recovery`). Checkpoints are written to a temporary file, flushed, and atomically replaced so an interrupted write does not leave a half-written current checkpoint.
- **Resume Task** reconstructs tasks from the original input file and checks the saved output workbook for matching values before typing. If the workbook or input changed since the checkpoint, the app asks before resuming. Conflicting occupied cells still require the overwrite option and confirmation.
- **Reset Selections** clears the selected input, starting workbook, output folder and filename, worksheet choices, and returns the start cell to A1. It is blocked while a run is active and does not delete saved work or recovery checkpoints.
- Before a new run or recovery, the app asks you to save and close any open copies of the workbook. Its safety and recovery scans read the saved file and cannot inspect unsaved edits held only in an Excel window.
- **Restore Previous Session** opens a timestamped checkpoint list. Choose the checkpoint you want to restore; the same existence, change, and duplicate checks apply.
- **START NEW TASK** uses the current input and settings as a fresh run. Once the new run has passed the workbook safety checks, it clears unfinished recovery checkpoints from earlier tasks so they do not reappear later. Completed workbook files and timestamped workbook backups are kept.
- A normal Stop saves the workbook and records the last fully completed row. Closing the app during a run prompts to stop and save before exit. A forced process termination relies on the most recent completed-row save and checkpoint.
- If Excel's Save As dialog does not accept the output path, stop the run and check the output file and Excel window before retrying. Keep paths and filenames on a local or reliable drive for recovery.

## Tests

Run unit tests from this folder:

```powershell
python -m unittest discover -s tests -v
```

The tests cover data loading, worksheet mapping, overwrite/recovery checks, checkpoint history, output collision handling, and timestamped backups. They do not automate Excel's dialogs or simulate a Windows crash; verify the first run with a small workbook before using larger files.
