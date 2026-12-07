"""Output path validation, workbook fingerprints, and timestamped backups."""

from __future__ import annotations

import hashlib
import os
import shutil
import tempfile
import time
from datetime import datetime
from pathlib import Path


def wait_for_stable_file(path: str | Path, timeout: float = 30.0) -> None:
    """Wait until Excel's save has produced a non-empty, stable file on disk."""
    target = Path(path)
    deadline = time.monotonic() + timeout
    previous: tuple[int, int] | None = None
    stable_checks = 0
    while time.monotonic() < deadline:
        try:
            stat = target.stat()
            current = (stat.st_size, stat.st_mtime_ns)
            if stat.st_size > 0 and current == previous:
                stable_checks += 1
                if stable_checks >= 3:
                    return
            else:
                stable_checks = 0
            previous = current
        except FileNotFoundError:
            stable_checks = 0
            previous = None
        time.sleep(0.25)
    raise TimeoutError(f"Excel did not finish saving the workbook in time: {target}")


def workbook_fingerprint(path: str | Path) -> str:
    """Return a content hash suitable for detecting outside workbook changes."""
    target = Path(path)
    digest = hashlib.sha256()
    with target.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def create_backup(workbook_path: str | Path, output_dir: str | Path) -> Path:
    """Make a collision-safe, timestamped copy of a saved workbook."""
    workbook = Path(workbook_path)
    if not workbook.is_file():
        raise FileNotFoundError(f"Saved workbook was not found: {workbook}")
    backup_dir = Path(output_dir) / "ExcelBotBackups"
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    backup = backup_dir / f"{workbook.stem}_{stamp}{workbook.suffix}"
    temporary: str | None = None
    try:
        with tempfile.NamedTemporaryFile(dir=backup_dir, prefix=".backup_", suffix=workbook.suffix, delete=False) as stream:
            temporary = stream.name
        shutil.copy2(workbook, temporary)
        os.replace(temporary, backup)
    finally:
        if temporary and os.path.exists(temporary):
            os.unlink(temporary)
    return backup


def ensure_output_path(path: str | Path, allow_existing: bool) -> Path:
    """Validate a custom workbook output path and enforce overwrite consent."""
    target = Path(path)
    if target.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("Output filename must end in .xlsx or .xlsm.")
    if any(char in target.name for char in '<>:"/\\|?*') or target.name.endswith((" ", ".")):
        raise ValueError("Output filename contains characters that Windows does not allow.")
    reserved = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}
    if target.stem.upper() in reserved:
        raise ValueError("Output filename uses a reserved Windows device name.")
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists() and not allow_existing:
        raise FileExistsError(f"Output workbook already exists: {target}")
    if target.exists() and not target.is_file():
        raise ValueError("The selected output path is not a file.")
    return target
