"""Atomic crash-recovery checkpoints and immutable session history."""

from __future__ import annotations

import json
import os
import tempfile
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from uuid import uuid4


def timestamp() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


@dataclass(slots=True)
class RecoveryCheckpoint:
    session_id: str
    input_path: str
    input_sheet: str | None
    workbook_name: str
    workbook_path: str
    worksheet: str
    start_cell: str
    source_rows: int
    total_tasks: int
    last_completed_row: int = 0
    last_completed_cell: str = ""
    completed_rows: int = 0
    remaining_rows: int = 0
    completed_tasks: int = 0
    last_save_timestamp: str = ""
    workbook_fingerprint: str = ""
    input_fingerprint: str = ""
    completed: bool = False
    settings: dict[str, float] = field(default_factory=dict)
    schema_version: int = 1

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, value: dict[str, Any]) -> "RecoveryCheckpoint":
        if value.get("schema_version") != 1:
            raise ValueError("Unsupported recovery checkpoint version.")
        return cls(**value)


class RecoveryStore:
    """Stores one atomic current checkpoint per session plus timestamped history."""

    def __init__(self, root: str | Path | None = None) -> None:
        if root is None:
            base = Path(os.environ.get("LOCALAPPDATA", Path.home()))
            root = base / "ExcelAutomationBot" / "recovery"
        self.root = Path(root)
        self.history_dir = self.root / "history"

    def _atomic_json(self, path: Path, payload: dict[str, Any]) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        temporary: str | None = None
        try:
            with tempfile.NamedTemporaryFile(
                mode="w", encoding="utf-8", dir=path.parent,
                prefix=f".{path.name}.", suffix=".tmp", delete=False,
            ) as stream:
                temporary = stream.name
                json.dump(payload, stream, ensure_ascii=False, indent=2)
                stream.flush()
                os.fsync(stream.fileno())
            os.replace(temporary, path)
        finally:
            if temporary and os.path.exists(temporary):
                os.unlink(temporary)

    def save(self, checkpoint: RecoveryCheckpoint) -> None:
        checkpoint.last_save_timestamp = timestamp()
        payload = checkpoint.to_dict()
        self._atomic_json(self.root / f"{checkpoint.session_id}.json", payload)
        history_name = f"{checkpoint.last_save_timestamp.replace(':', '-')}-{uuid4().hex[:8]}.json"
        self._atomic_json(self.history_dir / history_name, payload)

    def load(self, session_id: str) -> RecoveryCheckpoint:
        path = self.root / f"{session_id}.json"
        with path.open("r", encoding="utf-8") as stream:
            return RecoveryCheckpoint.from_dict(json.load(stream))

    def clear_incomplete(self) -> int:
        """Remove unfinished checkpoints and history so they cannot revive an abandoned task."""
        removed_sessions: set[str] = set()
        for folder in (self.root, self.history_dir):
            for path in folder.glob("*.json"):
                try:
                    with path.open("r", encoding="utf-8") as stream:
                        payload = json.load(stream)
                    if isinstance(payload, dict) and payload.get("completed") is False:
                        removed_sessions.add(str(payload.get("session_id", path.stem)))
                        path.unlink()
                except (OSError, ValueError, TypeError, json.JSONDecodeError):
                    continue
        return len(removed_sessions)

    def latest_incomplete(self) -> RecoveryCheckpoint | None:
        candidates: list[RecoveryCheckpoint] = []
        for path in self.root.glob("*.json"):
            try:
                with path.open("r", encoding="utf-8") as stream:
                    item = RecoveryCheckpoint.from_dict(json.load(stream))
                if not item.completed:
                    candidates.append(item)
            except (OSError, ValueError, TypeError, json.JSONDecodeError):
                continue
        return max(candidates, key=lambda item: item.last_save_timestamp, default=None)

    def history(self, limit: int = 100) -> list[RecoveryCheckpoint]:
        items: list[RecoveryCheckpoint] = []
        for path in self.history_dir.glob("*.json"):
            try:
                with path.open("r", encoding="utf-8") as stream:
                    items.append(RecoveryCheckpoint.from_dict(json.load(stream)))
            except (OSError, ValueError, TypeError, json.JSONDecodeError):
                continue
        items.sort(key=lambda item: item.last_save_timestamp, reverse=True)
        return items[:limit]
