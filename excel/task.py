"""Small immutable descriptions of cell writes prepared for the runner."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any


@dataclass(frozen=True, slots=True)
class CellTask:
    """A single value to type into a worksheet cell."""

    worksheet: str
    coordinate: str
    value: Any
    source_row: int | None = None
    source_column: int | None = None

    @property
    def display_value(self) -> str:
        """Convert a loaded value to the text that will be typed in Excel."""
        if self.value is None:
            return ""
        return str(self.value)
