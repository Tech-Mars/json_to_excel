"""Typed data contracts for the JSON-to-Excel conversion pipeline."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any


class ArrayStrategy(str, Enum):
    """Strategy for normalizing list values inside JSON records."""

    JOIN = "join"
    EXPLODE = "explode"


@dataclass(frozen=True)
class NormalizeOptions:
    """Configuration options for flattening and normalizing parsed JSON records."""

    sep: str = "."
    max_depth: int | None = None
    array_strategy: ArrayStrategy = ArrayStrategy.JOIN
    join_delim: str = ", "
    max_rows: int = 1_048_575


@dataclass(frozen=True)
class ExportOptions:
    """Configuration options for writing a normalized table to an Excel workbook."""

    sheet_name: str = "Data"
    max_col_width: int = 50
    freeze_header: bool = True
    enable_autofilter: bool = True


@dataclass
class ParseResult:
    """Output of the JSON parser stage."""

    records: list[dict[str, Any]]
    warnings: list[str] = field(default_factory=list)


@dataclass
class TableSheet:
    """Normalized tabular representation ready for spreadsheet export."""

    name: str
    columns: list[str]
    rows: list[list[Any]]
    warnings: list[str] = field(default_factory=list)


@dataclass
class ExportResult:
    """Summary of a completed Excel export."""

    output_path: Path
    row_count: int
    column_count: int
    warnings: list[str] = field(default_factory=list)
