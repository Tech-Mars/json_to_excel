"""Offline-first JSON-to-Excel converter package."""

from __future__ import annotations

from pathlib import Path

from json_to_excel.exporter import export_to_excel
from json_to_excel.models import (
    ArrayStrategy,
    ExportOptions,
    ExportResult,
    NormalizeOptions,
    ParseResult,
    TableSheet,
)
from json_to_excel.normalizer import normalize_records
from json_to_excel.parser import parse_json_text

__all__ = [
    "ArrayStrategy",
    "ExportOptions",
    "ExportResult",
    "NormalizeOptions",
    "ParseResult",
    "TableSheet",
    "convert_json_file",
    "convert_json_text",
    "export_to_excel",
    "normalize_records",
    "parse_json_text",
]


def convert_json_text(
    raw_text: str,
    output_path: str | Path,
    normalize_options: NormalizeOptions | None = None,
    export_options: ExportOptions | None = None,
) -> ExportResult:
    """Parse raw JSON/JSONL text, normalize it, and write a formatted .xlsx file."""
    parsed = parse_json_text(raw_text)
    sheet_name = export_options.sheet_name if export_options else "Data"
    sheet = normalize_records(parsed, options=normalize_options, sheet_name=sheet_name)
    return export_to_excel(sheet, output_path, options=export_options)


def convert_json_file(
    input_path: str | Path,
    output_path: str | Path,
    normalize_options: NormalizeOptions | None = None,
    export_options: ExportOptions | None = None,
) -> ExportResult:
    """Read a JSON/JSONL file from disk and convert it to a formatted .xlsx file."""
    raw_text = Path(input_path).read_text(encoding="utf-8")
    return convert_json_text(
        raw_text,
        output_path=output_path,
        normalize_options=normalize_options,
        export_options=export_options,
    )
