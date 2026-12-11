"""Styled, formula-safe Excel (.xlsx) exporter built on openpyxl."""

from __future__ import annotations

import datetime as dt
import re
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.cell import Cell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from json_to_excel.models import ExportOptions, ExportResult, TableSheet

_EXCEL_MAX_CELL_LEN = 32_767
_EXCEL_MAX_SHEET_LEN = 31
_INVALID_SHEET_CHARS = re.compile(r"[\\/*?:\[\]]")
_FORMULA_PREFIXES = ("=", "+", "-", "@")

_HEADER_FONT = Font(bold=True, color="FFFFFF")
_HEADER_FILL = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")


def sanitize_sheet_name(name: str) -> str:
    """Clean and truncate a worksheet title to comply with Excel's 31-char rule."""
    cleaned = _INVALID_SHEET_CHARS.sub("_", name).strip() or "Data"
    return cleaned[:_EXCEL_MAX_SHEET_LEN]


def _prepare_cell_value(
    value: Any,
    warnings: list[str],
    col_name: str,
    row_idx: int,
) -> tuple[Any, bool]:
    """Prepare a cell value for openpyxl and indicate if it must be forced as string."""
    if value is None:
        return None, False

    if isinstance(value, dt.datetime):
        if value.tzinfo is not None:
            return value.astimezone(dt.timezone.utc).replace(tzinfo=None), False
        return value, False

    if isinstance(value, (bool, int, float, dt.date)):
        return value, False

    text = str(value)
    if len(text) > _EXCEL_MAX_CELL_LEN:
        text = text[: _EXCEL_MAX_CELL_LEN - 3] + "..."
        warnings.append(
            f"Truncated value in '{col_name}' at row {row_idx} to {_EXCEL_MAX_CELL_LEN} chars."
        )

    stripped = text.lstrip(" \t\r\n")
    is_formula_like = stripped.startswith(_FORMULA_PREFIXES)
    return text, is_formula_like


def _write_cell(
    ws: Worksheet,
    row_idx: int,
    col_idx: int,
    value: Any,
    col_name: str,
    warnings: list[str],
) -> int:
    """Write a single cell safely and return its display length for width calculation."""
    prepared, force_string = _prepare_cell_value(value, warnings, col_name, row_idx)
    cell: Cell = ws.cell(row=row_idx, column=col_idx, value=prepared)
    if force_string and prepared is not None:
        cell.data_type = "s"
    return len(str(prepared)) if prepared is not None else 0


def export_to_excel(
    sheet: TableSheet,
    output_path: str | Path,
    options: ExportOptions | None = None,
) -> ExportResult:
    """Write a normalized TableSheet to a styled, formula-safe .xlsx file."""
    opts = options or ExportOptions(sheet_name=sheet.name)
    target_path = Path(output_path)
    target_path.parent.mkdir(parents=True, exist_ok=True)

    warnings = list(sheet.warnings)
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = sanitize_sheet_name(opts.sheet_name)

    col_widths: list[int] = [len(col) for col in sheet.columns]

    # Write header row
    for col_idx, col_name in enumerate(sheet.columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL

    # Write data rows
    for row_offset, row_values in enumerate(sheet.rows, start=2):
        for col_idx, (col_name, value) in enumerate(zip(sheet.columns, row_values), start=1):
            display_len = _write_cell(ws, row_offset, col_idx, value, col_name, warnings)
            if display_len > col_widths[col_idx - 1]:
                col_widths[col_idx - 1] = display_len

    # Apply column widths, freeze header, and AutoFilter
    for col_idx, width in enumerate(col_widths, start=1):
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = min(max(width + 3, 10), opts.max_col_width)

    if opts.freeze_header:
        ws.freeze_panes = "A2"

    if opts.enable_autofilter and sheet.columns:
        last_col = get_column_letter(len(sheet.columns))
        last_row = max(len(sheet.rows) + 1, 1)
        ws.auto_filter.ref = f"A1:{last_col}{last_row}"

    wb.save(target_path)

    return ExportResult(
        output_path=target_path,
        row_count=len(sheet.rows),
        column_count=len(sheet.columns),
        warnings=warnings,
    )
