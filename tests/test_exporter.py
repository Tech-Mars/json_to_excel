"""Tests for json_to_excel.exporter and round-trip openpyxl verification."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import load_workbook

from json_to_excel import ArrayStrategy, ExportOptions, NormalizeOptions, convert_json_file
from json_to_excel.exporter import export_to_excel, sanitize_sheet_name
from json_to_excel.models import TableSheet


def test_export_round_trip_formatting_and_safety(tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    sheet = TableSheet(
        name="Report",
        columns=["zip_code", "neg_num", "formula", "tab_formula", "utc_dt", "huge"],
        rows=[
            [
                "00123",
                -42,
                "=SUM(A1:A2)",
                "\t=cmd|' /C calc'!A0",
                dt.datetime(2026, 1, 2, 3, 4, 5, tzinfo=dt.timezone.utc),
                "x" * 33_000,
            ]
        ],
    )
    opts = ExportOptions(sheet_name="My/Very*Long:SheetName[1234567890]")
    result = export_to_excel(sheet, out, opts)
    assert result.row_count == 1
    assert result.column_count == 6
    assert len(result.warnings) == 1

    wb = load_workbook(out)
    assert len(wb.sheetnames[0]) <= 31
    ws = wb.active
    assert ws is not None
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref == "A1:F2"
    assert ws["A1"].font.bold is True

    # Leading-zero string preserved, negative number stays numeric, formulas stay string-typed
    assert ws["A2"].value == "00123"
    assert ws["A2"].data_type == "s"
    assert ws["B2"].value == -42
    assert ws["C2"].value == "=SUM(A1:A2)"
    assert ws["C2"].data_type == "s"
    assert ws["D2"].data_type == "s"
    assert ws["E2"].value == dt.datetime(2026, 1, 2, 3, 4, 5)
    assert len(str(ws["F2"].value)) == 32_767


def test_sanitize_sheet_name() -> None:
    assert sanitize_sheet_name("bad/name:here?") == "bad_name_here_"
    assert len(sanitize_sheet_name("a" * 50)) == 31


def test_dummy_json_end_to_end(tmp_path: Path) -> None:
    repo_root = Path(__file__).resolve().parent.parent
    dummy_path = repo_root / "dummy.json"
    out_path = tmp_path / "dummy.xlsx"

    result = convert_json_file(
        dummy_path,
        out_path,
        normalize_options=NormalizeOptions(array_strategy=ArrayStrategy.JOIN),
    )
    assert result.row_count == 5
    assert result.column_count == 11  # field9 expands into field9.key1 and field9.key2

    wb = load_workbook(out_path)
    ws = wb.active
    assert ws is not None
    headers = [cell.value for cell in ws[1]]
    assert "field9.key1" in headers
    assert "field9.key2" in headers
