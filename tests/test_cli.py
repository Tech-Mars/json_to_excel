"""Tests for json_to_excel.cli."""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from json_to_excel.cli import main


def test_cli_file_to_excel_explode(tmp_path: Path) -> None:
    in_file = tmp_path / "input.json"
    out_file = tmp_path / "output.xlsx"
    in_file.write_text('[{"id": 1, "items": ["a", "b"]}]', encoding="utf-8")

    exit_code = main([str(in_file), "-o", str(out_file), "--array-mode", "explode"])
    assert exit_code == 0
    assert out_file.is_file()

    wb = load_workbook(out_file)
    ws = wb.active
    assert ws is not None
    assert ws.max_row == 3  # 1 header + 2 exploded rows


def test_cli_missing_file_returns_error(tmp_path: Path) -> None:
    exit_code = main([str(tmp_path / "missing.json"), "-o", str(tmp_path / "out.xlsx")])
    assert exit_code == 1
