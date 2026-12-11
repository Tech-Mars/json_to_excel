"""Tests for json_to_excel.normalizer."""

from __future__ import annotations

import pytest

from json_to_excel.models import ArrayStrategy, NormalizeOptions, ParseResult
from json_to_excel.normalizer import normalize_records


def test_flatten_nested_dicts_and_join_arrays() -> None:
    parsed = ParseResult(
        records=[
            {
                "id": 1,
                "user": {"name": "Ada", "meta": {"tier": "pro"}},
                "tags": ["a", "b"],
            }
        ]
    )
    sheet = normalize_records(parsed)
    assert sheet.columns == ["id", "user.name", "user.meta.tier", "tags"]
    assert sheet.rows == [[1, "Ada", "pro", "a, b"]]


def test_max_depth_serializes_deeper_dicts() -> None:
    parsed = ParseResult(records=[{"user": {"meta": {"tier": "pro"}}}])
    sheet = normalize_records(parsed, NormalizeOptions(max_depth=1))
    assert sheet.columns == ["user.meta"]
    assert sheet.rows == [['{"tier": "pro"}']]


def test_column_collision_disambiguated_with_warning() -> None:
    parsed = ParseResult(records=[{"user.name": "flat", "user": {"name": "nested"}}])
    sheet = normalize_records(parsed)
    assert sheet.columns == ["user.name", "user.name_2"]
    assert sheet.rows == [["flat", "nested"]]
    assert len(sheet.warnings) == 1


def test_explode_arrays_and_preserve_empty_array() -> None:
    parsed = ParseResult(
        records=[
            {"id": 1, "tags": ["x", "y"]},
            {"id": 2, "tags": []},
        ]
    )
    sheet = normalize_records(parsed, NormalizeOptions(array_strategy=ArrayStrategy.EXPLODE))
    assert sheet.columns == ["id", "tags"]
    assert sheet.rows == [[1, "x"], [1, "y"], [2, None]]


def test_explode_row_limit_guard() -> None:
    parsed = ParseResult(records=[{"a": [1, 2, 3], "b": [4, 5, 6]}])
    with pytest.raises(ValueError, match="exceeding the 5-row Excel limit"):
        normalize_records(
            parsed,
            NormalizeOptions(array_strategy=ArrayStrategy.EXPLODE, max_rows=5),
        )
