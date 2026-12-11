"""Tests for json_to_excel.parser."""

from __future__ import annotations

import pytest

from json_to_excel.parser import parse_json_text


def test_parse_list_of_objects() -> None:
    result = parse_json_text('[{"a": 1}, {"a": 2, "b": "x"}]')
    assert result.records == [{"a": 1}, {"a": 2, "b": "x"}]
    assert result.warnings == []


def test_parse_markdown_fenced_json() -> None:
    raw = '```json\n{"name": "Ada", "role": "admin"}\n```'
    result = parse_json_text(raw)
    assert result.records == [{"name": "Ada", "role": "admin"}]


def test_parse_top_level_primitives_and_scalar() -> None:
    assert parse_json_text("[1, 2, 3]").records == [{"value": 1}, {"value": 2}, {"value": 3}]
    assert parse_json_text('"hello"').records == [{"value": "hello"}]


def test_parse_jsonl_skips_invalid_lines_with_warning() -> None:
    raw = '{"id": 1}\nnot-json\n{"id": 2}\n'
    result = parse_json_text(raw)
    assert result.records == [{"id": 1}, {"id": 2}]
    assert len(result.warnings) == 1
    assert "line 2" in result.warnings[0]


@pytest.mark.parametrize("raw", ["", "   \n ", "[]", "{}", "not valid json at all"])
def test_parse_invalid_or_empty_raises(raw: str) -> None:
    with pytest.raises(ValueError):
        parse_json_text(raw)
