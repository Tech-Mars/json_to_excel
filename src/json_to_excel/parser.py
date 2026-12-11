"""Tolerant JSON and JSONL parser supporting common real-world input shapes."""

from __future__ import annotations

import json
import re
from typing import Any

from json_to_excel.models import ParseResult

_FENCE_RE = re.compile(
    r"^\s*```(?:json|jsonl|ndjson)?\s*\n(.*?)\n\s*```\s*$",
    re.DOTALL | re.IGNORECASE,
)


def strip_markdown_fences(raw_text: str) -> str:
    """Remove surrounding Markdown code fences if the input is wrapped in them."""
    match = _FENCE_RE.match(raw_text)
    if match:
        return match.group(1)
    return raw_text


def _coerce_top_level(data: Any) -> list[dict[str, Any]]:
    """Normalize any valid parsed JSON value into a non-empty list of record dicts."""
    if isinstance(data, list):
        if not data:
            raise ValueError("JSON array is empty.")
        records: list[dict[str, Any]] = []
        for item in data:
            if isinstance(item, dict):
                records.append(item)
            else:
                records.append({"value": item})
        return records

    if isinstance(data, dict):
        if not data:
            raise ValueError("JSON object is empty.")
        return [data]

    return [{"value": data}]


def _parse_jsonl(cleaned: str) -> ParseResult:
    """Parse newline-delimited JSON (JSONL / NDJSON), skipping invalid lines with warnings."""
    records: list[dict[str, Any]] = []
    warnings: list[str] = []

    for line_no, raw_line in enumerate(cleaned.splitlines(), start=1):
        line = raw_line.strip()
        if not line:
            continue
        try:
            parsed = json.loads(line)
        except json.JSONDecodeError as exc:
            warnings.append(f"Skipped invalid JSONL line {line_no}: {exc.msg}")
            continue

        if isinstance(parsed, dict):
            records.append(parsed)
        else:
            records.append({"value": parsed})

    if not records:
        raise ValueError("Input is not valid JSON or JSONL.")

    return ParseResult(records=records, warnings=warnings)


def parse_json_text(raw_text: str) -> ParseResult:
    """Parse raw JSON or JSONL text (optionally Markdown-fenced) into record dicts."""
    if not raw_text or not raw_text.strip():
        raise ValueError("Input is empty.")

    cleaned = strip_markdown_fences(raw_text).strip()
    if not cleaned:
        raise ValueError("Input is empty.")

    try:
        data = json.loads(cleaned)
    except json.JSONDecodeError:
        return _parse_jsonl(cleaned)

    return ParseResult(records=_coerce_top_level(data))
