"""Normalize nested JSON records into a flat tabular sheet."""

from __future__ import annotations

import json
from typing import Any

from json_to_excel.models import ArrayStrategy, NormalizeOptions, ParseResult, TableSheet


def _serialize_complex(value: Any) -> str:
    """Serialize a non-primitive value into a compact JSON string."""
    return json.dumps(value, ensure_ascii=False)


def _format_joined_list(items: list[Any], delim: str) -> str:
    """Format a list into a single cell string (joining primitives, JSON-encoding objects)."""
    if not items:
        return ""
    if any(isinstance(item, (dict, list)) for item in items):
        return _serialize_complex(items)
    return delim.join("" if item is None else str(item) for item in items)


def _flatten_dict(
    record: dict[str, Any],
    options: NormalizeOptions,
    warnings: list[str],
    prefix: str = "",
    depth: int = 0,
) -> dict[str, Any]:
    """Recursively flatten nested dictionaries according to NormalizeOptions."""
    flat: dict[str, Any] = {}

    for raw_key, value in record.items():
        key = f"{prefix}{options.sep}{raw_key}" if prefix else str(raw_key)

        if isinstance(value, dict) and value:
            if options.max_depth is not None and depth >= options.max_depth:
                _assign_unique_key(flat, key, _serialize_complex(value), warnings)
            else:
                nested = _flatten_dict(value, options, warnings, prefix=key, depth=depth + 1)
                for nested_key, nested_val in nested.items():
                    _assign_unique_key(flat, nested_key, nested_val, warnings)
        elif isinstance(value, dict):
            # Empty dict {}
            _assign_unique_key(flat, key, "", warnings)
        elif isinstance(value, list) and options.array_strategy == ArrayStrategy.JOIN:
            _assign_unique_key(
                flat,
                key,
                _format_joined_list(value, options.join_delim),
                warnings,
            )
        else:
            _assign_unique_key(flat, key, value, warnings)

    return flat


def _assign_unique_key(
    target: dict[str, Any],
    key: str,
    value: Any,
    warnings: list[str],
) -> None:
    """Insert key into target, disambiguating on collision with a warning."""
    if key not in target:
        target[key] = value
        return

    suffix = 2
    candidate = f"{key}_{suffix}"
    while candidate in target:
        suffix += 1
        candidate = f"{key}_{suffix}"
    warnings.append(f"Column name collision on '{key}'; renamed to '{candidate}'.")
    target[candidate] = value


def _explode_row(flat_row: dict[str, Any]) -> list[dict[str, Any]]:
    """Explode any list-valued fields in a flattened row into multiple rows."""
    list_keys = [k for k, v in flat_row.items() if isinstance(v, list)]
    if not list_keys:
        return [flat_row]

    rows = [flat_row]
    for key in list_keys:
        next_rows: list[dict[str, Any]] = []
        for row in rows:
            items = row[key]
            if not items:
                updated = dict(row)
                updated[key] = None
                next_rows.append(updated)
            else:
                for item in items:
                    updated = dict(row)
                    updated[key] = (
                        _serialize_complex(item) if isinstance(item, (dict, list)) else item
                    )
                    next_rows.append(updated)
        rows = next_rows
    return rows


def _estimate_exploded_rows(flat_rows: list[dict[str, Any]]) -> int:
    """Estimate total output rows before materializing Cartesian products."""
    total = 0
    for row in flat_rows:
        multiplier = 1
        for value in row.values():
            if isinstance(value, list) and len(value) > 0:
                multiplier *= len(value)
        total += multiplier
    return total


def normalize_records(
    parse_result: ParseResult,
    options: NormalizeOptions | None = None,
    sheet_name: str = "Data",
) -> TableSheet:
    """Flatten parsed JSON records into a tabular TableSheet with ordered columns."""
    opts = options or NormalizeOptions()
    warnings = list(parse_result.warnings)

    flat_rows = [_flatten_dict(record, opts, warnings) for record in parse_result.records]

    if opts.array_strategy == ArrayStrategy.EXPLODE:
        estimated = _estimate_exploded_rows(flat_rows)
        if estimated > opts.max_rows:
            raise ValueError(
                f"Exploding arrays would produce {estimated:,} rows, "
                f"exceeding the {opts.max_rows:,}-row Excel limit. "
                "Use 'join' array mode instead."
            )
        expanded: list[dict[str, Any]] = []
        for row in flat_rows:
            expanded.extend(_explode_row(row))
        flat_rows = expanded
    elif len(flat_rows) > opts.max_rows:
        raise ValueError(
            f"Record count ({len(flat_rows):,}) exceeds the {opts.max_rows:,}-row Excel limit."
        )

    columns: list[str] = []
    seen: set[str] = set()
    for row in flat_rows:
        for key in row:
            if key not in seen:
                seen.add(key)
                columns.append(key)

    matrix = [[row.get(col) for col in columns] for row in flat_rows]
    return TableSheet(name=sheet_name, columns=columns, rows=matrix, warnings=warnings)
