# v1 Specification — JSON to Excel Converter

## Goal

Deliver a reliable, offline-first, privacy-safe tool that converts clipboard or file JSON into clean, readable `.xlsx` workbooks, using a scalable `src/json_to_excel/` package architecture.

---

## 1. Project Layout

```text
src/json_to_excel/
├── __init__.py      # Public convert() API & package exports
├── models.py        # Typed dataclasses & enums for pipeline contracts
├── parser.py        # Tolerant JSON / JSONL / Markdown-fence parsing
├── normalizer.py    # Dict flattening, array handling, column ordering, row guard
├── exporter.py      # Styled, formula-safe .xlsx export via openpyxl
├── cli.py           # `json2excel` CLI entry point
└── gui.py           # Tkinter GUI (clipboard + file input, array mode toggle)
script.py            # Backward-compatible GUI launcher
tests/               # Unit & round-trip integration tests
```

---

## 2. Core Pipeline Contracts (`models.py`)

- **`ArrayStrategy`** (`str, Enum`): `"join"` (default) | `"explode"`
- **`NormalizeOptions`**:
  - `sep: str = "."`
  - `max_depth: int | None = None` (when exceeded, subtree is JSON-serialized via `json.dumps`)
  - `array_strategy: ArrayStrategy = ArrayStrategy.JOIN`
  - `join_delim: str = ", "`
  - `max_rows: int = 1_048_575` (Excel max 1,048,576 minus 1 header row)
- **`ParseResult`**: `records: list[dict[str, Any]]`, `warnings: list[str]`
- **`TableSheet`**: `name: str`, `columns: list[str]`, `rows: list[list[Any]]`, `warnings: list[str]`
- **`ExportResult`**: `output_path: Path`, `row_count: int`, `column_count: int`, `warnings: list[str]`

---

## 3. Parsing Rules (`parser.py`)

1. **Markdown fence stripping**: Automatically strip leading/trailing ` ```json ` / ` ``` ` fences if present.
2. **Top-level shapes**:
   - `list[dict]`: Used directly as records.
   - `dict`: Wrapped as a 1-row table (`[data]`).
   - `list[primitive]` / `list[list]`: Wrapped as `[{"value": item}, ...]`.
   - Top-level scalar: Wrapped as `[{"value": data}]`.
   - Empty input (`""`, whitespace): Raises `ValueError("Input is empty.")`.
   - Empty array `[]` or empty object `{}`: Raises `ValueError("JSON contains no records to export.")` (for `[]`) or exports 1 empty-ish row / raises clear error. Let's raise `ValueError("JSON array is empty.")` for `[]` and `ValueError("JSON object is empty.")` for `{}` so users get immediate feedback.
3. **JSONL / NDJSON fallback**: If standard `json.loads()` fails, attempt line-by-line JSON parsing. Blank lines are skipped; invalid lines are skipped with a warning (if *zero* valid lines are found, raise `ValueError`).

---

## 4. Normalization Rules (`normalizer.py`)

- **Dict flattening**: Nested dicts flatten with `sep` (default `"."`). Key collisions (e.g., an existing `"user.name"` key alongside `{"user": {"name": ...}}`) keep the explicit value or disambiguate cleanly with a warning.
- **Array strategy `"join"` (default)**:
  - Arrays of primitives → joined with `join_delim` (`", "`). Empty array `[]` → `""`.
  - Arrays of dicts or nested arrays → serialized via `json.dumps(..., ensure_ascii=False)` so no data is silently lost.
- **Array strategy `"explode"`**:
  - Expands array fields into multiple rows; empty array `[]` preserves the parent row with `None`.
  - Pre-flight row-count check ensures total rows do not exceed `max_rows` (raises `ValueError` with a clear message before materializing huge Cartesian products).
- **Column ordering**: First-seen order across all records (deterministic).
- **Datetimes**: ISO-8601 date/datetime strings are kept or parsed cleanly; if `datetime` objects have `tzinfo`, convert to naive UTC before writing to `openpyxl`.

---

## 5. Excel Export & Safety Rules (`exporter.py`)

- **Engine**: `openpyxl` (no `pandas` dependency required in `core/`).
- **Formula-injection protection**: Any `str` cell whose `lstrip(" \t\r\n")` starts with `=`, `+`, `-`, `@` is written explicitly with `cell.data_type = "s"` (preventing Excel formula execution without corrupting numeric `-42` values).
- **Excel limits**:
  - Cell text longer than `32,767` characters is truncated to `32,764` + `"..."` and a warning is recorded.
  - Sheet names are sanitized (removing `\ / ? * [ ] :`) and truncated/deduplicated within `31` characters.
- **Formatting**:
  - Bold header row with subtle fill, frozen top row (`ws.freeze_panes = "A2"`), AutoFilter enabled, and auto-fitted column widths (capped at `50` chars).
