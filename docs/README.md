# JSON to Excel Converter — Documentation

## Overview

A lightweight Python desktop utility that converts JSON data from the system clipboard into an Excel (`.xlsx`) spreadsheet.

## Current Project Structure

- `script.py` — Main Tkinter GUI application (`convert_json_to_excel()`).
- `dummy.json` — Sample JSON dataset (array of 5 objects with strings, numbers, booleans, `null`, dates, arrays, and nested objects).
- `test.xlsx` — Sample generated Excel output.
- `docs/` — Project documentation and future scope planning.

## How It Works Today

1. Launches a Tkinter window (`JSON to Excel Converter`) with a single **Convert** button.
2. Reads text from the clipboard via `pyperclip.paste()`.
3. Parses the JSON string into a `pandas.DataFrame` using `pd.read_json()`.
4. Opens a save-file dialog (`filedialog.asksaveasfilename`) defaulting to `.xlsx`.
5. Writes the DataFrame to Excel with `df.to_excel(file_path, index=False)`.

## Dependencies

- `tkinter` (Python standard library)
- `pandas`
- `openpyxl` (Excel writer backend used by `pandas`)
- `pyperclip`

## Current Limitations

- **Clipboard-only input**: Cannot load `.json` / `.jsonl` files, URLs, or pasted text in an editor.
- **Nested structures**: Arrays and nested objects (e.g. `field6` and `field9` in `dummy.json`) are written as raw stringified Python lists/dicts instead of flattened columns or separate sheets.
- **No preview or customization**: No way to inspect data, select/rename columns, or choose export options before saving.
- **Unstyled Excel output**: Default `pandas` export without auto-fitted column widths, frozen headers, or table formatting.
- **No project packaging**: Missing `requirements.txt` / `pyproject.toml` and automated tests.
