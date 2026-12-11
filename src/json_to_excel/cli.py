"""Command-line interface for json_to_excel (`json2excel`)."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

import pyperclip

from json_to_excel import (
    ArrayStrategy,
    ExportOptions,
    NormalizeOptions,
    convert_json_text,
)


def build_parser() -> argparse.ArgumentParser:
    """Create the argument parser for the json2excel CLI."""
    parser = argparse.ArgumentParser(
        prog="json2excel",
        description="Convert JSON or JSONL from a file, stdin, or clipboard into a styled .xlsx.",
    )
    parser.add_argument(
        "input_file",
        nargs="?",
        type=Path,
        help="Path to input .json or .jsonl file (omit when using --clipboard or stdin).",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        required=True,
        help="Destination .xlsx file path.",
    )
    parser.add_argument(
        "-c",
        "--clipboard",
        action="store_true",
        help="Read JSON input from the system clipboard.",
    )
    parser.add_argument(
        "--array-mode",
        choices=[s.value for s in ArrayStrategy],
        default=ArrayStrategy.JOIN.value,
        help="How to handle arrays: 'join' (comma-separated) or 'explode' (row per item).",
    )
    parser.add_argument(
        "--sep",
        default=".",
        help="Separator for flattened nested dictionary keys (default: '.').",
    )
    parser.add_argument(
        "--sheet-name",
        default="Data",
        help="Worksheet name (default: 'Data').",
    )
    return parser


def _read_input_text(args: argparse.Namespace) -> str:
    """Load raw JSON text from clipboard, file, or stdin."""
    if args.clipboard:
        return str(pyperclip.paste())
    if args.input_file is not None:
        if not args.input_file.is_file():
            raise FileNotFoundError(f"Input file not found: {args.input_file}")
        return str(args.input_file.read_text(encoding="utf-8"))
    if not sys.stdin.isatty():
        return sys.stdin.read()
    raise ValueError("No input provided. Pass an input_file, --clipboard, or pipe via stdin.")


def main(argv: list[str] | None = None) -> int:
    """CLI entry point returning process exit code."""
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        raw_text = _read_input_text(args)
        norm_opts = NormalizeOptions(
            sep=args.sep,
            array_strategy=ArrayStrategy(args.array_mode),
        )
        export_opts = ExportOptions(sheet_name=args.sheet_name)
        result = convert_json_text(
            raw_text,
            output_path=args.output,
            normalize_options=norm_opts,
            export_options=export_opts,
        )
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    for warning in result.warnings:
        print(f"Warning: {warning}", file=sys.stderr)

    print(
        f"Saved {result.row_count} row(s) x {result.column_count} column(s) to {result.output_path}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
