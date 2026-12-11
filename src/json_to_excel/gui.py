"""Tkinter desktop GUI for converting clipboard or file JSON into Excel."""

from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

import pyperclip

from json_to_excel import ArrayStrategy, NormalizeOptions, convert_json_text


class JsonToExcelApp:
    """Minimal Tkinter application wrapping the json_to_excel core pipeline."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("JSON to Excel Converter")
        self.array_mode = tk.StringVar(value=ArrayStrategy.JOIN.value)
        self._build_ui()

    def _build_ui(self) -> None:
        frame = tk.Frame(self.root, padx=16, pady=14)
        frame.pack(fill="both", expand=True)

        tk.Label(
            frame,
            text=("Convert JSON from clipboard or a .json/.jsonl file into a formatted .xlsx."),
            wraplength=380,
            justify="left",
        ).pack(anchor="w", pady=(0, 10))

        mode_frame = tk.LabelFrame(frame, text="Array Handling", padx=8, pady=6)
        mode_frame.pack(fill="x", pady=(0, 12))

        tk.Radiobutton(
            mode_frame,
            text="Join items into one cell (recommended)",
            variable=self.array_mode,
            value=ArrayStrategy.JOIN.value,
        ).pack(anchor="w")
        tk.Radiobutton(
            mode_frame,
            text="Explode items into separate rows",
            variable=self.array_mode,
            value=ArrayStrategy.EXPLODE.value,
        ).pack(anchor="w")

        btn_frame = tk.Frame(frame)
        btn_frame.pack(fill="x")

        tk.Button(
            btn_frame,
            text="Convert Clipboard",
            command=self.convert_from_clipboard,
            width=18,
        ).pack(side="left", padx=(0, 8))
        tk.Button(
            btn_frame,
            text="Open JSON File...",
            command=self.convert_from_file,
            width=18,
        ).pack(side="left")

    def _run_conversion(self, raw_text: str) -> None:
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if not save_path:
            return

        options = NormalizeOptions(array_strategy=ArrayStrategy(self.array_mode.get()))
        result = convert_json_text(raw_text, output_path=save_path, normalize_options=options)

        summary = (
            f"Saved {result.row_count} row(s) and {result.column_count} column(s) to:\n"
            f"{result.output_path}"
        )
        if result.warnings:
            summary += "\n\nWarnings:\n- " + "\n- ".join(result.warnings[:5])
        messagebox.showinfo("Success", summary)

    def convert_from_clipboard(self) -> None:
        """Read JSON from the system clipboard and save as Excel."""
        try:
            raw_text = pyperclip.paste()
        except pyperclip.PyperclipException:
            messagebox.showerror("Error", "Failed to access clipboard.")
            return

        try:
            self._run_conversion(raw_text)
        except Exception as exc:
            messagebox.showerror("Error", str(exc))

    def convert_from_file(self) -> None:
        """Prompt for a JSON/JSONL file and save as Excel."""
        input_path = filedialog.askopenfilename(
            filetypes=[("JSON files", "*.json *.jsonl *.ndjson"), ("All files", "*.*")]
        )
        if not input_path:
            return

        try:
            raw_text = Path(input_path).read_text(encoding="utf-8")
            self._run_conversion(raw_text)
        except Exception as exc:
            messagebox.showerror("Error", str(exc))


def main() -> None:
    """Launch the Tkinter GUI."""
    root = tk.Tk()
    JsonToExcelApp(root)
    root.mainloop()
