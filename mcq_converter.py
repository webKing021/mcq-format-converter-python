"""MCQ Format Converter GUI.

This module provides a Tkinter-based desktop application that converts
multiple-choice questions stored in a text file into an Excel workbook.
"""

from __future__ import annotations

import os
import re
import tkinter as tk
from dataclasses import dataclass
from tkinter import filedialog, messagebox, ttk
from typing import Dict, List

import openpyxl
from openpyxl.styles import Alignment, Font


@dataclass
class MCQ:
    """Container for a single multiple-choice question."""

    prompt: str
    options: Dict[str, str]


class MCQConverterApp:
    """Tkinter GUI application to convert MCQ text files into Excel workbooks."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("MCQ Format Converter")
        self.root.geometry("720x520")
        self.root.minsize(640, 480)

        # GUI state
        self.input_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.status_message = tk.StringVar(value="Select an MCQ text file to begin.")
        self.is_converting = False

        self.progress_bar: ttk.Progressbar | None = None
        self.convert_button: ttk.Button | None = None
        self.status_label: tk.Label | None = None

        self._create_gui()

    # ------------------------------------------------------------------
    # GUI construction helpers
    # ------------------------------------------------------------------
    def _create_gui(self) -> None:
        """Create and lay out widgets."""

        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        container = ttk.Frame(self.root, padding="20 20 20 20")
        container.grid(row=0, column=0, sticky="nsew")
        container.columnconfigure(1, weight=1)

        # Input file selection
        ttk.Label(container, text="Input MCQ text file (.txt):").grid(
            row=0, column=0, sticky="w", pady=(0, 8)
        )
        input_entry = ttk.Entry(container, textvariable=self.input_path, width=60)
        input_entry.grid(row=0, column=1, sticky="ew", padx=(0, 10), pady=(0, 8))
        ttk.Button(container, text="Browse...", command=self._browse_input_file).grid(
            row=0, column=2, sticky="ew", pady=(0, 8)
        )

        # Output file selection
        ttk.Label(container, text="Output Excel file (.xlsx):").grid(
            row=1, column=0, sticky="w", pady=(0, 8)
        )
        output_entry = ttk.Entry(container, textvariable=self.output_path, width=60)
        output_entry.grid(row=1, column=1, sticky="ew", padx=(0, 10), pady=(0, 8))
        ttk.Button(container, text="Save as...", command=self._choose_output_file).grid(
            row=1, column=2, sticky="ew", pady=(0, 8)
        )

        # Conversion controls
        self.convert_button = ttk.Button(
            container, text="Convert to Excel", command=self._start_conversion
        )
        self.convert_button.grid(row=2, column=0, columnspan=3, pady=(10, 20), sticky="ew")

        ttk.Separator(container, orient="horizontal").grid(
            row=3, column=0, columnspan=3, sticky="ew", pady=(0, 20)
        )

        # Progress bar
        self.progress_bar = ttk.Progressbar(
            container, orient="horizontal", mode="determinate"
        )
        self.progress_bar.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(0, 8))
        self.progress_bar["value"] = 0
        self.progress_bar["maximum"] = 100

        # Status label (tk.Label to allow easy color updates)
        self.status_label = tk.Label(
            container,
            textvariable=self.status_message,
            anchor="w",
            justify="left",
            wraplength=560,
            fg="#1565c0",
        )
        self.status_label.grid(row=5, column=0, columnspan=3, sticky="ew")

        # Helpful hint for users
        hint_text = (
            "Hint: The converter expects questions numbered like 'Q1.' followed by "
            "options labelled 'A.' through 'D.' on the same or subsequent lines."
        )
        ttk.Label(container, text=hint_text, wraplength=560, foreground="#616161").grid(
            row=6, column=0, columnspan=3, sticky="ew", pady=(20, 0)
        )

        # Footer with developer credit
        footer_text = "This software is Designed and Developed by Krutarth Raychura"
        ttk.Label(container, text=footer_text, foreground="#9e9e9e", font=("Arial", 8)).grid(
            row=7, column=0, columnspan=3, sticky="ew", pady=(15, 0)
        )

    # ------------------------------------------------------------------
    # File dialogs
    # ------------------------------------------------------------------
    def _browse_input_file(self) -> None:
        """Allow the user to select the MCQ text file."""

        path = filedialog.askopenfilename(
            title="Select MCQ text file",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
        )
        if path:
            self.input_path.set(path)
            self._update_status("Input file selected. Ready to convert.", level="info")

    def _choose_output_file(self) -> None:
        """Allow the user to choose where to save the Excel workbook."""

        initial = self._suggest_output_path()
        path = filedialog.asksaveasfilename(
            title="Save Excel file",
            initialfile=initial,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            confirmoverwrite=True,
        )
        if path:
            if not path.lower().endswith(".xlsx"):
                path = f"{path}.xlsx"
            self.output_path.set(path)
            self._update_status("Output file location selected.", level="info")

    def _suggest_output_path(self) -> str:
        """Suggest a default output file name based on the input path."""

        input_path = self.input_path.get().strip()
        if input_path:
            base = os.path.splitext(os.path.basename(input_path))[0]
            return f"{base}_converted.xlsx"
        return "mcq_output.xlsx"

    # ------------------------------------------------------------------
    # Conversion workflow
    # ------------------------------------------------------------------
    def _start_conversion(self) -> None:
        """Validate inputs and start the conversion process."""

        if self.is_converting:
            return

        input_path = self.input_path.get().strip()
        output_path = self.output_path.get().strip()

        if not input_path:
            self._update_status("Please select an MCQ text file first.", level="error")
            messagebox.showwarning("Missing input", "Select the MCQ text file to convert.")
            return

        if not os.path.exists(input_path):
            self._update_status("The selected input file does not exist.", level="error")
            messagebox.showerror("File not found", "The input file could not be located.")
            return

        if not output_path:
            # Prompt the user if they skipped choosing an output file
            self._choose_output_file()
            output_path = self.output_path.get().strip()
            if not output_path:
                self._update_status("Conversion cancelled. No output path selected.", level="warning")
                return

        if not output_path.lower().endswith(".xlsx"):
            output_path = f"{output_path}.xlsx"
            self.output_path.set(output_path)

        self.is_converting = True
        self._set_controls_state("disabled")
        self._update_status("Parsing MCQ file...", level="info")

        # Run conversion after updating UI to keep the interface responsive
        self.root.after(50, lambda: self._convert(input_path, output_path))

    def _convert(self, input_path: str, output_path: str) -> None:
        """Perform the conversion and handle feedback to the user."""

        try:
            questions = self._parse_mcq_file(input_path)
            if not questions:
                raise ValueError("No questions were found in the selected file.")

            self._write_to_excel(questions, output_path)
            success_message = (
                f"Successfully converted {len(questions)} questions to Excel."
            )
            self._update_status(success_message, level="success")
            messagebox.showinfo("Conversion complete", success_message)
        except Exception as exc:  # Broad catch to report any user-facing issues
            self._update_status(str(exc), level="error")
            messagebox.showerror("Conversion failed", str(exc))
        finally:
            self.is_converting = False
            self._set_controls_state("normal")

    def _set_controls_state(self, state: str) -> None:
        """Enable or disable the primary interactive widgets."""

        if self.convert_button is not None:
            self.convert_button.config(state=state)
        for child in self.root.winfo_children():
            for grandchild in child.winfo_children():
                if isinstance(grandchild, ttk.Button) and grandchild is not self.convert_button:
                    grandchild.config(state=state)

    # ------------------------------------------------------------------
    # Parsing utilities
    # ------------------------------------------------------------------
    def _parse_mcq_file(self, path: str) -> List[MCQ]:
        """Parse the MCQ text file into `MCQ` objects."""

        try:
            with open(path, "r", encoding="utf-8") as file:
                raw_text = file.read()
        except OSError as exc:
            raise RuntimeError(f"Unable to read the file: {exc}") from exc

        if not raw_text.strip():
            raise ValueError("The input file is empty.")

        # Normalize line endings and capture question blocks up to the next numbered question
        normalized = raw_text.replace("\r\n", "\n").replace("\r", "\n")
        pattern = re.compile(r"(Q\d+\..*?)(?=\nQ\d+\.|\Z)", re.S)
        blocks = [match.strip() for match in pattern.findall(normalized)]

        if not blocks:
            raise ValueError(
                "Could not detect any questions. Ensure they are numbered like 'Q1.'"
            )

        questions: List[MCQ] = []
        for block in blocks:
            question = self._parse_block(block)
            questions.append(question)

        return questions

    def _parse_block(self, block: str) -> MCQ:
        """Extract the question prompt and its options from a text block."""

        # Replace multiple whitespace with single spaces for reliable parsing
        clean_block = re.sub(r"\s+", " ", block).strip()

        option_start = re.search(r"\bA\.\s", clean_block)
        if not option_start:
            raise ValueError(
                "A question is missing option labels A-D. Please review the source text."
            )

        prompt = clean_block[: option_start.start()].strip()
        options_segment = clean_block[option_start.start() :].strip()

        option_pattern = re.compile(r"([ABCD])\.\s*(.*?)(?=(?:[ABCD]\.\s)|$)")
        options: Dict[str, str] = {}
        for match in option_pattern.finditer(options_segment):
            label, text = match.groups()
            options[label] = text.strip()

        missing = {label for label in "ABCD" if label not in options}
        if missing:
            missing_labels = ", ".join(sorted(missing))
            raise ValueError(
                f"Question '{prompt}' is missing option(s): {missing_labels}."
            )

        # Reconstruct each option with its label preserved
        formatted_options = {label: options[label] for label in "ABCD"}
        return MCQ(prompt=prompt, options=formatted_options)

    # ------------------------------------------------------------------
    # Excel writer
    # ------------------------------------------------------------------
    def _write_to_excel(self, questions: List[MCQ], output_path: str) -> None:
        """Write the parsed questions into an Excel workbook."""

        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "MCQs"

        # Styling for question row and options
        question_font = Font(bold=True, size=12)
        option_font = Font(size=11)
        alignment = Alignment(wrapText=True, vertical="top")

        # Widen the first column to accommodate longer text
        sheet.column_dimensions["A"].width = 100

        if self.progress_bar is not None:
            self.progress_bar["value"] = 0
            self.progress_bar["maximum"] = len(questions)

        current_row = 1
        for index, mcq in enumerate(questions, start=1):
            sheet.cell(row=current_row, column=1, value=mcq.prompt).font = question_font
            sheet.cell(row=current_row, column=1).alignment = alignment
            current_row += 1

            for label in "ABCD":
                option_text = f"{label}. {mcq.options[label]}"
                sheet.cell(row=current_row, column=1, value=option_text).font = option_font
                sheet.cell(row=current_row, column=1).alignment = alignment
                current_row += 1

            if self.progress_bar is not None:
                self.progress_bar["value"] = index
                self.root.update_idletasks()

            # Insert a blank spacer row between consecutive questions
            if index < len(questions):
                sheet.cell(row=current_row, column=1, value="")
                current_row += 1

        # Add some spacing after the last entry for readability
        sheet.cell(row=current_row, column=1, value="")

        try:
            workbook.save(output_path)
        except OSError as exc:
            raise RuntimeError(f"Unable to save the Excel file: {exc}") from exc

    # ------------------------------------------------------------------
    # Status helpers
    # ------------------------------------------------------------------
    def _update_status(self, message: str, *, level: str = "info") -> None:
        """Update the status label with a message and color coding."""

        color_map = {
            "info": "#1565c0",
            "success": "#2e7d32",
            "error": "#c62828",
            "warning": "#ed6c02",
        }
        self.status_message.set(message)
        if self.status_label is not None:
            self.status_label.config(fg=color_map.get(level, "#1565c0"))


def main() -> None:
    """Entrypoint for the MCQ converter application."""

    root = tk.Tk()
    app = MCQConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
