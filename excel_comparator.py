"""
Excel Report Comparator
-----------------------
A simple Tkinter desktop app that compares two Excel reports and reports
record-level mismatches. If both reports match perfectly, a confirmation
popup is shown. Otherwise, mismatches are listed in a table inside the
window and can be exported to an Excel report.

Run:
    python excel_comparator.py

Requires:
    pandas, openpyxl   (see requirements.txt)
"""

from __future__ import annotations

import os
import sys
import traceback
from typing import Optional

import pandas as pd

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from comparison import (
    ComparisonResult,
    compare_dataframes,
    export_report,
    list_sheets,
    load_sheet,
)


# --------------------------------------------------------------------------- #
# Tkinter UI
# --------------------------------------------------------------------------- #

class ExcelComparatorApp(tk.Tk):
    PAD = 8

    def __init__(self) -> None:
        super().__init__()
        self.title("Excel / CSV Report Comparator")
        self.geometry("1000x650")
        self.minsize(820, 520)

        self.file_a_var = tk.StringVar()
        self.file_b_var = tk.StringVar()
        self.sheet_a_var = tk.StringVar()
        self.sheet_b_var = tk.StringVar()
        self.key_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Ready.")

        self.df_a: Optional[pd.DataFrame] = None
        self.df_b: Optional[pd.DataFrame] = None
        self.last_result: Optional[ComparisonResult] = None

        self._build_ui()

    # ------------------------------------------------------------------ UI --
    def _build_ui(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        header = ttk.Frame(self, padding=(self.PAD, self.PAD, self.PAD, 0))
        header.pack(fill="x")
        ttk.Label(
            header,
            text="Excel / CSV Report Comparator",
            font=("Segoe UI", 16, "bold"),
        ).pack(side="left")

        ttk.Separator(self, orient="horizontal").pack(fill="x", pady=4)

        # ---- File pickers ------------------------------------------------
        picker = ttk.LabelFrame(self, text="Select Excel files", padding=self.PAD)
        picker.pack(fill="x", padx=self.PAD, pady=(0, self.PAD))

        self._build_file_row(picker, "File A:", self.file_a_var, self.sheet_a_var,
                             0, lambda: self._on_browse("A"))
        self._build_file_row(picker, "File B:", self.file_b_var, self.sheet_b_var,
                             1, lambda: self._on_browse("B"))
        picker.columnconfigure(1, weight=1)

        # ---- Options + actions ------------------------------------------
        opts = ttk.LabelFrame(self, text="Comparison options", padding=self.PAD)
        opts.pack(fill="x", padx=self.PAD, pady=(0, self.PAD))

        ttk.Label(opts, text="Key column:").grid(row=0, column=0, sticky="w",
                                                 padx=(0, 6))
        self.key_combo = ttk.Combobox(opts, textvariable=self.key_var,
                                      state="readonly", width=40)
        self.key_combo.grid(row=0, column=1, sticky="w", padx=(0, 12))

        ttk.Button(opts, text="Compare", command=self._on_compare).grid(
            row=0, column=2, padx=4
        )
        ttk.Button(opts, text="Export Mismatches…",
                   command=self._on_export).grid(row=0, column=3, padx=4)
        ttk.Button(opts, text="Clear", command=self._on_clear).grid(
            row=0, column=4, padx=4
        )
        opts.columnconfigure(1, weight=1)

        # ---- Results pane -----------------------------------------------
        results_frame = ttk.LabelFrame(self, text="Results", padding=self.PAD)
        results_frame.pack(fill="both", expand=True, padx=self.PAD,
                           pady=(0, self.PAD))

        self.summary_var = tk.StringVar(value="Run a comparison to see results.")
        ttk.Label(results_frame, textvariable=self.summary_var,
                  font=("Segoe UI", 10, "bold")).pack(anchor="w",
                                                      pady=(0, 6))

        self.notebook = ttk.Notebook(results_frame)
        self.notebook.pack(fill="both", expand=True)

        self.tree_diffs = self._build_tree(self.notebook, "Cell Differences")
        self.tree_only_a = self._build_tree(self.notebook, "Only in File A")
        self.tree_only_b = self._build_tree(self.notebook, "Only in File B")

        # ---- Status bar -------------------------------------------------
        status = ttk.Frame(self, padding=(self.PAD, 2))
        status.pack(fill="x", side="bottom")
        ttk.Label(status, textvariable=self.status_var,
                  foreground="#444").pack(side="left")

    def _build_file_row(self, parent, label, path_var, sheet_var, row, browse_cmd):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w",
                                           padx=(0, 6), pady=4)
        entry = ttk.Entry(parent, textvariable=path_var)
        entry.grid(row=row, column=1, sticky="ew", padx=(0, 6), pady=4)
        ttk.Button(parent, text="Browse…", command=browse_cmd).grid(
            row=row, column=2, padx=(0, 12), pady=4
        )
        ttk.Label(parent, text="Sheet:").grid(row=row, column=3, sticky="e",
                                              pady=4)
        combo = ttk.Combobox(parent, textvariable=sheet_var, state="readonly",
                             width=22)
        combo.grid(row=row, column=4, sticky="w", pady=4)
        combo.bind("<<ComboboxSelected>>",
                   lambda e, side="A" if row == 0 else "B": self._on_sheet_change(side))
        if row == 0:
            self.combo_sheet_a = combo
        else:
            self.combo_sheet_b = combo

    def _build_tree(self, notebook: ttk.Notebook, title: str) -> ttk.Treeview:
        frame = ttk.Frame(notebook)
        notebook.add(frame, text=title)

        tree = ttk.Treeview(frame, show="headings")
        vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        return tree

    # --------------------------------------------------------------- Events -
    def _on_browse(self, side: str) -> None:
        path = filedialog.askopenfilename(
            title=f"Select report file {side}",
            filetypes=[
                ("Supported files",
                 "*.xlsx *.xls *.xlsm *.csv *.tsv *.txt"),
                ("Excel files", "*.xlsx *.xls *.xlsm"),
                ("CSV / TSV", "*.csv *.tsv *.txt"),
                ("All files", "*.*"),
            ],
        )
        if not path:
            return
        try:
            sheets = list_sheets(path)
        except Exception as exc:
            messagebox.showerror("Could not read file", str(exc))
            return

        if side == "A":
            self.file_a_var.set(path)
            self.combo_sheet_a["values"] = sheets
            self.sheet_a_var.set(sheets[0])
            self._load_side("A")
        else:
            self.file_b_var.set(path)
            self.combo_sheet_b["values"] = sheets
            self.sheet_b_var.set(sheets[0])
            self._load_side("B")

    def _on_sheet_change(self, side: str) -> None:
        self._load_side(side)

    def _load_side(self, side: str) -> None:
        path = self.file_a_var.get() if side == "A" else self.file_b_var.get()
        sheet = self.sheet_a_var.get() if side == "A" else self.sheet_b_var.get()
        if not path or not sheet:
            return
        try:
            df = load_sheet(path, sheet)
        except Exception as exc:
            messagebox.showerror("Could not read sheet", str(exc))
            return
        if side == "A":
            self.df_a = df
        else:
            self.df_b = df
        self._refresh_key_column_options()
        self.status_var.set(
            f"Loaded {os.path.basename(path)} → '{sheet}' "
            f"({len(df)} rows, {len(df.columns)} columns)."
        )

    # Sentinel label shown in the dropdown to mean "no key column".
    NO_KEY_LABEL = "(none — match by row number)"

    def _refresh_key_column_options(self) -> None:
        if self.df_a is None or self.df_b is None:
            self.key_combo["values"] = [self.NO_KEY_LABEL]
            self.key_var.set(self.NO_KEY_LABEL)
            return
        common = [c for c in self.df_a.columns if c in self.df_b.columns]
        values = [self.NO_KEY_LABEL] + common
        self.key_combo["values"] = values
        if self.key_var.get() not in values:
            # Default to "match by row number" — user can pick a real key if
            # they want value-based matching.
            self.key_var.set(self.NO_KEY_LABEL)

    def _on_compare(self) -> None:
        if self.df_a is None or self.df_b is None:
            messagebox.showwarning(
                "Missing files",
                "Please pick both files before comparing.",
            )
            return
        key_choice = self.key_var.get()
        # Empty / sentinel → fall back to row-number matching.
        key = None if (not key_choice or key_choice == self.NO_KEY_LABEL) else key_choice
        try:
            result = compare_dataframes(
                self.df_a, self.df_b, key,
                self.file_a_var.get(), self.file_b_var.get(),
            )
        except ValueError as exc:
            messagebox.showerror("Cannot compare", str(exc))
            return
        except Exception:
            messagebox.showerror("Unexpected error", traceback.format_exc())
            return

        self.last_result = result
        self._render_result(result)

        if result.is_match:
            messagebox.showinfo(
                "All records match",
                f"Both reports contain identical records.\n\n"
                f"Rows compared: {result.total_rows_a}\n"
                f"Key column: {result.key_column}",
            )

    def _on_export(self) -> None:
        if self.last_result is None:
            messagebox.showwarning("Nothing to export",
                                   "Run a comparison first.")
            return
        if self.last_result.is_match:
            messagebox.showinfo(
                "Nothing to export",
                "All records matched – there are no mismatches to export.",
            )
            return
        path = filedialog.asksaveasfilename(
            title="Save mismatch report",
            defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
            initialfile="comparison_report.xlsx",
        )
        if not path:
            return
        try:
            export_report(self.last_result, path)
        except Exception:
            messagebox.showerror("Export failed", traceback.format_exc())
            return
        self.status_var.set(f"Report saved → {path}")
        if messagebox.askyesno("Report saved",
                               f"Report saved to:\n{path}\n\nOpen it now?"):
            self._open_path(path)

    def _on_clear(self) -> None:
        self.file_a_var.set("")
        self.file_b_var.set("")
        self.sheet_a_var.set("")
        self.sheet_b_var.set("")
        self.key_var.set("")
        self.df_a = self.df_b = None
        self.last_result = None
        self.combo_sheet_a["values"] = []
        self.combo_sheet_b["values"] = []
        self.key_combo["values"] = []
        self.summary_var.set("Run a comparison to see results.")
        for tree in (self.tree_diffs, self.tree_only_a, self.tree_only_b):
            self._fill_tree(tree, pd.DataFrame())
        self.status_var.set("Cleared.")

    # ----------------------------------------------------------- Rendering -
    def _render_result(self, result: ComparisonResult) -> None:
        self.summary_var.set(
            "MATCH ✓ All records identical."
            if result.is_match else
            (f"MISMATCH ✗  "
             f"Cell diffs: {len(result.cell_diffs)}  •  "
             f"Only in A: {len(result.only_in_a)}  •  "
             f"Only in B: {len(result.only_in_b)}  •  "
             f"Rows: A={result.total_rows_a}, B={result.total_rows_b}")
        )
        self._fill_tree(self.tree_diffs, result.cell_diffs)
        self._fill_tree(self.tree_only_a, result.only_in_a)
        self._fill_tree(self.tree_only_b, result.only_in_b)
        self.status_var.set(
            f"Comparison complete – {result.total_mismatches} mismatch(es)."
        )

    def _fill_tree(self, tree: ttk.Treeview, df: pd.DataFrame) -> None:
        # Reset
        for item in tree.get_children():
            tree.delete(item)
        tree["columns"] = list(df.columns)
        for col in df.columns:
            tree.heading(col, text=str(col))
            tree.column(col, width=140, anchor="w", stretch=True)
        # Cap at 1000 rows for UI performance; full data is in export
        max_rows = 1000
        for _, row in df.head(max_rows).iterrows():
            tree.insert("", "end",
                        values=[str(v) if v != "" else "" for v in row])
        if len(df) > max_rows:
            tree.insert("", "end",
                        values=[f"… {len(df) - max_rows} more rows. "
                                "Export to Excel to see all."]
                        + [""] * (len(df.columns) - 1))

    @staticmethod
    def _open_path(path: str) -> None:
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                os.system(f'open "{path}"')
            else:
                os.system(f'xdg-open "{path}"')
        except Exception:
            pass


def main() -> None:
    app = ExcelComparatorApp()
    app.mainloop()


if __name__ == "__main__":
    main()
