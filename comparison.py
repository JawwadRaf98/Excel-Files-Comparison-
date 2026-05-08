"""Comparison engine — shared by Tkinter desktop app and FastAPI web app.

Supports Excel (.xlsx/.xls/.xlsm) and CSV/TSV (.csv/.tsv/.txt).
"""

from __future__ import annotations
import os
from dataclasses import dataclass
from typing import List, Optional

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

EXCEL_EXTS = {".xlsx", ".xls", ".xlsm"}
CSV_EXTS = {".csv", ".tsv", ".txt"}
SUPPORTED_EXTS = EXCEL_EXTS | CSV_EXTS
CSV_SHEET_NAME = "(default)"


def _ext(path) -> str:
    if hasattr(path, "name"):
        path = path.name
    return os.path.splitext(str(path))[1].lower()


def _read_csv(path_or_buffer, sep):
    try:
        return pd.read_csv(path_or_buffer, dtype=str, sep=sep,
                           engine="python" if sep is None else "c",
                           encoding="utf-8")
    except UnicodeDecodeError:
        if hasattr(path_or_buffer, "seek"):
            try: path_or_buffer.seek(0)
            except Exception: pass
        return pd.read_csv(path_or_buffer, dtype=str, sep=sep,
                           engine="python" if sep is None else "c",
                           encoding="latin-1")


@dataclass
class ComparisonResult:
    is_match: bool
    total_rows_a: int
    total_rows_b: int
    only_in_a: pd.DataFrame
    only_in_b: pd.DataFrame
    cell_diffs: pd.DataFrame
    common_columns: List[str]
    key_column: str
    file_a: str
    file_b: str

    @property
    def total_mismatches(self) -> int:
        return len(self.only_in_a) + len(self.only_in_b) + len(self.cell_diffs)


def load_sheet(path_or_buffer, sheet: Optional[str]) -> pd.DataFrame:
    ext = _ext(path_or_buffer)
    if ext in CSV_EXTS:
        sep = "\t" if ext == ".tsv" else None
        df = _read_csv(path_or_buffer, sep=sep)
    else:
        df = pd.read_excel(path_or_buffer, sheet_name=sheet if sheet else 0,
                           dtype=str)
    df = df.fillna("")
    for c in df.columns:
        df[c] = df[c].astype(str).str.strip()
    return df


def list_sheets(path_or_buffer) -> List[str]:
    ext = _ext(path_or_buffer)
    if ext in CSV_EXTS:
        return [CSV_SHEET_NAME]
    return pd.ExcelFile(path_or_buffer).sheet_names


ROW_NUMBER_KEY = "Row #"


def compare_dataframes(df_a, df_b, key_column=None,
                       file_a="File A", file_b="File B"):
    """Compare two dataframes.

    If `key_column` is a non-empty string, rows are matched by that column's
    value. The column must exist in both files and contain unique values.

    If `key_column` is None / "" / missing, rows are matched by their
    1-based row position. Row 1 in A is compared against row 1 in B,
    row 2 against row 2, etc. Rows that exist in only one file (because
    the files have different lengths) are reported under
    "Only in File A" / "Only in File B".
    """
    use_row_number = not key_column

    if use_row_number:
        df_a = df_a.copy()
        df_b = df_b.copy()
        df_a.insert(0, ROW_NUMBER_KEY, [str(i) for i in range(1, len(df_a) + 1)])
        df_b.insert(0, ROW_NUMBER_KEY, [str(i) for i in range(1, len(df_b) + 1)])
        effective_key = ROW_NUMBER_KEY
    else:
        effective_key = key_column
        if effective_key not in df_a.columns:
            raise ValueError(f"Key column '{effective_key}' not found in File A.")
        if effective_key not in df_b.columns:
            raise ValueError(f"Key column '{effective_key}' not found in File B.")

        dup_a = df_a[df_a.duplicated(subset=[effective_key], keep=False)]
        dup_b = df_b[df_b.duplicated(subset=[effective_key], keep=False)]
        if not dup_a.empty or not dup_b.empty:
            msg_parts = []
            if not dup_a.empty:
                sample = ", ".join(map(str, dup_a[effective_key].unique()[:5]))
                msg_parts.append(f"File A has duplicate keys (e.g. {sample})")
            if not dup_b.empty:
                sample = ", ".join(map(str, dup_b[effective_key].unique()[:5]))
                msg_parts.append(f"File B has duplicate keys (e.g. {sample})")
            raise ValueError("Duplicate values in key column.\n" + "\n".join(msg_parts))

    keys_a = set(df_a[effective_key]); keys_b = set(df_b[effective_key])
    only_in_a = df_a[df_a[effective_key].isin(keys_a - keys_b)].copy()
    only_in_b = df_b[df_b[effective_key].isin(keys_b - keys_a)].copy()

    common_columns = [c for c in df_a.columns if c in df_b.columns]
    diff_columns = [c for c in common_columns if c != effective_key]
    a_idx = df_a.set_index(effective_key); b_idx = df_b.set_index(effective_key)
    if use_row_number:
        shared_keys = sorted(keys_a & keys_b, key=lambda x: int(x))
    else:
        shared_keys = sorted(keys_a & keys_b)

    diff_rows = []
    for key in shared_keys:
        ra, rb = a_idx.loc[key], b_idx.loc[key]
        if isinstance(ra, pd.DataFrame): ra = ra.iloc[0]
        if isinstance(rb, pd.DataFrame): rb = rb.iloc[0]
        for col in diff_columns:
            va, vb = ra.get(col, ""), rb.get(col, "")
            if str(va) != str(vb):
                diff_rows.append({effective_key: key, "Column": col,
                                  "Value in File A": va, "Value in File B": vb})

    cell_diffs = pd.DataFrame(diff_rows,
        columns=[effective_key, "Column", "Value in File A", "Value in File B"])

    is_match = (len(only_in_a) == 0 and len(only_in_b) == 0
                and len(cell_diffs) == 0 and len(df_a) == len(df_b))

    reported_key = (f"{ROW_NUMBER_KEY} (auto — matched by row position)"
                    if use_row_number else effective_key)

    return ComparisonResult(is_match=is_match,
        total_rows_a=len(df_a), total_rows_b=len(df_b),
        only_in_a=only_in_a, only_in_b=only_in_b, cell_diffs=cell_diffs,
        common_columns=common_columns, key_column=reported_key,
        file_a=file_a, file_b=file_b)


def export_report(result, out_path_or_buffer):
    wb = Workbook(); ws = wb.active; ws.title = "Summary"
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", start_color="305496")
    label_font = Font(bold=True)
    ws["A1"] = "Excel/CSV Comparison Report"
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:D1"); ws["A1"].alignment = Alignment(horizontal="center")
    rows = [
        ("File A", os.path.basename(str(result.file_a))),
        ("File B", os.path.basename(str(result.file_b))),
        ("Key column", result.key_column),
        ("Rows in File A", result.total_rows_a),
        ("Rows in File B", result.total_rows_b),
        ("Rows only in File A", len(result.only_in_a)),
        ("Rows only in File B", len(result.only_in_b)),
        ("Cell-level differences", len(result.cell_diffs)),
        ("Total mismatches", result.total_mismatches),
        ("Result", "MATCH" if result.is_match else "MISMATCH"),
    ]
    for i, (label, value) in enumerate(rows, start=3):
        ws.cell(row=i, column=1, value=label).font = label_font
        ws.cell(row=i, column=2, value=value)
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 50

    def write_df(name, df):
        sh = wb.create_sheet(name)
        if df.empty:
            sh["A1"] = f"No records in '{name}'."; return
        for ci, cn in enumerate(df.columns, start=1):
            c = sh.cell(row=1, column=ci, value=str(cn))
            c.font = header_font; c.fill = header_fill
            c.alignment = Alignment(horizontal="center")
        for ri, row in enumerate(df.itertuples(index=False), start=2):
            for ci, value in enumerate(row, start=1):
                sh.cell(row=ri, column=ci, value=value)
        for ci, cn in enumerate(df.columns, start=1):
            ml = max([len(str(cn))] + [len(str(v)) for v in df.iloc[:, ci-1].tolist()])
            sh.column_dimensions[get_column_letter(ci)].width = min(max(12, ml+2), 50)
        sh.freeze_panes = "A2"

    write_df("Cell Differences", result.cell_diffs)
    write_df("Only in File A", result.only_in_a)
    write_df("Only in File B", result.only_in_b)
    wb.save(out_path_or_buffer)
