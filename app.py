"""
FastAPI web app for the Excel Report Comparator.

Run:
    uvicorn app:app --reload --host 127.0.0.1 --port 8000

Then open http://127.0.0.1:8000/ in your browser.
"""

from __future__ import annotations

import io
import os
import shutil
import tempfile
import uuid
from typing import Dict, Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, StreamingResponse

from comparison import (
    SUPPORTED_EXTS,
    compare_dataframes,
    export_report,
    list_sheets,
    load_sheet,
)


# --------------------------------------------------------------------------- #
# App setup
# --------------------------------------------------------------------------- #

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(BASE_DIR, "templates")
INDEX_HTML_PATH = os.path.join(TEMPLATES_DIR, "index.html")
UPLOAD_DIR = os.path.join(tempfile.gettempdir(), "excel_comparator_uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)

app = FastAPI(title="Excel Report Comparator", version="1.0.0")

# In-memory map: token -> {"path": str, "filename": str}
UPLOADS: Dict[str, Dict[str, str]] = {}

ALLOWED_EXTENSIONS = SUPPORTED_EXTS  # .xlsx, .xls, .xlsm, .csv, .tsv, .txt
MAX_PREVIEW_ROWS = 1000


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #

def _resolve_upload(token: str) -> Dict[str, str]:
    info = UPLOADS.get(token)
    if not info or not os.path.exists(info["path"]):
        raise HTTPException(
            status_code=404,
            detail=f"Uploaded file with token '{token}' was not found. "
                   "Please re-upload the file.",
        )
    return info


def _df_to_records(df, max_rows: int = MAX_PREVIEW_ROWS):
    """Serialize a DataFrame for JSON; cap rows to keep payload sane."""
    truncated = len(df) > max_rows
    head = df.head(max_rows)
    return {
        "columns": list(map(str, head.columns)),
        "rows": [list(map(_jsonable, row)) for row in head.itertuples(index=False)],
        "total": int(len(df)),
        "truncated": truncated,
    }


def _jsonable(value):
    if value is None:
        return ""
    return str(value)


# --------------------------------------------------------------------------- #
# Routes
# --------------------------------------------------------------------------- #

@app.get("/", response_class=HTMLResponse)
async def index():
    with open(INDEX_HTML_PATH, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read())


@app.post("/api/upload")
async def upload(file: UploadFile = File(...)):
    """Save uploaded Excel file, return a token + sheet names."""
    ext = os.path.splitext(file.filename or "")[1].lower()
    if ext not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file type '{ext}'. "
                   f"Please upload one of: {', '.join(sorted(ALLOWED_EXTENSIONS))}",
        )

    token = uuid.uuid4().hex
    save_path = os.path.join(UPLOAD_DIR, f"{token}{ext}")
    with open(save_path, "wb") as f:
        shutil.copyfileobj(file.file, f)

    try:
        sheets = list_sheets(save_path)
    except Exception as exc:
        os.remove(save_path)
        raise HTTPException(status_code=400,
                            detail=f"Could not read Excel file: {exc}")

    UPLOADS[token] = {"path": save_path, "filename": file.filename or "uploaded.xlsx"}

    return {
        "token": token,
        "filename": file.filename,
        "sheets": sheets,
    }


@app.post("/api/columns")
async def columns(token: str = Form(...), sheet: str = Form(...)):
    """Return the column list for an uploaded file's sheet."""
    info = _resolve_upload(token)
    try:
        df = load_sheet(info["path"], sheet)
    except Exception as exc:
        raise HTTPException(status_code=400,
                            detail=f"Could not read sheet '{sheet}': {exc}")
    return {"columns": list(map(str, df.columns)), "rows": int(len(df))}


@app.post("/api/compare")
async def compare(
    token_a: str = Form(...),
    token_b: str = Form(...),
    sheet_a: str = Form(...),
    sheet_b: str = Form(...),
    key_column: str = Form(""),
):
    """Run the comparison and return JSON results.

    `key_column` is optional. When empty, rows are matched by their
    1-based row position instead of by a value in a chosen column.
    """
    info_a = _resolve_upload(token_a)
    info_b = _resolve_upload(token_b)

    try:
        df_a = load_sheet(info_a["path"], sheet_a)
        df_b = load_sheet(info_b["path"], sheet_b)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Read error: {exc}")

    try:
        result = compare_dataframes(
            df_a, df_b, key_column or None,
            file_a=info_a["filename"], file_b=info_b["filename"],
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    return {
        "is_match": result.is_match,
        "summary": {
            "file_a": info_a["filename"],
            "file_b": info_b["filename"],
            "key_column": result.key_column,
            "rows_a": result.total_rows_a,
            "rows_b": result.total_rows_b,
            "only_in_a": int(len(result.only_in_a)),
            "only_in_b": int(len(result.only_in_b)),
            "cell_diffs": int(len(result.cell_diffs)),
            "total_mismatches": result.total_mismatches,
        },
        "cell_diffs": _df_to_records(result.cell_diffs),
        "only_in_a": _df_to_records(result.only_in_a),
        "only_in_b": _df_to_records(result.only_in_b),
    }


@app.post("/api/export")
async def export(
    token_a: str = Form(...),
    token_b: str = Form(...),
    sheet_a: str = Form(...),
    sheet_b: str = Form(...),
    key_column: str = Form(""),
):
    """Run the comparison and stream back an Excel mismatch report.

    `key_column` is optional — when empty, rows are matched by 1-based row
    position.
    """
    info_a = _resolve_upload(token_a)
    info_b = _resolve_upload(token_b)

    df_a = load_sheet(info_a["path"], sheet_a)
    df_b = load_sheet(info_b["path"], sheet_b)
    try:
        result = compare_dataframes(
            df_a, df_b, key_column or None,
            file_a=info_a["filename"], file_b=info_b["filename"],
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    buf = io.BytesIO()
    export_report(result, buf)
    buf.seek(0)

    filename = "comparison_report.xlsx"
    return StreamingResponse(
        buf,
        media_type=("application/"
                    "vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.post("/api/cleanup")
async def cleanup(token: Optional[str] = Form(None)):
    """Remove a temp uploaded file (called when the user resets/clears)."""
    if token and token in UPLOADS:
        try:
            os.remove(UPLOADS[token]["path"])
        except FileNotFoundError:
            pass
        UPLOADS.pop(token, None)
    return {"ok": True}


@app.get("/api/health")
async def health():
    return {"status": "ok", "uploads": len(UPLOADS)}
