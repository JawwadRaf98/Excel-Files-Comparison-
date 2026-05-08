"""
FastAPI web app for the Excel Report Comparator.

Local development:
    uvicorn app:app --reload --host 127.0.0.1 --port 8000

Production (Render etc.):
    uvicorn app:app --host 0.0.0.0 --port $PORT
"""

from __future__ import annotations

import io
import os
import shutil
import tempfile
import threading
import time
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


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(BASE_DIR, "templates")
INDEX_HTML_PATH = os.path.join(TEMPLATES_DIR, "index.html")
UPLOAD_DIR = os.path.join(tempfile.gettempdir(), "excel_comparator_uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)

app = FastAPI(title="Excel Report Comparator", version="1.1.0")

# In-memory map: token -> {"path": str, "filename": str, "ts": float}
UPLOADS: Dict[str, Dict[str, object]] = {}
_UPLOADS_LOCK = threading.Lock()

ALLOWED_EXTENSIONS = SUPPORTED_EXTS  # .xlsx, .xls, .xlsm, .csv, .tsv, .txt
MAX_PREVIEW_ROWS = 1000

# 25 MB upload cap — keeps us well under the 512 MB free-tier RAM ceiling
# even with two users uploading at once.
MAX_UPLOAD_BYTES = 25 * 1024 * 1024

# Forget any uploaded file that hasn't been touched in over an hour.
UPLOAD_TTL_SECONDS = 60 * 60


def _resolve_upload(token: str) -> Dict[str, object]:
    with _UPLOADS_LOCK:
        info = UPLOADS.get(token)
    if not info or not os.path.exists(str(info["path"])):
        raise HTTPException(
            status_code=404,
            detail=f"Uploaded file with token '{token}' was not found. "
                   "Please re-upload the file.",
        )
    info["ts"] = time.time()
    return info


def _purge_stale_uploads() -> None:
    """Remove uploads older than UPLOAD_TTL_SECONDS. Cheap, runs per request."""
    now = time.time()
    stale = []
    with _UPLOADS_LOCK:
        for tok, info in list(UPLOADS.items()):
            if now - float(info.get("ts", now)) > UPLOAD_TTL_SECONDS:
                stale.append((tok, str(info["path"])))
                UPLOADS.pop(tok, None)
    for _tok, path in stale:
        try:
            os.remove(path)
        except FileNotFoundError:
            pass
        except OSError:
            pass


def _df_to_records(df, max_rows: int = MAX_PREVIEW_ROWS):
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


def _save_upload_with_cap(src_file, dest_path: str, max_bytes: int) -> int:
    """Stream-copy `src_file` to `dest_path`, aborting if it exceeds max_bytes."""
    written = 0
    chunk = 1024 * 1024  # 1 MB
    with open(dest_path, "wb") as out:
        while True:
            buf = src_file.read(chunk)
            if not buf:
                break
            written += len(buf)
            if written > max_bytes:
                out.close()
                try:
                    os.remove(dest_path)
                except FileNotFoundError:
                    pass
                raise HTTPException(
                    status_code=413,
                    detail=(f"File too large. The current limit is "
                            f"{max_bytes // (1024 * 1024)} MB."),
                )
            out.write(buf)
    return written


@app.get("/", response_class=HTMLResponse)
def index():
    with open(INDEX_HTML_PATH, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read())


@app.post("/api/upload")
def upload(file: UploadFile = File(...)):
    """Save uploaded file, return a token + sheet names."""
    _purge_stale_uploads()

    ext = os.path.splitext(file.filename or "")[1].lower()
    if ext not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file type '{ext}'. "
                   f"Please upload one of: {', '.join(sorted(ALLOWED_EXTENSIONS))}",
        )

    token = uuid.uuid4().hex
    save_path = os.path.join(UPLOAD_DIR, f"{token}{ext}")
    try:
        _save_upload_with_cap(file.file, save_path, MAX_UPLOAD_BYTES)
    except HTTPException:
        raise
    except Exception as exc:
        try: os.remove(save_path)
        except FileNotFoundError: pass
        raise HTTPException(status_code=500,
                            detail=f"Could not save upload: {exc}")

    try:
        sheets = list_sheets(save_path)
    except Exception as exc:
        try: os.remove(save_path)
        except FileNotFoundError: pass
        raise HTTPException(status_code=400,
                            detail=f"Could not read file: {exc}")

    with _UPLOADS_LOCK:
        UPLOADS[token] = {
            "path": save_path,
            "filename": file.filename or "uploaded.xlsx",
            "ts": time.time(),
        }

    return {
        "token": token,
        "filename": file.filename,
        "sheets": sheets,
    }


@app.post("/api/columns")
def columns(token: str = Form(...), sheet: str = Form(...)):
    info = _resolve_upload(token)
    try:
        df = load_sheet(str(info["path"]), sheet)
    except Exception as exc:
        raise HTTPException(status_code=400,
                            detail=f"Could not read sheet '{sheet}': {exc}")
    return {"columns": list(map(str, df.columns)), "rows": int(len(df))}


@app.post("/api/compare")
def compare(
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
        df_a = load_sheet(str(info_a["path"]), sheet_a)
        df_b = load_sheet(str(info_b["path"]), sheet_b)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Read error: {exc}")

    try:
        result = compare_dataframes(
            df_a, df_b, key_column or None,
            file_a=str(info_a["filename"]), file_b=str(info_b["filename"]),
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
def export(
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

    df_a = load_sheet(str(info_a["path"]), sheet_a)
    df_b = load_sheet(str(info_b["path"]), sheet_b)
    try:
        result = compare_dataframes(
            df_a, df_b, key_column or None,
            file_a=str(info_a["filename"]), file_b=str(info_b["filename"]),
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
def cleanup(token: Optional[str] = Form(None)):
    if not token:
        return {"ok": True}
    with _UPLOADS_LOCK:
        info = UPLOADS.pop(token, None)
    if info:
        try:
            os.remove(str(info["path"]))
        except FileNotFoundError:
            pass
    return {"ok": True}


@app.get("/api/health")
def health():
    """Liveness check — used as Render's health probe."""
    return {"status": "ok", "uploads": len(UPLOADS)}
