# Excel Report Comparator

Compare two Excel reports and surface every record-level mismatch — available
as both a **desktop app** (Tkinter) and a **web app** (FastAPI). When the two
reports are identical, the app shows a confirmation message; otherwise it
lists the differences and lets you export a formatted Excel report.

## Features

- Upload two reports (`.xlsx`, `.xls`, `.xlsm`, `.csv`, `.tsv`) and pick a sheet from each.
- Choose a **key column** (e.g., `Invoice No.`, `ID`) to match rows across files — **or skip it** and rows will be matched by their row number (row 1 vs. row 1, row 2 vs. row 2, …).
- Detects three kinds of mismatches:
  - **Cell differences** — same key (or same row position) in both files but different values
  - **Only in File A** — keys / rows missing from File B
  - **Only in File B** — keys / rows missing from File A
- Confirmation message when reports match perfectly.
- Export a formatted Excel report (`Summary`, `Cell Differences`, `Only in File A`, `Only in File B`).

## Setup (one-time)

Install Python 3.9+ from <https://www.python.org/downloads/> (tick **Add Python to PATH**).
Then from a Command Prompt in this folder:

```
pip install -r requirements.txt
```

## Run as a web app (recommended)

Double-click **`run_web.bat`** — it installs deps if needed, starts a local
FastAPI server, and opens <http://127.0.0.1:8000> in your browser. To stop
the server, press `Ctrl+C` in the console window.

Manual launch (any OS):

```
python -m uvicorn app:app --host 127.0.0.1 --port 8000
```

Open <http://127.0.0.1:8000> in your browser.

## Run as a desktop app

Double-click **`run.bat`** to launch the Tkinter UI.

Manual launch:

```
python excel_comparator.py
```

## How to use (web)

1. Pick **File A** — a sheet dropdown appears once the file is read.
2. Pick **File B** — same.
3. *(Optional)* Pick a **key column** that uniquely identifies a row in both files. If you don't pick one, the app matches rows by their **row number**.
4. Click **Compare**.
   - All records match → green success banner.
   - Otherwise → tabs show *Cell Differences*, *Only in File A*, *Only in File B*.
5. Click **Export Mismatches (Excel)** to download a formatted report.

## Project files

| File | Purpose |
|---|---|
| `app.py`                  | FastAPI web backend |
| `templates/index.html`    | Web UI (HTML + vanilla JS + CSS) |
| `excel_comparator.py`     | Tkinter desktop app |
| `comparison.py`           | Shared comparison engine (pandas + openpyxl) |
| `requirements.txt`        | Python dependencies |
| `run_web.bat`             | Windows launcher for the web app |
| `run.bat`                 | Windows launcher for the desktop app |
| `samples/`                | Sample Excel files for a quick test |

## API endpoints (web)

| Method | Path           | Purpose |
|---|---|---|
| GET    | `/`            | Serve the UI |
| POST   | `/api/upload`  | Upload an Excel file → returns `{token, sheets}` |
| POST   | `/api/columns` | Get columns for `(token, sheet)` |
| POST   | `/api/compare` | Compare → JSON results |
| POST   | `/api/export`  | Compare → downloadable .xlsx |
| POST   | `/api/cleanup` | Remove a temp uploaded file |
| GET    | `/api/health`  | Liveness check |
