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

## Deploy to Render (free hosting)

The repo is preconfigured for [Render](https://render.com) — `Procfile`,
`runtime.txt`, and `render.yaml` are already in place.

### Step 1 — Push the project to GitHub

If the project isn't already in a Git repo:

```
git init
git add .
git commit -m "Excel comparator — initial commit"
git branch -M main
git remote add origin https://github.com/<your-user>/excel-file-comparison.git
git push -u origin main
```

### Step 2 — Create the Render web service

1. Sign in at <https://dashboard.render.com> and click **New +** → **Web Service**.
2. Connect your GitHub account, then pick the `excel-file-comparison` repo.
3. Render auto-detects the settings from `render.yaml`. Verify:
   - **Name:** `excel-file-comparison`  *(this gives you `https://excel-file-comparison.onrender.com`)*
   - **Runtime:** Python
   - **Build command:** `pip install -r requirements.txt`
   - **Start command:** `uvicorn app:app --host 0.0.0.0 --port $PORT`
   - **Plan:** Free
4. Click **Create Web Service**. First build takes ~3–5 minutes.
5. When you see *Live*, open `https://excel-file-comparison.onrender.com`.

### Free-tier behavior — good to know

- **Cold starts.** If no one uses the app for ~15 minutes, Render parks the
  instance. The next request takes ~30 s while it spins back up.
- **Ephemeral filesystem.** Uploaded files live in `/tmp` and are wiped when
  the instance restarts. Active sessions are unaffected — completed uploads
  stay around for 1 hour, then the app deletes them automatically.
- **25 MB upload cap** per file (set in `app.py` via `MAX_UPLOAD_BYTES`).
  This protects the 512 MB RAM ceiling against accidental huge uploads.
- **Two users at the same time?** Each upload gets a unique random token,
  files are isolated per user, and request handlers run in a worker thread
  pool — so a slow comparison for one user doesn't freeze the other's UI.

## Project files

| File | Purpose |
|---|---|
| `app.py`                  | FastAPI web backend (production-ready) |
| `templates/index.html`    | Web UI (HTML + vanilla JS + CSS) |
| `excel_comparator.py`     | Tkinter desktop app |
| `comparison.py`           | Shared comparison engine (pandas + openpyxl) |
| `requirements.txt`        | Python dependencies |
| `Procfile`                | Tells Render how to start the web app |
| `runtime.txt`             | Pins Python version (3.11.9) for Render |
| `render.yaml`             | Render Blueprint (one-click deploy config) |
| `.gitignore`              | Excludes `__pycache__` etc. from Git |
| `run_web.bat`             | Windows launcher for the web app (local) |
| `run.bat`                 | Windows launcher for the desktop app |
| `samples/`                | Sample Excel/CSV files for a quick test |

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
