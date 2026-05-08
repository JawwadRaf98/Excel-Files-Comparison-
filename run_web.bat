@echo off
REM Launch the Excel Report Comparator as a local web app.
REM Opens at http://127.0.0.1:8000 in your default browser.

setlocal
cd /d "%~dp0"

echo === Excel Report Comparator (Web) ===
echo Working directory: %CD%
echo.

REM 1) Check Python is available
where python >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Python was not found in PATH.
    echo Install Python 3.9+ from https://www.python.org/downloads/
    echo and tick "Add Python to PATH" during install.
    echo.
    pause
    exit /b 1
)

echo Python found:
python --version
echo.

REM 2) Make sure dependencies are installed
echo Installing/updating dependencies...
python -m pip install -r requirements.txt --disable-pip-version-check
if errorlevel 1 (
    echo.
    echo [ERROR] Failed to install dependencies.
    pause
    exit /b 1
)
echo.

REM 3) Open browser shortly after launching uvicorn
echo Starting web server on http://127.0.0.1:8000 ...
echo Press Ctrl+C in this window to stop the server.
echo.
start "" http://127.0.0.1:8000
python -m uvicorn app:app --host 127.0.0.1 --port 8000

echo.
echo === Server stopped ===
pause
endlocal
