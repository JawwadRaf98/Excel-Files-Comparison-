@echo off
REM Launch the Excel Report Comparator on Windows.
REM Keeps the console window open so any errors are visible.

setlocal
cd /d "%~dp0"

echo === Excel Report Comparator ===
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

REM 2) Make sure dependencies are installed (verbose, not quiet)
echo Installing/updating dependencies...
python -m pip install -r requirements.txt --disable-pip-version-check
if errorlevel 1 (
    echo.
    echo [ERROR] Failed to install dependencies.
    pause
    exit /b 1
)
echo.

REM 3) Launch the app
echo Launching the application...
echo (The GUI window should appear in a moment. Keep this window open.)
echo.
python excel_comparator.py
set EXITCODE=%ERRORLEVEL%

echo.
echo === Application closed (exit code %EXITCODE%) ===
pause
endlocal
