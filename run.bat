@echo off
title Job Manager
cd /d "%~dp0"

echo.
echo  ============================================================
echo   Job Manager
echo  ============================================================
echo.

REM ── Python check ─────────────────────────────────────────────
python --version >nul 2>&1
if errorlevel 1 (
    echo  [ERROR] Python is not installed or not in PATH.
    echo.
    echo  Install Python 3.8+ from: https://python.org
    echo  During install, check "Add Python to PATH"
    pause
    exit /b 1
)

REM ── Dependencies ─────────────────────────────────────────────
python -c "import flask" >nul 2>&1
if errorlevel 1 (
    echo  [SETUP] Installing Flask...
    python -m pip install flask --quiet
)
python -c "import openpyxl" >nul 2>&1
if errorlevel 1 (
    echo  [SETUP] Installing openpyxl...
    python -m pip install openpyxl --quiet
)
echo  Dependencies OK.
echo.

REM ── Config protection ────────────────────────────────────────
REM config.ini is NEVER overwritten by updates.
REM If it does not exist (first run), create it from the example template.
if not exist "%~dp0config.ini" (
    if exist "%~dp0config.ini.example" (
        copy "%~dp0config.ini.example" "%~dp0config.ini" >nul
        echo  [CFG] Created config.ini from template.
    )
)

REM ── Data directory check ──────────────────────────────────────
if exist "Z:\" (
    python -c "import os,configparser; c=configparser.ConfigParser(); c.read(r'%~dp0config.ini'); [os.makedirs(d,exist_ok=True) for d in [os.path.dirname(c.get('paths','database',fallback='')),c.get('paths','serial_registry',fallback='')] if d and d.strip()]" >nul 2>&1
    echo  [OK] Z: drive data directories ready.
) else (
    echo  [WARN] Z: drive not mapped - using local fallback paths.
    echo         Your jobs, inventory and serial data are safe in the local folder.
)
echo.

echo  Starting server...
echo  Browser: http://127.0.0.1:5050
echo.
echo  Press Ctrl+C to stop.
echo  ============================================================
echo.

python app.py

echo.
echo  Server stopped.
pause
