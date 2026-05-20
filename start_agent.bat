@echo off
title Job Manager - Local Agent
echo.
echo  Starting Job Manager Local Agent...
echo  Keep this window open while using Job Manager.
echo.

REM Check Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo  [ERROR] Python not found.
    echo  Please install Python from https://python.org
    echo  Make sure to check "Add Python to PATH" during install.
    pause
    exit /b 1
)

python "%~dp0local_agent.py"
pause
