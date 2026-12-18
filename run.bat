@echo off
setlocal
title M365 Lake Scraper
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [!] Virtual environment not found - running setup.ps1 first...
    powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup.ps1"
    if errorlevel 1 (
        echo.
        echo [!] Setup failed. Press any key to close.
        pause >nul
        exit /b 1
    )
)

set "PYTHONPATH=%~dp0src"
".venv\Scripts\python.exe" -m m365_lake menu
if errorlevel 1 (
    echo.
    pause
)
