@echo off
setlocal
title M365 Lake - Update
cd /d "%~dp0"

echo ============================================================
echo   M365 Lake - pulling the latest version from GitHub
echo ============================================================

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0update.ps1"
set "rc=%errorlevel%"

echo.
if "%rc%"=="0" (
    echo Done. You can close this window.
) else (
    echo [!] Update failed with code %rc%. See the messages above.
)
pause
