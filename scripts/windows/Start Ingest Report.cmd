@echo off
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0start_ingest_report.ps1" -Watch -Notify
echo.
echo Report-only worker stopped. Press any key to close.
pause >nul
