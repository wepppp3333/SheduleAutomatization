@echo off
cd /d "%~dp0"
echo LIVE BATCH IMPORT: checks now and every 2 hours by default.
echo New imports also require import_enabled=true in ingest_report_config.json.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0start_barco_import.ps1" -Batch -Apply -Watch -Notify
echo.
echo Batch worker stopped. Press any key to close.
pause >nul
