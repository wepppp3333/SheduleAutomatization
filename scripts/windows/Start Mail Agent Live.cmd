@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo LIVE MODE: downloads, KDM extraction and deletion of old completed films are enabled.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0start_mail_agent.ps1" -Apply
echo.
echo Mail agent stopped. Press any key to close.
pause >nul
