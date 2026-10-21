@echo off
chcp 65001 >nul
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0configure_mail_agent.ps1"
echo.
echo Press any key to close.
pause >nul
