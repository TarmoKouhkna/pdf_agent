@echo off
REM Double-click to remove the "Convert to PDF" entry from your Send To menu.
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "Install-SendTo.ps1" -Uninstall
if errorlevel 1 pause
