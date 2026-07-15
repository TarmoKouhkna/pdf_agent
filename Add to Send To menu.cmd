@echo off
REM Double-click once to add "Convert to PDF" to your right-click Send To menu.
REM No admin rights needed - it only changes your personal Send To folder.
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "Install-SendTo.ps1"
if errorlevel 1 (
    echo.
    echo Setup did not complete - read the message above.
    pause
)
