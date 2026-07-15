@echo off
REM ===================================================================
REM  Word document -> PDF.  Uses Microsoft Word directly.
REM  No Python, no install, no admin.
REM
REM  Two ways to use this file:
REM    * Double-click it   -> a file picker opens; choose your Word file.
REM    * Drag one or more Word files onto it -> converts them all.
REM  Each PDF is saved in the same folder as its Word file.
REM ===================================================================
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "Convert-WordToPdf.ps1" -Gui %*
if errorlevel 1 (
    echo.
    echo Something went wrong - read the message above.
    pause
)
