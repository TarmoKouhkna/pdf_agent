@echo off
REM ===================================================================
REM  Double-click this file to convert a Word document to PDF.
REM  Uses Microsoft Word directly - no Python, no install, no admin.
REM  A file picker opens; choose your .docx/.doc and the PDF is saved
REM  in the same folder.
REM ===================================================================
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "Convert-WordToPdf.ps1" %*
if errorlevel 1 (
    echo.
    echo Something went wrong - read the message above.
    pause
)
