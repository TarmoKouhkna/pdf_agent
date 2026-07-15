@echo off
REM Double-click this file on Windows to open the Word-to-PDF picker.
REM It runs the converter with a graphical file chooser.
cd /d "%~dp0"
python "word_to_pdf.py" %*
if errorlevel 1 (
    echo.
    echo Something went wrong. Read the message above.
    pause
)
