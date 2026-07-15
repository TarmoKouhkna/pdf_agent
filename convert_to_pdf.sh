#!/usr/bin/env bash
# Run this on macOS or Linux to open the Word-to-PDF picker.
#   ./convert_to_pdf.sh                 # opens a file picker
#   ./convert_to_pdf.sh "my file.docx"  # converts that file directly
set -euo pipefail
cd "$(dirname "$0")"

# Prefer python3, fall back to python.
if command -v python3 >/dev/null 2>&1; then
    PY=python3
else
    PY=python
fi

exec "$PY" word_to_pdf.py "$@"
