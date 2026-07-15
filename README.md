# Word → PDF Converter

Pick a Word file (`.docx` or `.doc`) on your computer and get a PDF saved
**right next to it, in the same folder**.

## Easiest way (Windows + Microsoft Word) — no admin, no install

If you have Microsoft Word, you don't need Python or admin rights at all. There
are three ways to use it — pick whichever you like:

**1. Double-click**
- Double-click **`Convert to PDF (Word).cmd`** → a picker opens → choose your
  Word file → the PDF appears in the same folder.

**2. Drag and drop**
- Drag one or more Word files **onto** `Convert to PDF (Word).cmd`. They all get
  converted, each PDF saved next to its Word file.

**3. Right-click → Send to → Convert to PDF** *(set up once)*
- Double-click **`Add to Send To menu.cmd`** one time. (Removes with
  `Remove from Send To menu.cmd`.)
- After that: right-click any Word file in Explorer → **Send to → Convert to
  PDF**. Works on several selected files at once too.

All of this uses Word itself through built-in Windows scripts — nothing to
install, no administrator rights. Perfect if you're **not an admin** on the
computer.

> Prefer the command line?
> ```
> powershell -ExecutionPolicy Bypass -File Convert-WordToPdf.ps1 "C:\path\my report.docx"
> ```
> You can pass several files, separated by spaces.

The rest of this README covers the cross-platform Python version, which also
works without Word (via LibreOffice).

## Quick start (Python version)

### Windows
1. Install [Python](https://www.python.org/downloads/) (tick *"Add Python to PATH"* during install).
2. Best quality: if you have **Microsoft Word**, open a terminal in this folder and run:
   ```
   pip install -r requirements.txt
   ```
   No Word? Install [LibreOffice](https://www.libreoffice.org/) instead — no `pip install` needed.
3. **Double-click `Convert to PDF.bat`.** A window opens — choose your Word file. The PDF appears in the same folder.

### macOS
1. Install [Python](https://www.python.org/downloads/).
2. Best quality: with **Microsoft Word** installed, run `pip3 install -r requirements.txt`.
   No Word? Install [LibreOffice](https://www.libreoffice.org/) instead.
3. In a terminal:
   ```
   ./convert_to_pdf.sh
   ```
   (Run `chmod +x convert_to_pdf.sh` once if it won't start.) Pick your file in the window that opens.

### Linux
1. Install LibreOffice: `sudo apt install libreoffice` (or your distro's equivalent).
2. Run `./convert_to_pdf.sh` and pick your file.

## Using it from the command line

Skip the picker and convert a specific file:

```
python word_to_pdf.py "path/to/my report.docx"
```

The PDF is written to `path/to/my report.pdf`.

## How it converts

It automatically uses whichever tool you have, in this order:

1. **Microsoft Word** (via the `docx2pdf` package) — highest fidelity, Windows/macOS only.
2. **LibreOffice** (headless) — works on any operating system, no Word required.

If neither is available it tells you exactly what to install.

## Troubleshooting

- **"No converter available"** — install Microsoft Word + `pip install -r requirements.txt`, **or** install LibreOffice.
- **The picker window doesn't appear** — your Python may be missing Tkinter. On Linux: `sudo apt install python3-tk`. You can always fall back to the command-line usage above.
- **LibreOffice conversion fails** — make sure LibreOffice isn't already open with the same document; close it and try again.
