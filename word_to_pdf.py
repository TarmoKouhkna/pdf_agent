#!/usr/bin/env python3
"""Word -> PDF converter.

Pick a Word document (.docx or .doc) and this saves a PDF next to it in the
same folder. You can run it two ways:

    python word_to_pdf.py                 # opens a file picker
    python word_to_pdf.py "my report.docx"  # converts that file directly

Conversion backends, tried in order:
  1. docx2pdf  -> uses Microsoft Word (Windows/macOS). Best fidelity.
  2. LibreOffice (soffice) -> works everywhere Word is not installed.

Whichever is available is used automatically.
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
from pathlib import Path

SUPPORTED_SUFFIXES = {".docx", ".doc"}


class ConversionError(Exception):
    """Raised when the file could not be converted to PDF."""


def _convert_with_docx2pdf(source: Path, target: Path) -> bool:
    """Convert using docx2pdf (Microsoft Word). Returns True on success."""
    try:
        from docx2pdf import convert  # type: ignore
    except ImportError:
        return False

    # docx2pdf drives Word via COM/AppleScript; on Windows COM must be inited.
    try:
        if sys.platform == "win32":
            import pythoncom  # type: ignore

            pythoncom.CoInitialize()
        try:
            convert(str(source), str(target))
        finally:
            if sys.platform == "win32":
                pythoncom.CoUninitialize()
    except Exception as exc:  # noqa: BLE001 - surface any Word/COM failure
        raise ConversionError(f"Microsoft Word conversion failed: {exc}") from exc

    return target.exists()


def _find_libreoffice() -> str | None:
    """Locate the LibreOffice executable, if installed."""
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found

    # Common install locations that may not be on PATH.
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
        "/usr/local/bin/soffice",
        "/opt/libreoffice/program/soffice",
    ]
    for candidate in candidates:
        if Path(candidate).exists():
            return candidate
    return None


def _convert_with_libreoffice(source: Path, target: Path) -> bool:
    """Convert using LibreOffice headless. Returns True on success."""
    soffice = _find_libreoffice()
    if not soffice:
        return False

    # LibreOffice writes <name>.pdf into --outdir; it picks the name itself.
    try:
        result = subprocess.run(
            [
                soffice,
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(target.parent),
                str(source),
            ],
            capture_output=True,
            text=True,
            timeout=300,
        )
    except subprocess.TimeoutExpired as exc:
        raise ConversionError("LibreOffice timed out after 5 minutes.") from exc

    produced = source.with_suffix(".pdf")
    if produced != target and produced.exists():
        produced.replace(target)

    if not target.exists():
        detail = (result.stderr or result.stdout or "").strip()
        raise ConversionError(
            "LibreOffice could not convert the file."
            + (f"\n{detail}" if detail else "")
        )
    return True


def convert_to_pdf(source_path: str | os.PathLike[str]) -> Path:
    """Convert a Word file to a PDF saved in the same folder.

    Returns the path of the created PDF. Raises ConversionError on failure.
    """
    source = Path(source_path).expanduser().resolve()

    if not source.exists():
        raise ConversionError(f"File not found: {source}")
    if source.suffix.lower() not in SUPPORTED_SUFFIXES:
        raise ConversionError(
            f"Not a Word file: {source.name}\n"
            f"Supported types: {', '.join(sorted(SUPPORTED_SUFFIXES))}"
        )

    target = source.with_suffix(".pdf")

    # Try Word first (best fidelity), then fall back to LibreOffice.
    if _convert_with_docx2pdf(source, target):
        return target
    if _convert_with_libreoffice(source, target):
        return target

    raise ConversionError(
        "No converter available.\n"
        "Install one of the following:\n"
        "  - Microsoft Word + 'pip install docx2pdf'  (Windows/macOS)\n"
        "  - LibreOffice from https://www.libreoffice.org  (any OS)"
    )


def _pick_file_with_dialog() -> str | None:
    """Open a graphical file picker. Returns a path or None if cancelled."""
    try:
        import tkinter as tk
        from tkinter import filedialog
    except Exception:  # noqa: BLE001 - tkinter missing/headless
        return None

    root = tk.Tk()
    root.withdraw()
    root.update()
    path = filedialog.askopenfilename(
        title="Choose a Word file to convert to PDF",
        filetypes=[
            ("Word documents", "*.docx *.doc"),
            ("All files", "*.*"),
        ],
    )
    root.destroy()
    return path or None


def _show_message(title: str, message: str, *, error: bool = False) -> None:
    """Show a popup if a GUI is available; always print to the console too."""
    print(f"{title}: {message}")
    try:
        import tkinter as tk
        from tkinter import messagebox
    except Exception:  # noqa: BLE001
        return

    root = tk.Tk()
    root.withdraw()
    root.update()
    if error:
        messagebox.showerror(title, message)
    else:
        messagebox.showinfo(title, message)
    root.destroy()


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)

    if argv:
        source = argv[0]
        used_dialog = False
    else:
        source = _pick_file_with_dialog()
        used_dialog = True
        if not source:
            print("No file selected.")
            return 0

    try:
        pdf_path = convert_to_pdf(source)
    except ConversionError as exc:
        if used_dialog:
            _show_message("Conversion failed", str(exc), error=True)
        else:
            print(f"Conversion failed: {exc}", file=sys.stderr)
        return 1

    message = f"Saved PDF:\n{pdf_path}"
    if used_dialog:
        _show_message("Done", message)
    else:
        print(message)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
