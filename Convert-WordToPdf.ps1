<#
    Convert-WordToPdf.ps1

    Convert a Word document (.docx / .doc) to PDF using Microsoft Word.
    The PDF is saved in the SAME FOLDER as the Word file.

    Needs only: Windows + Microsoft Word.  No admin rights, no Python, no install.

    Usage:
        # Opens a file picker:
        powershell -ExecutionPolicy Bypass -File Convert-WordToPdf.ps1

        # Convert a specific file:
        powershell -ExecutionPolicy Bypass -File Convert-WordToPdf.ps1 "C:\path\my report.docx"

    Easiest of all: just double-click  "Convert to PDF (Word).cmd".
#>
param(
    [string]$Path
)

# wdExportFormatPDF constant used by Word's ExportAsFixedFormat.
$wdExportFormatPDF = 17

function Show-Info([string]$message) {
    Write-Host $message
    try {
        Add-Type -AssemblyName System.Windows.Forms | Out-Null
        [System.Windows.Forms.MessageBox]::Show(
            $message, "Word to PDF",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
    } catch { }
}

function Show-ErrorMessage([string]$message) {
    Write-Host $message -ForegroundColor Red
    try {
        Add-Type -AssemblyName System.Windows.Forms | Out-Null
        [System.Windows.Forms.MessageBox]::Show(
            $message, "Word to PDF - Error",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
    } catch { }
}

function Select-WordFile {
    Add-Type -AssemblyName System.Windows.Forms | Out-Null
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title  = "Choose a Word file to convert to PDF"
    $dialog.Filter = "Word documents (*.docx;*.doc)|*.docx;*.doc|All files (*.*)|*.*"
    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        return $dialog.FileName
    }
    return $null
}

# --- Pick the source file ------------------------------------------------
if ([string]::IsNullOrWhiteSpace($Path)) {
    $Path = Select-WordFile
    $usedDialog = $true
} else {
    $usedDialog = $false
}

if ([string]::IsNullOrWhiteSpace($Path)) {
    Write-Host "No file selected."
    exit 0
}

# Resolve to a full path and validate.
try {
    $source = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
} catch {
    Show-ErrorMessage "File not found:`n$Path"
    exit 1
}

$ext = [System.IO.Path]::GetExtension($source).ToLowerInvariant()
if ($ext -ne ".docx" -and $ext -ne ".doc") {
    Show-ErrorMessage "Not a Word file:`n$source`n`nPlease choose a .docx or .doc file."
    exit 1
}

# PDF goes right next to the source, same name.
$target = [System.IO.Path]::ChangeExtension($source, ".pdf")

# --- Convert via Word COM automation -------------------------------------
$word = $null
$doc  = $null
try {
    $word = New-Object -ComObject Word.Application
} catch {
    Show-ErrorMessage "Could not start Microsoft Word.`nMake sure Word is installed on this computer."
    exit 1
}

try {
    $word.Visible = $false
    $word.DisplayAlerts = 0  # wdAlertsNone

    # Open read-only so an already-open copy won't block us.
    $doc = $word.Documents.Open($source, $false, $true)

    # ExportAsFixedFormat(OutputFileName, ExportFormat)
    $doc.ExportAsFixedFormat($target, $wdExportFormatPDF)
    $doc.Close($false)
    $doc = $null
}
catch {
    if ($doc -ne $null) { try { $doc.Close($false) } catch { } }
    Show-ErrorMessage "Conversion failed:`n$($_.Exception.Message)"
    try { $word.Quit() } catch { }
    exit 1
}
finally {
    if ($word -ne $null) { try { $word.Quit() } catch { } }
    # Release COM objects so no invisible WINWORD.EXE lingers.
    if ($doc  -ne $null) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) }
    if ($word -ne $null) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

if (Test-Path -LiteralPath $target) {
    $message = "Saved PDF:`n$target"
    if ($usedDialog) { Show-Info $message } else { Write-Host $message }
    exit 0
} else {
    Show-ErrorMessage "Word reported success but the PDF was not found:`n$target"
    exit 1
}
