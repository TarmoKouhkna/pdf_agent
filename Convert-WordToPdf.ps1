<#
    Convert-WordToPdf.ps1

    Convert Word documents (.docx / .doc) to PDF using Microsoft Word.
    Each PDF is saved in the SAME FOLDER as its Word file.

    Needs only: Windows + Microsoft Word.  No admin rights, no Python, no install.

    Three ways to use it:
      1. Double-click  "Convert to PDF (Word).cmd"   -> opens a file picker.
      2. Drag one or more Word files onto that .cmd   -> converts them all.
      3. Right-click a Word file -> Send to -> Convert to PDF
         (run "Add to Send To menu.cmd" once to set this up).

    Command line:
        powershell -ExecutionPolicy Bypass -File Convert-WordToPdf.ps1 "C:\a.docx" "C:\b.docx"
#>
param(
    # Force a popup with the result. The .cmd launcher and the Send To entry
    # pass this so you get a confirmation even when there's no visible console.
    [switch]$Gui,

    [Parameter(ValueFromRemainingArguments = $true)]
    [string[]]$Paths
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

function Select-WordFiles {
    Add-Type -AssemblyName System.Windows.Forms | Out-Null
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title       = "Choose Word file(s) to convert to PDF"
    $dialog.Filter      = "Word documents (*.docx;*.doc)|*.docx;*.doc|All files (*.*)|*.*"
    $dialog.Multiselect = $true
    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        return $dialog.FileNames
    }
    return @()
}

# --- Collect the source files -------------------------------------------
$usedDialog = $false
if (-not $Paths -or $Paths.Count -eq 0) {
    $Paths = Select-WordFiles
    $usedDialog = $true
}

if (-not $Paths -or $Paths.Count -eq 0) {
    Write-Host "No file selected."
    exit 0
}

# --- Start Word once and convert every file -----------------------------
$word = $null
try {
    $word = New-Object -ComObject Word.Application
} catch {
    Show-ErrorMessage "Could not start Microsoft Word.`nMake sure Word is installed on this computer."
    exit 1
}

$converted = New-Object System.Collections.Generic.List[string]
$failed    = New-Object System.Collections.Generic.List[string]

try {
    $word.Visible = $false
    $word.DisplayAlerts = 0  # wdAlertsNone

    foreach ($path in $Paths) {
        if ([string]::IsNullOrWhiteSpace($path)) { continue }

        # Resolve to a full path.
        try {
            $source = (Resolve-Path -LiteralPath $path -ErrorAction Stop).ProviderPath
        } catch {
            $failed.Add("$path  (file not found)")
            continue
        }

        $ext = [System.IO.Path]::GetExtension($source).ToLowerInvariant()
        if ($ext -ne ".docx" -and $ext -ne ".doc") {
            $failed.Add("$source  (not a .docx/.doc file)")
            continue
        }

        # PDF goes right next to the source, same name.
        $target = [System.IO.Path]::ChangeExtension($source, ".pdf")

        $doc = $null
        try {
            # Open read-only so an already-open copy won't block us.
            $doc = $word.Documents.Open($source, $false, $true)
            $doc.ExportAsFixedFormat($target, $wdExportFormatPDF)
            $doc.Close($false)
            $doc = $null

            if (Test-Path -LiteralPath $target) {
                $converted.Add($target)
            } else {
                $failed.Add("$source  (Word reported success but no PDF appeared)")
            }
        }
        catch {
            if ($doc -ne $null) { try { $doc.Close($false) } catch { } }
            $failed.Add("$source  ($($_.Exception.Message))")
        }
        finally {
            if ($doc -ne $null) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) }
        }
    }
}
finally {
    if ($word -ne $null) {
        try { $word.Quit() } catch { }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# --- Report --------------------------------------------------------------
$lines = @()
if ($converted.Count -gt 0) {
    $lines += "Saved $($converted.Count) PDF file(s):"
    $lines += ($converted | ForEach-Object { "  $_" })
}
if ($failed.Count -gt 0) {
    if ($lines.Count -gt 0) { $lines += "" }
    $lines += "Could not convert $($failed.Count) file(s):"
    $lines += ($failed | ForEach-Object { "  $_" })
}
$message = ($lines -join "`n")

# Show a popup when launched from Explorer/Send To/double-click or the picker;
# stay quiet (console only) for bare command-line use.
$showPopup = $Gui -or $usedDialog

if ($failed.Count -gt 0) {
    if ($showPopup) { Show-ErrorMessage $message } else { Write-Host $message -ForegroundColor Red }
    exit 1
} else {
    if ($showPopup) { Show-Info $message } else { Write-Host $message }
    exit 0
}
