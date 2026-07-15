<#
    Install-SendTo.ps1

    Adds (or removes) a "Convert to PDF" entry to the Windows right-click
    "Send to" menu, so you can convert a Word file straight from Explorer:

        Right-click a .docx  ->  Send to  ->  Convert to PDF

    This is a PER-USER setting. It needs NO admin rights - it just drops a
    shortcut into your personal Send To folder.

    Usage:
        powershell -ExecutionPolicy Bypass -File Install-SendTo.ps1
        powershell -ExecutionPolicy Bypass -File Install-SendTo.ps1 -Uninstall
#>
param(
    [switch]$Uninstall
)

$scriptDir  = Split-Path -Parent $MyInvocation.MyCommand.Definition
$converter  = Join-Path $scriptDir "Convert-WordToPdf.ps1"
$sendToDir  = Join-Path $env:APPDATA "Microsoft\Windows\SendTo"
$shortcut   = Join-Path $sendToDir "Convert to PDF.lnk"

function Show-Info([string]$message) {
    Write-Host $message
    try {
        Add-Type -AssemblyName System.Windows.Forms | Out-Null
        [System.Windows.Forms.MessageBox]::Show(
            $message, "Convert to PDF - Send To",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
    } catch { }
}

if ($Uninstall) {
    if (Test-Path -LiteralPath $shortcut) {
        Remove-Item -LiteralPath $shortcut -Force
        Show-Info "Removed 'Convert to PDF' from your Send To menu."
    } else {
        Show-Info "'Convert to PDF' was not in your Send To menu - nothing to remove."
    }
    exit 0
}

if (-not (Test-Path -LiteralPath $converter)) {
    Show-Info "Could not find Convert-WordToPdf.ps1 next to this installer.`nKeep all the files together in one folder and run this again."
    exit 1
}

# Make sure the Send To folder exists (it always should, but be safe).
if (-not (Test-Path -LiteralPath $sendToDir)) {
    New-Item -ItemType Directory -Path $sendToDir -Force | Out-Null
}

$powershell = Join-Path $env:SystemRoot "System32\WindowsPowerShell\v1.0\powershell.exe"

$wsh = New-Object -ComObject WScript.Shell
$lnk = $wsh.CreateShortcut($shortcut)
$lnk.TargetPath       = $powershell
$lnk.Arguments        = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$converter`" -Gui"
$lnk.WorkingDirectory = $scriptDir
$lnk.Description       = "Convert the selected Word file(s) to PDF"

# Use Word's own icon if we can locate WINWORD.EXE; otherwise a system fallback.
$winword = $null
foreach ($hive in @("HKLM:", "HKCU:")) {
    $key = "$hive\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\winword.exe"
    try {
        $val = (Get-ItemProperty -Path $key -ErrorAction Stop).'(default)'
        if ($val -and (Test-Path -LiteralPath $val)) { $winword = $val; break }
    } catch { }
}
if ($winword) {
    $lnk.IconLocation = "$winword,0"
} else {
    $lnk.IconLocation = "$env:SystemRoot\System32\imageres.dll,102"
}
$lnk.Save()

Show-Info "Added 'Convert to PDF' to your Send To menu.`n`nTry it: right-click a Word file -> Send to -> Convert to PDF."
