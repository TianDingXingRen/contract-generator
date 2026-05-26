param(
    [string]$AppDir = $PSScriptRoot,
    [switch]$NoPrompt
)

$ErrorActionPreference = "Stop"

$AppDir = [System.IO.Path]::GetFullPath($AppDir)
$LauncherName = "ContractLedgerTool_Autostart.vbs"
$StartupDir = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs\Startup"
$LauncherPath = Join-Path $StartupDir $LauncherName
$LegacyLauncherPaths = @(
    (Join-Path $StartupDir "ContractLedgerTool.vbs")
)

$AppExe = Join-Path $AppDir "ContractLedgerTool.exe"
$AppPy = Join-Path $AppDir "app.py"
if (Test-Path -LiteralPath $AppExe) {
    $Command = "`"$AppExe`" --no-browser"
} elseif (Test-Path -LiteralPath $AppPy) {
    $VenvPython = Join-Path $AppDir ".venv\Scripts\python.exe"
    $PythonExe = if (Test-Path -LiteralPath $VenvPython) {
        $VenvPython
    } else {
        $python = Get-Command python -ErrorAction SilentlyContinue
        if ($python) { $python.Source } else { "python" }
    }
    $Command = "`"$PythonExe`" `"$AppPy`" --no-browser"
} else {
    throw "Application entry point was not found in $AppDir"
}

try {
    New-Item -ItemType Directory -Force -Path $StartupDir | Out-Null
    foreach ($LegacyPath in $LegacyLauncherPaths) {
        if (Test-Path -LiteralPath $LegacyPath) {
            Remove-Item -LiteralPath $LegacyPath -Force
        }
    }
    $EscapedAppDir = $AppDir.Replace('"', '""')
    $EscapedCommand = $Command.Replace('"', '""')
    $Content = @"
' Command: $Command
Set shell = CreateObject("WScript.Shell")
shell.CurrentDirectory = "$EscapedAppDir"
shell.Run "$EscapedCommand", 0, False
"@
    Set-Content -LiteralPath $LauncherPath -Value $Content -Encoding Unicode
    Write-Host "Auto-start is enabled." -ForegroundColor Green
    Write-Host "Application: $AppDir"
    Write-Host "Launcher: $LauncherPath"
} catch {
    Write-Host "Failed to enable auto-start: $_" -ForegroundColor Red
    exit 1
}

if (-not $NoPrompt) {
    Read-Host "Press Enter to close"
}
