$ErrorActionPreference = "Stop"

$AppDir = $PSScriptRoot
$LauncherName = "ContractLedgerTool_Autostart.vbs"
$StartupDir = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs\Startup"
$LauncherPath = Join-Path $StartupDir $LauncherName
$VenvPython = Join-Path $AppDir ".venv\Scripts\python.exe"
$PythonExe = if (Test-Path $VenvPython) { $VenvPython } else { "python" }
$Command = "`"$PythonExe`" `"$AppDir\app.py`" --no-browser"

try {
    New-Item -ItemType Directory -Force -Path $StartupDir | Out-Null
    $EscapedAppDir = $AppDir.Replace('"', '""')
    $EscapedCommand = $Command.Replace('"', '""')
    $Content = @"
Set shell = CreateObject("WScript.Shell")
shell.CurrentDirectory = "$EscapedAppDir"
shell.Run "$EscapedCommand", 0, False
"@
    Set-Content -LiteralPath $LauncherPath -Value $Content -Encoding Unicode
    Write-Host "Auto-start is enabled." -ForegroundColor Green
    Write-Host "Launcher: $LauncherPath"
} catch {
    Write-Host "Failed to enable auto-start: $_" -ForegroundColor Red
    exit 1
}

Read-Host "Press Enter to close"
