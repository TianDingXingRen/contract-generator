$ErrorActionPreference = "SilentlyContinue"

$AppDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$AppPath = Join-Path $AppDir "app.py"
$escaped = $AppPath.Replace("\", "\\")

$procs = Get-CimInstance Win32_Process |
    Where-Object {
        $_.ExecutablePath -like "*python*" -and
        ($_.CommandLine -like "*$AppPath*" -or $_.CommandLine -like "*$escaped*")
    }

foreach ($proc in $procs) {
    Stop-Process -Id $proc.ProcessId -Force
}

Write-Host "Contract tool service stopped."
