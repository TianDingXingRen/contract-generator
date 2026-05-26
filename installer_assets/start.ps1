$ErrorActionPreference = "Stop"

$AppDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$PythonExe = Join-Path $AppDir ".venv\Scripts\python.exe"
$Url = "http://127.0.0.1:5000/"

if (-not (Test-Path $PythonExe)) {
    Write-Host "Python environment was not found. Please run install.bat first." -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit 1
}

try {
    Invoke-WebRequest -UseBasicParsing $Url -TimeoutSec 2 | Out-Null
    Start-Process $Url
    exit 0
} catch {}

$OutLog = Join-Path $AppDir "server.log"
$ErrLog = Join-Path $AppDir "server_error.log"
Start-Process -FilePath $PythonExe `
    -ArgumentList @("app.py", "--no-browser") `
    -WorkingDirectory $AppDir `
    -WindowStyle Hidden `
    -RedirectStandardOutput $OutLog `
    -RedirectStandardError $ErrLog

$ready = $false
for ($i = 0; $i -lt 20; $i++) {
    Start-Sleep -Milliseconds 500
    try {
        Invoke-WebRequest -UseBasicParsing $Url -TimeoutSec 2 | Out-Null
        $ready = $true
        break
    } catch {}
}

if ($ready) {
    Start-Process $Url
} else {
    Write-Host "The service did not start. Please check:" -ForegroundColor Red
    Write-Host $ErrLog
    Read-Host "Press Enter to exit"
    exit 1
}
