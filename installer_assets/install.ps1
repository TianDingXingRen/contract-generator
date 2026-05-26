param(
    [string]$InstallDir = "$env:LOCALAPPDATA\ContractLedgerTool",
    [switch]$NoDesktopShortcut,
    [switch]$NoAutostart,
    [switch]$NoStart
)

$ErrorActionPreference = "Stop"

function Write-Step($Text) {
    Write-Host ""
    Write-Host "==> $Text" -ForegroundColor Cyan
}

function Get-PythonExe {
    $py = Get-Command py -ErrorAction SilentlyContinue
    if ($py) {
        try {
            $exe = (& py -3 -c "import sys; print(sys.executable)" 2>$null).Trim()
            if ($exe -and (Test-Path $exe)) { return $exe }
        } catch {}
    }

    $python = Get-Command python -ErrorAction SilentlyContinue
    if ($python) {
        try {
            $exe = (& python -c "import sys; print(sys.executable)" 2>$null).Trim()
            if ($exe -and (Test-Path $exe)) { return $exe }
        } catch {}
    }

    return $null
}

function Install-PythonWithWinget {
    $winget = Get-Command winget -ErrorAction SilentlyContinue
    if (-not $winget) {
        throw "No Python was found, and winget is not available. Please install Python 3.11+ from https://www.python.org/downloads/ and run install.bat again."
    }

    Write-Step "Python not found. Installing Python 3.12 with winget"
    winget install -e --id Python.Python.3.12 --scope user --accept-package-agreements --accept-source-agreements
}

$PackageRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$AppSource = Join-Path $PackageRoot "app"
if (-not (Test-Path (Join-Path $AppSource "app.py"))) {
    throw "Package is incomplete: app\app.py was not found."
}

Write-Step "Checking Python"
$PythonExe = Get-PythonExe
if (-not $PythonExe) {
    Install-PythonWithWinget
    $env:PATH = [System.Environment]::GetEnvironmentVariable("PATH", "User") + ";" + [System.Environment]::GetEnvironmentVariable("PATH", "Machine")
    $PythonExe = Get-PythonExe
}
if (-not $PythonExe) {
    throw "Python is still not available after installation. Open a new terminal and run install.bat again."
}
Write-Host "Python: $PythonExe"

Write-Step "Copying application files"
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
Get-ChildItem -LiteralPath $AppSource -File | ForEach-Object {
    Copy-Item -LiteralPath $_.FullName -Destination $InstallDir -Force
}
foreach ($assetDir in @("static", "templates", "uploads", "routes", "utils")) {
    $srcDir = Join-Path $AppSource $assetDir
    $dstDir = Join-Path $InstallDir $assetDir
    New-Item -ItemType Directory -Force -Path $dstDir | Out-Null
    if (Test-Path $srcDir) {
        $items = Get-ChildItem -LiteralPath $srcDir -Force -ErrorAction SilentlyContinue
        if ($items) {
            Copy-Item -LiteralPath $items.FullName -Destination $dstDir -Recurse -Force
        }
    }
}
Copy-Item -Path (Join-Path $PackageRoot "start.ps1") -Destination (Join-Path $InstallDir "start.ps1") -Force
Copy-Item -Path (Join-Path $PackageRoot "stop.ps1") -Destination (Join-Path $InstallDir "stop.ps1") -Force
foreach ($dir in @("data", "output", "sessions", "uploads", "templates", "static")) {
    New-Item -ItemType Directory -Force -Path (Join-Path $InstallDir $dir) | Out-Null
}

Write-Step "Creating virtual environment"
$VenvDir = Join-Path $InstallDir ".venv"
if (-not (Test-Path (Join-Path $VenvDir "Scripts\python.exe"))) {
    & $PythonExe -m venv $VenvDir
}
$VenvPython = Join-Path $VenvDir "Scripts\python.exe"

Write-Step "Installing Python packages"
& $VenvPython -m pip install --upgrade pip
& $VenvPython -m pip install -r (Join-Path $InstallDir "requirements.txt")

if (-not $NoAutostart) {
    Write-Step "Enabling auto-start"
    & (Join-Path $InstallDir "setup_autostart.ps1") -AppDir $InstallDir -NoPrompt
}

if (-not $NoDesktopShortcut) {
    Write-Step "Creating desktop launcher"
    $Desktop = [Environment]::GetFolderPath("Desktop")
    $Launcher = Join-Path $Desktop "合同管理工具.lnk"
    $PowerShellExe = Join-Path $env:SystemRoot "System32\WindowsPowerShell\v1.0\powershell.exe"
    $Shell = New-Object -ComObject WScript.Shell
    $Shortcut = $Shell.CreateShortcut($Launcher)
    $Shortcut.TargetPath = $PowerShellExe
    $Shortcut.Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$InstallDir\start.ps1`""
    $Shortcut.WorkingDirectory = $InstallDir
    $Shortcut.IconLocation = "$PowerShellExe,0"
    $Shortcut.Save()
}

Write-Step "Installation complete"
Write-Host "Install directory: $InstallDir"
if (-not $NoDesktopShortcut) {
    Write-Host "Desktop launcher: $Launcher"
}
if (-not $NoAutostart) {
    Write-Host "Auto-start: enabled"
}
Write-Host ""
if (-not $NoStart) {
    Write-Host "Starting the contract management tool..."
    & (Join-Path $InstallDir "start.ps1")
}
