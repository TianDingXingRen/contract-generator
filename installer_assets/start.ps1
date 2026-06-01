param(
    [string]$HostAddr = "127.0.0.1",
    [int]$Port = 5000,
    [switch]$NoBrowser
)

$ErrorActionPreference = "Stop"

$AppDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$PythonExe = Join-Path $AppDir ".venv\Scripts\python.exe"
$Url = "http://${HostAddr}:${Port}/"

if (-not (Test-Path $PythonExe)) {
    if (-not $NoBrowser) {
        Write-Host "Python 环境未找到，请先运行安装程序。" -ForegroundColor Red
        Read-Host "按 Enter 退出"
    } else {
        # 开机自启场景：写入错误日志便于排查
        $ErrLog = Join-Path $AppDir "server_error.log"
        Add-Content -LiteralPath $ErrLog -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') 开机自启失败：未找到 Python 环境 $PythonExe"
    }
    exit 1
}

# 检查服务是否已在运行
try {
    Invoke-WebRequest -UseBasicParsing -Uri $Url -TimeoutSec 2 -ErrorAction Stop | Out-Null
    if (-not $NoBrowser) {
        Start-Process $Url
    }
    exit 0
} catch {}

# 启动服务（后台隐藏窗口）
$OutLog = Join-Path $AppDir "server.log"
$ErrLog = Join-Path $AppDir "server_error.log"
Start-Process -FilePath $PythonExe `
    -ArgumentList @("app.py", "--host", $HostAddr, "--port", $Port, "--no-browser") `
    -WorkingDirectory $AppDir `
    -WindowStyle Hidden `
    -RedirectStandardOutput $OutLog `
    -RedirectStandardError $ErrLog

if ($NoBrowser) {
    # 等待服务就绪（最多 10 秒），验证启动成功
    $ready = $false
    for ($i = 0; $i -lt 20; $i++) {
        Start-Sleep -Milliseconds 500
        try {
            Invoke-WebRequest -UseBasicParsing -Uri $Url -TimeoutSec 2 -ErrorAction Stop | Out-Null
            $ready = $true
            break
        } catch {}
    }
    if (-not $ready) {
        Add-Content -LiteralPath $ErrLog -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') 开机自启：服务启动超时，未能监听 $Url"
    }
    exit 0
}

# 等待服务就绪后打开浏览器
$ready = $false
for ($i = 0; $i -lt 20; $i++) {
    Start-Sleep -Milliseconds 500
    try {
        Invoke-WebRequest -UseBasicParsing -Uri $Url -TimeoutSec 2 -ErrorAction Stop | Out-Null
        $ready = $true
        break
    } catch {}
}

if ($ready) {
    Start-Process $Url
} else {
    Write-Host "服务启动失败，请检查日志：" -ForegroundColor Red
    Write-Host $ErrLog
    Read-Host "按 Enter 退出"
    exit 1
}
