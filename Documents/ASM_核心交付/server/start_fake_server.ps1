# start_fake_server.ps1
# 启动假 ASM 服务端，并可选地把 10.110.125.20 绑到本机回环（客户端零改动）
#
# 用法：
#   .\start_fake_server.ps1                      # 监听 0.0.0.0:80
#   .\start_fake_server.ps1 -Port 8080
#   .\start_fake_server.ps1 -BindAlias           # 额外把 10.110.125.20 加到回环
#   .\start_fake_server.ps1 -BindAlias -Reset    # 先清掉旧别名再绑

param(
    [int]$Port = 80,
    [string]$BindIP = "10.110.125.20",
    [switch]$BindAlias,
    [switch]$Reset
)

$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$py   = Join-Path $here "fake_asm_server.py"
$log  = Join-Path $here "requests.jsonl"
$out  = Join-Path $here "server.out.log"

function Test-Admin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole(
        [Security.Principal.WindowsBuiltInRole]::Administrator)
}

if (-not (Test-Path $py)) { throw "找不到 $py" }
if ($Port -lt 1024 -and -not (Test-Admin)) {
    throw "端口 $Port 需要管理员权限。请用管理员 PowerShell 运行，或改用 -Port 8080"
}

# ---- 可选：把服务端 IP 绑到回环，让客户端配置完全不用改 ----
if ($BindAlias) {
    if (-not (Test-Admin)) { throw "-BindAlias 需要管理员权限" }
    $ifName = "Loopback Pseudo-Interface 1"
    if ($Reset) {
        netsh interface ipv4 delete address "$ifName" $BindIP 2>$null | Out-Null
        Write-Host "[alias] 已清理旧别名 $BindIP"
    }
    $exists = (Get-NetIPAddress -IPAddress $BindIP -ErrorAction SilentlyContinue)
    if (-not $exists) {
        netsh interface ipv4 add address "$ifName" $BindIP 255.255.255.255 2>$null | Out-Null
        Write-Host "[alias] 已把 $BindIP 绑到回环"
    } else {
        Write-Host "[alias] $BindIP 已存在，跳过"
    }
    $host_ = $BindIP
} else {
    $host_ = "0.0.0.0"
}

# ---- 端口占用检查 ----
$busy = Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue
if ($busy) {
    $owner = (Get-Process -Id $busy[0].OwningProcess -ErrorAction SilentlyContinue).Name
    throw "端口 $Port 已被占用（$owner / PID $($busy[0].OwningProcess)）"
}

# ---- 起服务 ----
Write-Host "[start] python $py --host $host_ --port $Port"
$p = Start-Process -FilePath "python" `
        -ArgumentList @($py, "--host", $host_, "--port", "$Port", "--log", $log) `
        -WorkingDirectory $here -PassThru -WindowStyle Hidden `
        -RedirectStandardOutput $out -RedirectStandardError "$out.err"
Start-Sleep -Seconds 2

if ($p.HasExited) {
    Write-Host "[fail] 服务未起来，退出码 $($p.ExitCode)"
    Get-Content "$out.err" -Tail 20 -ErrorAction SilentlyContinue
    exit 1
}

Write-Host ""
Write-Host "  服务已启动 PID=$($p.Id)"
Write-Host "  监听      http://${host_}:$Port"
Write-Host "  请求日志  $log"
Write-Host "  健康检查  http://127.0.0.1:$Port/__check"
Write-Host "  查看抓包  http://127.0.0.1:$Port/__log"
Write-Host ""
Write-Host "  停止：.\stop_fake_server.ps1"
$p.Id | Set-Content (Join-Path $here "server.pid")
