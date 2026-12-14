# stop_fake_server.ps1
# 停止假服务端；-RemoveAlias 时顺带把回环别名 IP 摘掉

param(
    [string]$BindIP = "10.110.125.20",
    [switch]$RemoveAlias
)

$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$pidFile = Join-Path $here "server.pid"

if (Test-Path $pidFile) {
    $serverPid = Get-Content $pidFile | Select-Object -First 1
    $proc = Get-Process -Id $serverPid -ErrorAction SilentlyContinue
    if ($proc -and $proc.ProcessName -match "python") {
        Stop-Process -Id $serverPid -Force
        Write-Host "[stop] 已停止 python PID=$serverPid"
    } else {
        Write-Host "[stop] PID $serverPid 不是正在运行的 python，跳过"
    }
    Remove-Item $pidFile -Force -ErrorAction SilentlyContinue
} else {
    # 兜底：按命令行匹配
    Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
        Where-Object { $_.CommandLine -match "fake_asm_server.py" } |
        ForEach-Object {
            Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue
            Write-Host "[stop] 已停止 python PID=$($_.ProcessId)"
        }
}

if ($RemoveAlias) {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    if ((New-Object Security.Principal.WindowsPrincipal($id)).IsInRole(
            [Security.Principal.WindowsBuiltInRole]::Administrator)) {
        netsh interface ipv4 delete address "Loopback Pseudo-Interface 1" $BindIP 2>$null | Out-Null
        Write-Host "[alias] 已移除 $BindIP"
    } else {
        Write-Host "[alias] 需要管理员才能移除别名，跳过"
    }
}

Write-Host "完成"
