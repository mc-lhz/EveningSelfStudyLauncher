# start_all.ps1 — 完整启动顺序（关键：Flask 必须先占 8080）
#
# 背景：ASM 客户端 Ias 服务也会 bind 8080（Web 劫持功能，用 SO_EXCLUSIVEADDRUSE 独占）
#       同机部署服务端时必须让 Flask 先占住；Ias 后启动 bind 失败不影响功能。

$server  = 'C:\Users\admin\Documents\ASS_x\server'
$iSagent = 'C:\Windows\SysWOW64\iSagent'

Write-Host "[1/4] 停 Ias（它占着 8080）"
& sc.exe config IsaSvcProtectServer start= disabled | Out-Null
Get-Process IsaSvcProtectServer -ErrorAction SilentlyContinue | Stop-Process -Force
$holder = Get-NetTCPConnection -LocalPort 8080 -ErrorAction SilentlyContinue | Select-Object -First 1
if ($holder) {
    $proc = Get-Process -Id $holder.OwningProcess -ErrorAction SilentlyContinue
    Write-Host "  占用者 PID=$($holder.OwningProcess) $($proc.Name)"
    & taskkill.exe /f /pid $holder.OwningProcess | Out-Null
}
Start-Sleep -Seconds 2

Write-Host "[2/4] 启动 Flask（抢 8080）"
Get-Process python* -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Process python -ArgumentList "fake_asm_server.py", "--host", "0.0.0.0", "--port", "8080" `
    -WorkingDirectory $server -WindowStyle Hidden
Start-Sleep -Seconds 3
if (-not (Get-NetTCPConnection -LocalPort 8080 -State Listen -ErrorAction SilentlyContinue)) {
    Write-Host "  ✗ Flask 未起来，检查 $server\srv.err"
    exit 1
}
Write-Host "  ✓ 8080 = python"

Write-Host "[3/4] 起 Ias"
& sc.exe config IsaSvcProtectServer start= auto | Out-Null
& sc.exe start Ias | Out-Null
Start-Sleep -Seconds 5
$p36600 = [bool](Get-NetTCPConnection -LocalPort 36600 -State Listen -ErrorAction SilentlyContinue)
Write-Host "  36600: $p36600"
if (-not $p36600) { Write-Host "  ⚠ Ias 未监听 36600" }

Write-Host "[4/4] 起 UI"
$env:QTWEBENGINE_REMOTE_DEBUGGING = '9222'
Start-Process "$iSagent\AssUI\AssUI_515.exe" -WorkingDirectory "$iSagent\AssUI"
Start-Sleep -Seconds 12
$ui = Get-Process AssUI_515 -ErrorAction SilentlyContinue
if ($ui) { Write-Host "  ✓ UI PID=$($ui.Id)" } else { Write-Host "  ✗ UI 未起来" }

Write-Host ""
Write-Host "完成。CDP 调试口: http://127.0.0.1:9222"
Write-Host "服务端健康检查: http://127.0.0.1:8080/__check"