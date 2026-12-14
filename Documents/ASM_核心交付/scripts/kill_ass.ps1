# kill_ass.ps1 — 强杀盈高 ASM 小助手（含驱动级保护）
# 用法：管理员 PowerShell 运行 .\kill_ass.ps1
# 可选：-Deep 连驱动文件一起删；-NoService 只杀进程不动服务

param(
    [switch]$Deep,
    [switch]$NoService
)

$ErrorActionPreference = 'Continue'
$log = Join-Path $PSScriptRoot 'kill_ass_log.txt'
function L($m) { $line = "[{0}] {1}" -f (Get-Date -Format 'HH:mm:ss'), $m; $line | Tee-Object -FilePath $log -Append }

"=== ASM force kill $(Get-Date) ===" | Set-Content $log

if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    L "FATAL: 需要管理员权限"; exit 1
}

$procs = @(
    'IsaSvcProtectServer','IsaHelp','AssUI_515','AssUI_Elec','AssUI','AssUI_WebKit',
    'AsmAssistant','AsmConsole','AsmHtmlDlg','EPLiteHelper','isaproxy','isaproxy32',
    'LcFileManager','LcRemoteActive','LcfP2PSeedTask','IsaSecurityLogonUI',
    'IsaCreateUserProcess','AsmAnalyzeTool','AsmUnzip','IsaSetup','lcdebug',
    'UMGR','UMGR64','tvnviewer','WinVncExecute','DownSvrLogs','ReportAsset',
    'AsmPatchAutoRepair','AsmFuncView','AsmFuncView2','AsmGetVideoMemoryX64',
    'AsmGetVideoMemoryWin32','AsmRecordNetCardInfo','AsmFDAllNDx64','AsmFDAllNDWin32',
    'CheckCert','CompareStringByRegular','FindModuleInProcess','ForbidCDRom',
    'GetFingerInfoProcess','InstallActivex','InstallDot1xClient','InsPcap',
    'NATCheck','ProduKey','ViewConfig','AsmQos','AsmGpedit','AsmGpedit64',
    'AsmCDROMOpt','AsmMtpOpt','IsaEnvironmentCheck','IsaDomainIns'
)

if (-not $NoService) {
    L "[1/5] 服务置为禁用并停止"
    foreach ($s in 'Ias','IsaSvcProtectServer') {
        sc.exe config $s start= disabled 2>&1 | Out-Null
        sc.exe stop   $s 2>&1 | Out-Null
        L "  $s -> disabled"
    }
    L "[2/5] 驱动停止并禁用"
    foreach ($d in 'IsdTdi','IsdUsb','IsdFile_ASM','IsdNet') {
        sc.exe stop   $d 2>&1 | Out-Null
        sc.exe config $d start= disabled 2>&1 | Out-Null
        L "  $d -> disabled"
    }
} else {
    L "[1/5] 跳过服务（-NoService）"
}

L "[3/5] 先杀看门狗"
foreach ($p in 'IsaSvcProtectServer','IsaHelp') {
    Get-Process -Name $p -ErrorAction SilentlyContinue | ForEach-Object {
        L "  kill $($_.ProcessName) PID=$($_.Id)"
        Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue
    }
}

L "[4/5] 杀 Ias 宿主 svchost"
$iasPid = (Get-CimInstance Win32_Service -Filter "Name='Ias'" -ErrorAction SilentlyContinue).ProcessId
if ($iasPid -and $iasPid -ne 0) {
    L "  Ias PID=$iasPid"
    taskkill /f /pid $iasPid 2>&1 | Out-Null
} else {
    L "  Ias 未运行"
}

L "[5/5] 三轮清进程"
for ($i = 1; $i -le 3; $i++) {
    $n = 0
    foreach ($p in $procs) {
        Get-Process -Name $p -ErrorAction SilentlyContinue | ForEach-Object {
            Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue; $n++
        }
    }
    L "  pass $i killed=$n"
    Start-Sleep -Milliseconds 800
}

if ($Deep) {
    L "[+] 删除驱动文件与服务"
    foreach ($d in 'IsdTdi','IsdUsb','IsdFile_ASM','IsdNet') { sc.exe delete $d 2>&1 | Out-Null }
    foreach ($f in 'IsdTdi.sys','IsdUsb.sys','IsdNet.sys','IsdFile_ASM.SYS') {
        $p = "C:\Windows\System32\drivers\$f"
        if (Test-Path -LiteralPath $p) {
            attrib -r -s -h $p 2>&1 | Out-Null
            Remove-Item -LiteralPath $p -Force -ErrorAction SilentlyContinue
            L "  del $p"
        }
    }
}

L "=== 残留检查 ==="
$left = Get-Process -Name $procs -ErrorAction SilentlyContinue
if ($left) { $left | Select-Object ProcessName, Id | Format-Table -AutoSize | Out-String | ForEach-Object { L $_ } }
else { L "  无残留进程" }
foreach ($s in 'Ias','IsaSvcProtectServer') {
    $st = (Get-Service -Name $s -ErrorAction SilentlyContinue).Status
    L "  service $s = $st"
}
"=== done ===" | Tee-Object -FilePath $log -Append