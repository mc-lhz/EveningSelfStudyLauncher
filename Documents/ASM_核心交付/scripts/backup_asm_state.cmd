@echo off
setlocal enabledelayedexpansion
set B=%USERPROFILE%\Documents\ASS_x\asm_state_backup
set S=C:\Windows\SysWOW64\iSagent
if not exist "%B%" mkdir "%B%"
set LOG=%B%\manifest.txt
echo === ASM state backup %DATE% %TIME% === > "%LOG%"

echo [1/5] registry >> "%LOG%"
reg export "HKLM\SOFTWARE\WOW6432Node\ISA" "%B%\isa_reg.reg" /y >> "%LOG%" 2>&1
reg export "HKLM\SYSTEM\CurrentControlSet\Services\Ias" "%B%\svc_ias.reg" /y >> "%LOG%" 2>&1
for %%D in (IsaSvcProtectServer IsdUsb IsdTdi IsdFile_ASM IsdNet) do (
  reg export "HKLM\SYSTEM\CurrentControlSet\Services\%%D" "%B%\svc_%%D.reg" /y >> "%LOG%" 2>&1
)

echo [2/5] small config files >> "%LOG%"
for %%F in (config.xml config.ini DeviceInfo.xml SecurityCheckResult.xml SecurityCheckPolicy.xml SecurityCheckPolicy_Offline.xml RepairSecurityCheckPolicy.xml SPolicy_IdentityAuthPolicy.xml FirewallOption.xml app_server_list.dat assui-token baseconfig.xml GlobalConfig.xml Internal_Config.xml Personality_Config.db Personality_Config.db.xml Personality_Config.db.bak SecCheckConfig.db UsbKeyId.db IpMac.db AssUIConfig.db MergeUsbExcepiton.xml PreAuthCheckNonsupportConfig.xml UAMSpecialConfig.xml RuleLib.xml VirusDataBase.xml VirusDataBaseEx.xml LinuxVirusDataBase.xml ca.crt public_key.pem password.dll SoftInfo.inf CheckItemData.ini InPut.txt OutPut.txt AssLogonFlagFile.txt BreakNetworkFlagFile.txt HardInfoDetect.txt HFLogonFlagFile.txt SetAsmAgentModeFlagFile.txt LogonPc_HiteVision.txt WebAuthConfigTmp WebAuthTypeTmp) do (
  if exist "%S%\%%F" copy /y "%S%\%%F" "%B%\" >> "%LOG%" 2>&1
)
if exist "%S%\DB\AsmAssistant\HostFirewallPolicy.txt" copy /y "%S%\DB\AsmAssistant\HostFirewallPolicy.txt" "%B%\" >> "%LOG%" 2>&1
if exist "%S%\DB\Policy" xcopy /y "%S%\DB\Policy\*.txt" "%B%\" >> "%LOG%" 2>&1
if exist "%S%\app_server_list.dat.bak" copy /y "%S%\app_server_list.dat.bak" "%B%\" >> "%LOG%" 2>&1

echo [2b/5] reference copies from D:\desktop\bundle >> "%LOG%"
if exist "D:\desktop\bundle\config.xml" copy /y "D:\desktop\bundle\config.xml" "%B%\desk_config.xml" >> "%LOG%" 2>&1
if exist "D:\desktop\bundle\app_server_list.dat" copy /y "D:\desktop\bundle\app_server_list.dat" "%B%\desk_app_server_list.dat" >> "%LOG%" 2>&1
if exist "D:\desktop\bundle\DeviceInfo.xml" copy /y "D:\desktop\bundle\DeviceInfo.xml" "%B%\desk_DeviceInfo.xml" >> "%LOG%" 2>&1
if exist "D:\desktop\bundle\SecurityCheckResult.xml" copy /y "D:\desktop\bundle\SecurityCheckResult.xml" "%B%\desk_SecurityCheckResult.xml" >> "%LOG%" 2>&1
if exist "D:\desktop\bundle\FirewallOption.xml" copy /y "D:\desktop\bundle\FirewallOption.xml" "%B%\desk_FirewallOption.xml" >> "%LOG%" 2>&1
if exist "D:\desktop\bundle\IsaAgent.bin" copy /y "D:\desktop\bundle\IsaAgent.bin" "%B%\desk_IsaAgent.bin" >> "%LOG%" 2>&1

echo [3/5] update manifests >> "%LOG%"
if exist "%S%\Update" xcopy /y "%S%\Update\*.xml" "%B%\" >> "%LOG%" 2>&1

echo [4/5] logs >> "%LOG%"
for %%F in (isaproxy.log AsmAssLog.txt) do (
  if exist "%S%\%%F" copy /y "%S%\%%F" "%B%\" >> "%LOG%" 2>&1
)
if exist "%S%\IsaAgent.bin" powershell -NoProfile -Command "Get-Content -LiteralPath '%S%\IsaAgent.bin' -Tail 3000 | Set-Content -LiteralPath '%B%\IsaAgent_tail.txt' -Encoding UTF8" >> "%LOG%" 2>&1
if exist "%S%\IsaAgent.bin.bak" powershell -NoProfile -Command "Get-Content -LiteralPath '%S%\IsaAgent.bin.bak' -Tail 3000 | Set-Content -LiteralPath '%B%\IsaAgent_bak_tail.txt' -Encoding UTF8" >> "%LOG%" 2>&1
if exist "%S%\EPLiteHelper" xcopy /y "%S%\EPLiteHelper\*.log" "%B%\" >> "%LOG%" 2>&1

echo [5/5] live snapshot >> "%LOG%"
ipconfig /all > "%B%\ipconfig.txt" 2>&1
tasklist /v > "%B%\tasklist.txt" 2>&1
sc query Ias > "%B%\svc_ias.txt" 2>&1
for %%D in (IsaSvcProtectServer IsdUsb IsdTdi IsdFile_ASM IsdNet) do sc query %%D > "%B%\svc_%%D.txt" 2>&1
netstat -ano > "%B%\netstat.txt" 2>&1
if exist "C:\Windows\system32\ID.txt" copy /y "C:\Windows\system32\ID.txt" "%B%\" >> "%LOG%" 2>&1

echo UNINSTALL_CODE=83d912c3cbb5c42b0fd8875d06d337d4 > "%B%\UNINSTALL_CODE.txt"
echo UNIVERSAL_CODE=83d912c3cbb5c42b0fd8875d06d337d4 >> "%B%\UNINSTALL_CODE.txt"
echo CRYPTKEY=asmkey >> "%B%\UNINSTALL_CODE.txt"
echo RADIUSKEY=msackey >> "%B%\UNINSTALL_CODE.txt"

echo === done === >> "%LOG%"
dir "%B%" >> "%LOG%"
echo.
echo Backup dir: %B%
powershell -NoProfile -Command "'{0:N1} MB / {1} files' -f ((Get-ChildItem -LiteralPath '%B%' -Recurse -File | Measure-Object Length -Sum).Sum/1MB), (Get-ChildItem -LiteralPath '%B%' -Recurse -File).Count"
endlocal