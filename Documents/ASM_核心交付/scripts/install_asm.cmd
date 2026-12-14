@echo off
setlocal enabledelayedexpansion
set DEST=C:\Windows\SysWOW64\iSagent
set SRC=D:\desktop\bundle
set DRV=C:\Users\admin\Documents\ASS_x\drv
set LOG=%~dp0install_asm.log
echo === ASM install %DATE% %TIME% === > "%LOG%"

net session >nul 2>&1
if errorlevel 1 (
  echo [FATAL] Run as Administrator >> "%LOG%"
  echo Run as Administrator.
  goto :eof
)

echo [1/7] copy runtime tree >> "%LOG%"
if not exist "%DEST%" mkdir "%DEST%"
if exist "%SRC%\IsaAgent.bin" (
  xcopy /y /e /i /q "%SRC%\*" "%DEST%\" >> "%LOG%" 2>&1
  echo   copied from bundle >> "%LOG%"
) else (
  echo   [WARN] bundle not found, use update packages >> "%LOG%"
)

echo [2/7] register service Ias >> "%LOG%"
sc create Ias type= share start= auto error= normal binPath= "C:\Windows\SysWOW64\svchost.exe -k netsvcs" >> "%LOG%" 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\Microsoft\Windows NT\CurrentVersion\Svchost" /v netsvcs /t REG_MULTI_SZ /d "Ias" /f >> "%LOG%" 2>&1
reg add "HKLM\SYSTEM\CurrentControlSet\Services\Ias\Parameters" /v ServiceDll /t REG_EXPAND_SZ /d "%DEST%\IsaSvc.dll" /f >> "%LOG%" 2>&1

echo [3/7] install drivers >> "%LOG%"
for %%F in (%DRV%\x86_*.sys) do (
  echo   copy %%~nxF >> "%LOG%"
  copy /y "%%F" "C:\Windows\System32\drivers\" >> "%LOG%" 2>&1
)
for %%F in (%DRV%\x64_*.sys) do (
  copy /y "%%F" "C:\Windows\System32\drivers\" >> "%LOG%" 2>&1
)

echo [4/7] registry ISA >> "%LOG%"
reg add "HKLM\SOFTWARE\WOW6432Node\ISA" /v IsaSvc /t REG_SZ /d "Ias" /f >> "%LOG%" 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\ISA" /v ListenAtLocalIp /t REG_DWORD /d 0 /f >> "%LOG%" 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\ISA\DB" /v ServerIP /t REG_SZ /d "10.110.125.20" /f >> "%LOG%" 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\ISA\DB" /v WebPort /t REG_SZ /d "80" /f >> "%LOG%" 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\ISA\DB" /v WebProtocol /t REG_SZ /d "http" /f >> "%LOG%" 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\ISA\DB" /v ServerPort /t REG_DWORD /d 37527 /f >> "%LOG%" 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\ISA\DB" /v SPAPort /t REG_DWORD /d 17442 /f >> "%LOG%" 2>&1

echo [5/7] firewall rules (Setup.bat Normal) >> "%LOG%"
netsh advfirewall firewall add rule name="ASM 6000 Ass" dir=out program="%DEST%\IsaHelp.exe" action=allow >> "%LOG%" 2>&1
netsh advfirewall firewall add rule name="ASM 6000 Ass" dir=in program="%DEST%\IsaHelp.exe" action=allow >> "%LOG%" 2>&1
netsh advfirewall firewall add rule name="ASM 6000 Ass Server" protocol=TCP dir=out localport=36600 action=allow >> "%LOG%" 2>&1
netsh advfirewall firewall add rule name="ASM 6000 Ass Server" protocol=TCP dir=in localport=36600 action=allow >> "%LOG%" 2>&1
netsh advfirewall firewall add rule name="ISAPROXY" dir=out program="%DEST%\isaproxy.exe" action=allow >> "%LOG%" 2>&1
netsh advfirewall firewall add rule name="ISAPROXY" dir=in program="%DEST%\isaproxy.exe" action=allow >> "%LOG%" 2>&1

echo [6/7] start service >> "%LOG%"
sc start Ias >> "%LOG%" 2>&1
ping -n 6 127.0.0.1 >nul

echo [7/7] verify >> "%LOG%"
sc query Ias >> "%LOG%" 2>&1
tasklist | findstr /i "IsaHelp AssUI isaproxy" >> "%LOG%" 2>&1
netstat -ano | findstr :36600 >> "%LOG%" 2>&1

echo === done === >> "%LOG%"
type "%LOG%"
endlocal