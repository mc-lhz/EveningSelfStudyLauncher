@echo off
setlocal enabledelayedexpansion
set D=C:\Users\admin\Documents\ASS_x\deployer
set DEST=C:\Windows\SysWOW64\IsAgent
set LOG=%~dp0install_deployer.log
echo === Deployer install %DATE% %TIME% === > "%LOG%"

net session >nul 2>&1
if errorlevel 1 (
  echo [FATAL] Run as Administrator >> "%LOG%"
  echo Run as Administrator.
  goto :eof
)

echo [1/6] extract Deployer.zip >> "%LOG%"
if not exist "%D%\x\AgentSetup.exe" (
  "D:\desktop\bundle\7z.exe" x -y "-o%D%\x" "%D%\Deployer.zip" >> "%LOG%" 2>&1
)

echo [2/6] run AgentSetup (SetupMode=Normal) >> "%LOG%"
set SetupMode=Normal
pushd "%D%\x"
AgentSetup.exe -Setup >> "%LOG%" 2>&1
popd
ping -n 8 127.0.0.1 >nul

echo [3/6] verify dir >> "%LOG%"
if exist "%DEST%\IsaHelp.exe" (echo   DIR_OK) else (echo   DIR_FAIL) >> "%LOG%"

echo [4/6] register service Ias >> "%LOG%"
sc query Ias >nul 2>&1
if errorlevel 1 (
  sc create Ias type= share start= auto error= normal binPath= "C:\Windows\SysWOW64\svchost.exe -k netsvcs" >> "%LOG%" 2>&1
  reg add "HKLM\SYSTEM\CurrentControlSet\Services\Ias\Parameters" /v ServiceDll /t REG_EXPAND_SZ /d "%DEST%\IsaSvc.dll" /f >> "%LOG%" 2>&1
)

echo [5/6] Setup.bat Normal >> "%LOG%"
if exist "%DEST%\Setup.bat" (
  set SetupMode=Normal
  call "%DEST%\Setup.bat" >> "%LOG%" 2>&1
) else (
  echo   no Setup.bat >> "%LOG%"
)

echo [6/6] start + verify >> "%LOG%"
sc start Ias >> "%LOG%" 2>&1
ping -n 8 127.0.0.1 >nul
sc query Ias >> "%LOG%" 2>&1
tasklist | findstr /i "IsaHelp AssUI isaproxy" >> "%LOG%" 2>&1
netstat -ano | findstr :36600 >> "%LOG%" 2>&1
dir "%DEST%\IsaAgent.bin" >> "%LOG%" 2>&1

echo === done === >> "%LOG%"
type "%LOG%"
endlocal