@echo off
setlocal enabledelayedexpansion
set SELF=%~f0
set TDIR=C:\Windows\Temp
set TCOPY=%TDIR%\k_sys.cmd
set TASK=ASMKillSys

rem ===== 若已是 SYSTEM，直接执行主体 =====
for /f "delims=" %%U in ('whoami 2^>nul') do set "WHO=%%U"
if /i "%WHO%"=="nt authority\system" goto :sysmain

echo === SYSTEM kill launcher ===
if not exist "%TDIR%" mkdir "%TDIR%"
copy /y "%SELF%" "%TCOPY%" >nul

schtasks /create /tn %TASK% /tr "cmd /c %TCOPY%" /sc once /st 00:00 /ru SYSTEM /rl HIGHEST /f >nul 2>&1
if errorlevel 1 (
  echo [WARN] schtasks 注册失败
  goto :end
)
schtasks /run /tn %TASK% >nul 2>&1
for /L %%I in (1,1,12) do (
  ping -n 6 127.0.0.1 >nul
  schtasks /query /tn %TASK% /fo list 2>nul | findstr /i "Ready" >nul && goto :cleanup
)
:cleanup
schtasks /delete /tn %TASK% /f >nul 2>&1
:end
echo.
echo 完成。日志: %TDIR%\k_sys.log
echo 若仍有残留：禁用服务+驱动后重启
echo   sc config Ias start= disabled
echo   sc config IsaSvcProtectServer start= disabled
echo   for %%D in (IsdTdi IsdUsb IsdFile_ASM IsdNet) do sc config %%D start= disabled
echo   shutdown /r /t 0
endlocal
exit /b 0

:sysmain
set LOG=%TDIR%\k_sys.log
echo === SYSTEM kill %DATE% %TIME% === > "%LOG%"
whoami >> "%LOG%" 2>&1

echo [1] disable+stop services >> "%LOG%"
sc config Ias start= disabled >> "%LOG%" 2>&1
sc stop Ias >> "%LOG%" 2>&1
sc config IsaSvcProtectServer start= disabled >> "%LOG%" 2>&1
sc stop IsaSvcProtectServer >> "%LOG%" 2>&1

echo [2] stop drivers >> "%LOG%"
for %%D in (IsdTdi IsdUsb IsdFile_ASM IsdNet) do (
  sc stop %%D >> "%LOG%" 2>&1
  sc config %%D start= disabled >> "%LOG%" 2>&1
)

echo [3] kill by image name >> "%LOG%"
for %%P in (
  IsaSvcProtectServer.exe IsaHelp.exe AssUI_515.exe AssUI_Elec.exe AssUI.exe
  AssUI_WebKit.exe AsmAssistant.exe AsmConsole.exe AsmHtmlDlg.exe EPLiteHelper.exe
  isaproxy.exe isaproxy32.exe LcFileManager.exe LcRemoteActive.exe LcfP2PSeedTask.exe
  IsaSecurityLogonUI.exe IsaCreateUserProcess.exe lcdebug.exe UMGR.exe UMGR64.exe
  tvnviewer.exe WinVncExecute.exe DownSvrLogs.exe ReportAsset.exe
  AsmPatchAutoRepair.exe AsmFuncView.exe AsmFuncView2.exe CheckCert.exe
  ForbidCDRom.exe GetFingerInfoProcess.exe NATCheck.exe ViewConfig.exe
  AsmGpedit.exe AsmGpedit64.exe IsaEnvironmentCheck.exe IsaDomainIns.exe
) do taskkill /f /im %%P >> "%LOG%" 2>&1

echo [4] kill Ias svchost >> "%LOG%"
for /f "tokens=2 delims=," %%P in ('tasklist /fi "imagename eq svchost.exe" /fo csv /nh') do (
  set "PID=%%~P"
  set "HIT="
  for /f "tokens=1,* delims= " %%A in ('wmic process where "processid=!PID!" get CommandLine /value 2^>nul ^| findstr /i "IsaSvc"') do set "HIT=1"
  if defined HIT taskkill /f /pid !PID! >> "%LOG%" 2>&1
)

echo [5] verify >> "%LOG%"
tasklist | findstr /i "IsaHelp AssUI IsaSvc isaproxy AsmAssistant LcfP2P" >> "%LOG%" 2>&1
sc query Ias >> "%LOG%" 2>&1
echo === done === >> "%LOG%"
exit /b 0