@echo off
setlocal enabledelayedexpansion
set LOG=%~dp0kill_ass_temp_log.txt
echo === ASM temp kill (keep services) %DATE% %TIME% === > "%LOG%"

net session >nul 2>&1
if errorlevel 1 (
  echo [FATAL] need Administrator >> "%LOG%"
  echo Run as Administrator.
  goto :eof
)

echo [1/3] kill watchdog >> "%LOG%"
taskkill /f /im IsaSvcProtectServer.exe >> "%LOG%" 2>&1
taskkill /f /im IsaHelp.exe >> "%LOG%" 2>&1

echo [2/3] kill service host (Ias) >> "%LOG%"
for /f "tokens=2 delims=," %%P in ('tasklist /fi "imagename eq svchost.exe" /fo csv /nh') do (
  set "PID=%%~P"
  set "HIT="
  for /f "tokens=1,* delims= " %%A in ('wmic process where "processid=!PID!" get CommandLine /value 2^>nul ^| findstr /i "IsaSvc"') do set "HIT=1"
  if defined HIT (
    echo   kill svchost !PID! >> "%LOG%"
    taskkill /f /pid !PID! >> "%LOG%" 2>&1
  )
)

echo [3/3] kill all agent processes (3 passes) >> "%LOG%"
for /L %%I in (1,1,3) do (
  echo   pass %%I >> "%LOG%"
  for %%P in (
    AssUI_515.exe AssUI_Elec.exe AssUI.exe AssUI_WebKit.exe
    AsmAssistant.exe AsmConsole.exe AsmHtmlDlg.exe EPLiteHelper.exe
    isaproxy.exe isaproxy32.exe LcFileManager.exe LcRemoteActive.exe
    LcfP2PSeedTask.exe IsaSecurityLogonUI.exe IsaCreateUserProcess.exe
    AsmAnalyzeTool.exe AsmUnzip.exe lcdebug.exe UMGR.exe UMGR64.exe
    tvnviewer.exe WinVncExecute.exe DownSvrLogs.exe ReportAsset.exe
    AsmPatchAutoRepair.exe AsmFuncView.exe AsmFuncView2.exe
    CheckCert.exe ForbidCDRom.exe GetFingerInfoProcess.exe
    NATCheck.exe ViewConfig.exe AsmGpedit.exe AsmGpedit64.exe
    IsaEnvironmentCheck.exe IsaDomainIns.exe
  ) do (
    taskkill /f /im %%P >> "%LOG%" 2>&1
  )
  ping -n 3 127.0.0.1 >nul
)

echo === 残留检查 === >> "%LOG%"
tasklist | findstr /i "IsaHelp AssUI IsaSvc isaproxy AsmAssistant LcFileManager LcfP2P" >> "%LOG%" 2>&1
sc query Ias >> "%LOG%" 2>&1

echo === done === >> "%LOG%"
type "%LOG%"
endlocal