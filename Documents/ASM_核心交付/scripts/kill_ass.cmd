@echo off
setlocal enabledelayedexpansion
set LOG=%~dp0kill_ass_log.txt
echo === ASM force kill %DATE% %TIME% === > "%LOG%"

net session >nul 2>&1
if errorlevel 1 (
  echo [FATAL] need Administrator >> "%LOG%"
  echo Run as Administrator.
  goto :eof
)

echo [1/7] disable services >> "%LOG%"
for %%S in (Ias IsaSvcProtectServer) do (
  sc config %%S start= disabled >> "%LOG%" 2>&1
  sc stop %%S >> "%LOG%" 2>&1
)

echo [2/7] stop drivers >> "%LOG%"
for %%D in (IsdTdi IsdUsb IsdFile_ASM IsdNet) do (
  sc stop %%D >> "%LOG%" 2>&1
  sc config %%D start= disabled >> "%LOG%" 2>&1
)

echo [3/7] kill watchdog first >> "%LOG%"
for %%P in (IsaSvcProtectServer.exe LcfProcessWarden.dll LcfDebugHelp.dll) do (
  taskkill /f /im %%P >> "%LOG%" 2>&1
)

echo [4/7] kill service host >> "%LOG%"
for /f "tokens=2 delims=," %%P in ('tasklist /fi "imagename eq svchost.exe" /fo csv /nh') do (
  set "PID=%%~P"
  set "HIT="
  for /f "tokens=1,* delims= " %%A in ('wmic process where "processid=!PID!" get CommandLine /value 2^>nul ^| findstr /i "IsaSvc"') do set "HIT=1"
  if defined HIT (
    echo   kill svchost !PID! >> "%LOG%"
    taskkill /f /pid !PID! >> "%LOG%" 2>&1
  )
)

echo [5/7] kill all agent processes (3 passes) >> "%LOG%"
for /L %%I in (1,1,3) do (
  echo   pass %%I >> "%LOG%"
  for %%P in (
    IsaHelp.exe AssUI_515.exe AssUI_Elec.exe AssUI.exe AssUI_WebKit.exe
    AsmAssistant.exe AsmConsole.exe AsmHtmlDlg.exe EPLiteHelper.exe
    isaproxy.exe isaproxy32.exe LcFileManager.exe LcRemoteActive.exe
    LcfP2PSeedTask.exe IsaSecurityLogonUI.exe IsaCreateUserProcess.exe
    AsmAnalyzeTool.exe AsmUnzip.exe IsaSetup.exe lcdebug.exe
    UMGR.exe UMGR64.exe tvnviewer.exe WinVncExecute.exe DownSvrLogs.exe
    ReportAsset.exe AsmPatchAutoRepair.exe AsmFuncView.exe AsmFuncView2.exe
    AsmGetVideoMemoryX64.exe AsmGetVideoMemoryWin32.exe
    AsmRecordNetCardInfo.exe AsmFDAllNDx64.exe AsmFDAllNDWin32.exe
    CheckCert.exe CompareStringByRegular.exe FindModuleInProcess.exe
    ForbidCDRom.exe GetFingerInfoProcess.exe InstallActivex.exe
    InstallDot1xClient.exe InsPcap.exe NATCheck.exe ProduKey.exe
    ViewConfig.exe AsmQos.exe AsmGpedit.exe AsmGpedit64.exe
    AsmCDROMOpt.exe AsmMtpOpt.exe IsaEnvironmentCheck.exe
    IsaDomainIns.exe LcRemoteActive.exe
  ) do (
    taskkill /f /im %%P >> "%LOG%" 2>&1
  )
  ping -n 3 127.0.0.1 >nul
)

echo [6/7] remove driver files & services >> "%LOG%"
for %%D in (IsdTdi IsdUsb IsdFile_ASM IsdNet) do (
  sc delete %%D >> "%LOG%" 2>&1
)
for %%F in (
  "C:\Windows\System32\drivers\IsdTdi.sys"
  "C:\Windows\System32\drivers\IsdUsb.sys"
  "C:\Windows\System32\drivers\IsdNet.sys"
  "C:\Windows\System32\drivers\IsdFile_ASM.SYS"
) do (
  if exist %%F (
    attrib -r -s -h %%F >nul 2>&1
    del /f /q %%F >> "%LOG%" 2>&1
  )
)

echo [7/7] verify >> "%LOG%"
tasklist | findstr /i "IsaHelp AssUI IsaSvc isaproxy AsmAssistant LcFileManager LcfP2P" >> "%LOG%" 2>&1
sc query Ias >> "%LOG%" 2>&1
for %%D in (IsdTdi IsdUsb IsdFile_ASM IsdNet) do sc query %%D >> "%LOG%" 2>&1

echo === done === >> "%LOG%"
type "%LOG%"
endlocal