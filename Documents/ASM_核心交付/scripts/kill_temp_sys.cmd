@echo off
setlocal enabledelayedexpansion
set LOG=C:\Windows\Temp\kt.log
echo === TEMP KILL (keep services) %DATE% %TIME% === > "%LOG%"
whoami >> "%LOG%" 2>&1

echo [0] record start types (should stay AUTO) >> "%LOG%"
for %%S in (Ias IsaSvcProtectServer) do sc qc %%S | findstr /i "START_TYPE" >> "%LOG%" 2>&1

echo [1] kill Ias host >> "%LOG%"
for /f "tokens=3" %%P in ('sc queryex Ias ^| findstr /i "PID"') do (
  echo   Ias PID=%%P >> "%LOG%"
  taskkill /f /pid %%P >> "%LOG%" 2>&1
)

echo [2] kill watchdog + ui >> "%LOG%"
for %%P in (IsaSvcProtectServer.exe IsaHelp.exe AssUI_Elec.exe AssUI_515.exe isaproxy.exe LcfP2PSeedTask.exe) do (
  taskkill /f /im %%P >> "%LOG%" 2>&1
)

echo [3] immediate check >> "%LOG%"
tasklist | findstr /i "IsaHelp IsaSvc AssUI isaproxy LcfP2P" >> "%LOG%" 2>&1
echo === done %TIME% === >> "%LOG%"
exit /b 0