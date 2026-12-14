@echo off
setlocal enabledelayedexpansion
set S=C:\Program Files (x86)\360\360safe
set OUT=C:\fake360_full.txt
if exist "%OUT%" del /q "%OUT%"

echo === 1. 目录 === > "%OUT%"
if not exist "%S%" mkdir "%S%"
if exist "%S%" (echo DIR_OK) else (echo DIR_FAIL) >> "%OUT%"

echo === 2. 空壳进程文件 === >> "%OUT%"
for %%F in (360safe.exe 360sd.exe ZhuDongFangYu.exe) do (
  if not exist "%S%\%%F" copy /y C:\Windows\System32\cmd.exe "%S%\%%F" >nul 2>&1
  if exist "%S%\%%F" (echo %%F_OK) else (echo %%F_FAIL) >> "%OUT%"
)

echo === 3. 库日期 INI (关键) === >> "%OUT%"
> "%S%\SDVersion.dll" echo [SDVersion.dll]
>> "%S%\SDVersion.dll" echo WDBDate=%DATE:~0,4%-%DATE:~5,2%-%DATE:~8,2%
type "%S%\SDVersion.dll" >> "%OUT%" 2>&1

echo === 4. 程序版本注册表 === >> "%OUT%"
reg add "HKLM\SOFTWARE\360SD" /v ver /t REG_SZ /d 10.0.0.7586 /f >> "%OUT%" 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\360SD" /v ver /t REG_SZ /d 10.0.0.7586 /f >> "%OUT%" 2>&1

echo === 5. App Paths === >> "%OUT%"
reg add "HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\360safe.exe" /ve /t REG_SZ /d "%S%\360safe.exe" /f >> "%OUT%" 2>&1
reg add "HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\360safe.exe" /v Path /t REG_SZ /d "%S%" /f >> "%OUT%" 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\360safe.exe" /ve /t REG_SZ /d "%S%\360safe.exe" /f >> "%OUT%" 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\360safe.exe" /v Path /t REG_SZ /d "%S%" /f >> "%OUT%" 2>&1

echo === 6. 服务 === >> "%OUT%"
sc query 360sd >nul 2>&1
if errorlevel 1 (
  sc create 360sd binPath= "\"%S%\360sd.exe\"" start= auto >> "%OUT%" 2>&1
) else (
  sc config 360sd binPath= "\"%S%\360sd.exe\"" >> "%OUT%" 2>&1
)
sc start 360sd >> "%OUT%" 2>&1

echo === 7. 进程常驻 === >> "%OUT%"
tasklist /fi "imagename eq 360safe.exe" | findstr /i 360safe >nul 2>&1
if errorlevel 1 start "" /min "%S%\360safe.exe" /c "ping -t 127.0.0.1 >nul"
tasklist /fi "imagename eq 360sd.exe" | findstr /i 360sd >nul 2>&1
if errorlevel 1 start "" /min "%S%\360sd.exe" /c "ping -t 127.0.0.1 >nul"
tasklist /fi "imagename eq ZhuDongFangYu.exe" | findstr /i ZhuDongFangYu >nul 2>&1
if errorlevel 1 start "" /min "%S%\ZhuDongFangYu.exe" /c "ping -t 127.0.0.1 >nul"
ping -n 3 127.0.0.1 >nul

echo === 8. 刷新目录时间（第2级fallback） === >> "%OUT%"
echo x > "%S%\_t.tmp" 2>nul
del /f /q "%S%\_t.tmp" 2>nul

echo === 9. 六项自检 === >> "%OUT%"
echo --- 1 目录 --- >> "%OUT%"
dir /b "%S%" >> "%OUT%" 2>&1
echo --- 2 版本 --- >> "%OUT%"
reg query "HKLM\SOFTWARE\WOW6432Node\360SD" /v ver >> "%OUT%" 2>&1
echo --- 3 库日期 --- >> "%OUT%"
type "%S%\SDVersion.dll" >> "%OUT%" 2>&1
echo --- 4 服务 --- >> "%OUT%"
sc query 360sd >> "%OUT%" 2>&1
echo --- 5 进程 --- >> "%OUT%"
tasklist | findstr /i "360safe 360sd" >> "%OUT%" 2>&1
echo --- 6 主动防御 --- >> "%OUT%"
tasklist | findstr /i ZhuDongFangYu >> "%OUT%" 2>&1
echo --- App Paths --- >> "%OUT%"
reg query "HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\360safe.exe" >> "%OUT%" 2>&1

echo === DONE === >> "%OUT%"
exit /b 0