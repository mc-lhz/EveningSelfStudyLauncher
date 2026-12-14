@echo off
setlocal
set OUT=C:\t3s.txt
set K=HKLM\SOFTWARE\WOW6432Node\360Safe\360EntSecurity
if exist "%OUT%" del /q "%OUT%"
echo === WHOAMI === > "%OUT%"
whoami >> "%OUT%" 2>&1
echo === BEFORE === >> "%OUT%"
reg query "%K%" /v UnPassEncrypt >> "%OUT%" 2>&1
reg query "%K%" /v UnPassFix >> "%OUT%" 2>&1
reg query "%K%" /v UnPassDyn >> "%OUT%" 2>&1

echo === SET type=3 === >> "%OUT%"
reg add "%K%" /v UnPassEncrypt /t REG_DWORD /d 3 /f >> "%OUT%" 2>&1
reg add "%K%" /v UnPassFix /t REG_DWORD /d 1 /f >> "%OUT%" 2>&1
reg add "%K%" /v UnPassDyn /t REG_DWORD /d 0 /f >> "%OUT%" 2>&1
reg add "%K%" /v QuitPassEncrypt /t REG_DWORD /d 3 /f >> "%OUT%" 2>&1
reg add "%K%" /v QuitPassFix /t REG_DWORD /d 1 /f >> "%OUT%" 2>&1
reg add "%K%" /v QuitPassDyn /t REG_DWORD /d 0 /f >> "%OUT%" 2>&1

echo === RESTART === >> "%OUT%"
sc stop eppservice >> "%OUT%" 2>&1
ping -n 4 127.0.0.1 >nul
sc start eppservice >> "%OUT%" 2>&1
ping -n 4 127.0.0.1 >nul

echo === AFTER === >> "%OUT%"
reg query "%K%" /v UnPassEncrypt >> "%OUT%" 2>&1
reg query "%K%" /v UnPassFix >> "%OUT%" 2>&1
reg query "%K%" /v UnPassDyn >> "%OUT%" 2>&1
reg query "%K%" /v QuitPassEncrypt >> "%OUT%" 2>&1
sc query eppservice | findstr /i STATE >> "%OUT%" 2>&1
echo === DONE === >> "%OUT%"
exit /b 0