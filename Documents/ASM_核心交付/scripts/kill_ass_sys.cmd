@echo off
setlocal
set SCRIPT=%~dp0kill_ass.cmd
set TASK=ASMKillOnce

echo === 注册 SYSTEM 任务 === 
schtasks /create /xml "%~dp0kill_ass_sys.xml" /tn %TASK% /f
if errorlevel 1 (
  echo 注册失败，直接用当前权限运行
  call "%SCRIPT%"
  goto :eof
)

echo === 以 SYSTEM 运行 === 
schtasks /run /tn %TASK%
echo 等待执行...
:wait
ping -n 6 127.0.0.1 >nul
schtasks /query /tn %TASK% /fo list | findstr /i "Status" | findstr /i "Ready" >nul
if errorlevel 1 goto wait

echo === 清理任务 === 
schtasks /delete /tn %TASK% /f
echo === 完成，日志: %~dp0kill_ass_log.txt === 
endlocal