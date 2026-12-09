@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"

rem Daily 9am unattended wrapper: calls the FULL 一键更新并预测.bat so that
rem Excel opens and refreshes Wind data (this is where new data comes from).
rem SCHEDULED=1 tells the child bat to skip its trailing "pause".
rem Publish to fixed links is done by the WorkBuddy scheduled task afterwards.

set "SCHEDULED=1"
set "LOG=%~dp0server_logs\daily_update.log"
if not exist "%~dp0server_logs" mkdir "%~dp0server_logs"

echo === Daily 9am full update start === >> "%LOG%"
call "%~dp0一键更新并预测.bat" >> "%LOG%" 2>&1
set "RC=!ERRORLEVEL!"
echo Full update exit code !RC! >> "%LOG%"
echo === End, waiting for WorkBuddy publish task === >> "%LOG%"

exit /b !RC!
