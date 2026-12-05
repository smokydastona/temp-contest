@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Inspect_Run_Foodbank_Macro.ps1"
set "exitCode=%ERRORLEVEL%"
pause
exit /b %exitCode%
