@echo off
REM Double-click this file to run the timesheet extractor.
REM -ExecutionPolicy Bypass applies to this run only and lets the script run even if it
REM was downloaded or copied from another computer. Nothing is installed.
setlocal
set "PS=powershell.exe"
where pwsh.exe >nul 2>nul && set "PS=pwsh.exe"
%PS% -NoProfile -ExecutionPolicy Bypass -File "%~dp0Start-Extractor.ps1" %*
echo.
pause
