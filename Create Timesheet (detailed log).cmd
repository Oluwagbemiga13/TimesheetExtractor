@echo off
REM Same as "Create Timesheet.cmd", but logs every step (DEBUG level) to the console and to the log file in the logs folder.
REM -ExecutionPolicy Bypass applies to this run only and lets the script run even if it
REM was downloaded or copied from another computer. Nothing is installed.
REM The last line stays one line on purpose, see "Create Timesheet.cmd".
setlocal
set "PS=powershell.exe"
where pwsh.exe >nul 2>nul && set "PS=pwsh.exe"
%PS% -NoProfile -ExecutionPolicy Bypass -File "%~dp0Start-Extractor.ps1" -DebugLog %* & echo. & pause & exit /b
