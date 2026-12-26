@echo off
REM Double-click this file to run the timesheet extractor.
REM -ExecutionPolicy Bypass applies to this run only and lets the script run even if it
REM was downloaded or copied from another computer. Nothing is installed.
REM
REM Everything after "setlocal" stays on ONE line on purpose: cmd.exe reads a .cmd file line by
REM line while it runs, so when the program updates this file, the next line would be read
REM from the new file at the wrong place. A single line is read once, up to "exit /b".
setlocal
set "PS=powershell.exe"
where pwsh.exe >nul 2>nul && set "PS=pwsh.exe"
%PS% -NoProfile -ExecutionPolicy Bypass -File "%~dp0Start-Extractor.ps1" %* & echo. & pause & exit /b
