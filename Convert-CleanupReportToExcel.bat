@echo off
setlocal EnableExtensions
cd /d "%~dp0"

set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "PS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"

if "%~1"=="" goto Pick

set "ERR=0"
:NextArg
if "%~1"=="" goto Finish
"%PS%" -NoProfile -Sta -ExecutionPolicy Bypass -File "%~dp0Convert-CleanupReportToExcel.ps1" -InputFile "%~1"
if errorlevel 1 set "ERR=1"
shift
goto NextArg

:Pick
"%PS%" -NoProfile -Sta -ExecutionPolicy Bypass -File "%~dp0Convert-CleanupReportToExcel.ps1" -PickFile
set "ERR=%ERRORLEVEL%"

:Finish
echo.
if /I not "%NO_PAUSE%"=="1" pause
exit /b %ERR%
