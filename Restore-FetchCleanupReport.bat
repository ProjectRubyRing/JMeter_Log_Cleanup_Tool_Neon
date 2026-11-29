@echo off
setlocal EnableExtensions
cd /d "%~dp0"

set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "PS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"

if "%~1"=="" goto FromClipboard

"%PS%" -NoProfile -Sta -ExecutionPolicy Bypass -File "%~dp0Restore-FetchCleanupReport.ps1" -SourceFile "%~1"
set "ERR=%ERRORLEVEL%"
goto Finish

:FromClipboard
"%PS%" -NoProfile -Sta -ExecutionPolicy Bypass -File "%~dp0Restore-FetchCleanupReport.ps1" -FromClipboard
set "ERR=%ERRORLEVEL%"

:Finish
echo.
if /I not "%NO_PAUSE%"=="1" pause
exit /b %ERR%
