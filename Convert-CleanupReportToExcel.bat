@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "SCRIPT_DIR=%~dp0"

set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "PS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"

set "HEADLESS=0"
if /I "%NO_DIALOG%"=="1" set "HEADLESS=1"
if /I "%~1"=="-NoDialog" (
    set "HEADLESS=1"
    shift
) else if /I "%~1"=="--no-dialog" (
    set "HEADLESS=1"
    shift
)

if "%HEADLESS%"=="1" goto CheckHeadless
if "%~1"=="" goto OpenDialog

set "ERR=0"
set "ANY_OK=0"
:NextDialogArg
if "%~1"=="" goto FinishDialogList
"%PS%" -NoProfile -Sta -ExecutionPolicy Bypass -File "%SCRIPT_DIR%Convert-CleanupReportToExcel.ps1" -ShowDialog -InputFile:"%~1"
set "RC=%ERRORLEVEL%"
if "%RC%"=="0" (
    set "ANY_OK=1"
) else if not "%RC%"=="2" (
    set "ERR=1"
)
shift
goto NextDialogArg

:FinishDialogList
if "%ERR%"=="0" if "%ANY_OK%"=="0" set "ERR=2"
goto FinishDialog

:CheckHeadless
if "%~1"=="" goto HeadlessUsage

set "ERR=0"
:NextArg
if "%~1"=="" goto FinishHeadless
"%PS%" -NoProfile -Sta -ExecutionPolicy Bypass -File "%SCRIPT_DIR%Convert-CleanupReportToExcel.ps1" -InputFile:"%~1"
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" set "ERR=1"
shift
goto NextArg

:HeadlessUsage
"%PS%" -NoProfile -Sta -ExecutionPolicy Bypass -File "%SCRIPT_DIR%Convert-CleanupReportToExcel.ps1"
set "ERR=%ERRORLEVEL%"
goto FinishHeadless

:OpenDialog
"%PS%" -NoProfile -Sta -ExecutionPolicy Bypass -File "%SCRIPT_DIR%Convert-CleanupReportToExcel.ps1" -ShowDialog
set "ERR=%ERRORLEVEL%"

:FinishDialog
if not "%ERR%"=="0" if not "%ERR%"=="2" (
    echo.
    if /I not "%NO_PAUSE%"=="1" pause
)
exit /b %ERR%

:FinishHeadless
echo.
if /I not "%NO_PAUSE%"=="1" pause
exit /b %ERR%
