@echo off
rem ===========================================================================
rem  CloudWatch metrics CSV -> Excel chart converter (launcher)
rem
rem  How to use:
rem    - Drag and drop a folder (or CSV files) onto this file, or
rem    - Double-click this file and choose the folder in the dialog.
rem
rem  Options: put PowerShell parameters in OPTIONS below (see README.md).
rem    Example:  set "OPTIONS=-TimeZone UTC -ChartsPerRow 3 -YAxisMin 0"
rem ===========================================================================
setlocal EnableExtensions DisableDelayedExpansion
set "OPTIONS="

set "SCRIPT=%~dp0CloudWatchCsvToExcel.ps1"

rem Explorer does not quote a dropped path that has no spaces. cmd.exe then cuts
rem a path such as C:\R&D\cpu.csv at the "&", and %* holds only the first half.
rem In that case take the arguments from the original command line instead.
rem ("&" with a space next to it is a command separator typed by the caller.)
setlocal EnableDelayedExpansion
set "RAW=!cmdcmdline!"
set "ARGS=!RAW:*%~nx0" =!"
if "!ARGS!"=="!RAW!" goto normal
set "ARGS=!ARGS:~0,-1!"
if "!ARGS:&=!"=="!ARGS!" goto normal
if not "!ARGS:& =!"=="!ARGS!" goto normal
if not "!ARGS: &=!"=="!ARGS!" goto normal

powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "!SCRIPT!" !OPTIONS! !ARGS!
set "RC=!ERRORLEVEL!"
if not "!RC!"=="0" (
    echo.
    pause
)
rem Leave cmd.exe itself, so that it does not try to run the rest of the path.
exit !RC!

:normal
endlocal
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%SCRIPT%" %OPTIONS% %*
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" (
    echo.
    pause
)
endlocal & exit /b %RC%
