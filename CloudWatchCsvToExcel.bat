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
setlocal
set "OPTIONS="

powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0CloudWatchCsvToExcel.ps1" %* %OPTIONS%
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" (
    echo.
    pause
)
endlocal & exit /b %RC%
