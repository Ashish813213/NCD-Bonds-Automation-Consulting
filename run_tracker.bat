@echo off
rem ============================================================================
rem  NCD Bond Tracker - run with logging
rem    Double-click this file, or run:  run_tracker.bat
rem    Extra options are passed to the script, e.g.:  run_tracker.bat --login wint
rem
rem  Each run writes   logs\run_YYYY-MM-DD_HH-MM-SS.log   (full output of that run)
rem  and appends one line to   logs\run_history.log   (date, time, OK/FAILED, log file)
rem  Logs older than 60 days are deleted automatically.
rem ============================================================================
setlocal
cd /d "%~dp0"
if not exist logs mkdir logs
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1

set "PYEXE=C:\Users\ERCA\AppData\Local\Python\pythoncore-3.14-64\python.exe"
if not exist "%PYEXE%" set "PYEXE=python"

for /f %%i in ('powershell -NoProfile -Command "Get-Date -Format yyyy-MM-dd_HH-mm-ss"') do set "TS=%%i"
set "LOG=logs\run_%TS%.log"

echo NCD Bond Tracker - run started %TS%
echo Log file: %~dp0%LOG%
echo.

rem Run the tracker; show output on screen AND write it (UTF-8) to the log file
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "[Console]::OutputEncoding = [Text.Encoding]::UTF8; $log = '%LOG%';" ^
  "Add-Content -LiteralPath $log -Value ('===== started ' + (Get-Date)) -Encoding UTF8;" ^
  "& cmd /c '%PYEXE% -u ncd_tracker.py %* 2>&1' | ForEach-Object { $_; Add-Content -LiteralPath $log -Value $_ -Encoding UTF8 };" ^
  "$code = $LASTEXITCODE; Add-Content -LiteralPath $log -Value ('===== finished ' + (Get-Date) + '  exit code ' + $code) -Encoding UTF8;" ^
  "exit $code"
set "RC=%ERRORLEVEL%"

if "%RC%"=="0" (set "RESULT=OK") else (set "RESULT=FAILED (exit code %RC%)")
echo %TS%  %RESULT%  %LOG%>> logs\run_history.log

rem keep 60 days of logs
forfiles /p logs /m run_2*.log /d -60 /c "cmd /c del @path" >nul 2>&1

echo.
echo Run %RESULT%.  Log: %LOG%
echo Reports folder: %~dp0reports
rem pause only when started by double-click (the scheduled task sets NCD_NOPAUSE=1)
if not defined NCD_NOPAUSE pause
endlocal & exit /b %RC%
