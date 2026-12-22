@echo off
REM ============================================================
REM  Daily Recon File Updater
REM  Double-click this file to run all three forecasting reports.
REM
REM  To run a single report, call this script with one of:
REM    run_daily_refresh.bat house_brand_forecasting
REM    run_daily_refresh.bat accessory_forecasting
REM    run_daily_refresh.bat device_forecasting
REM
REM  Requirements:
REM    pip install -r requirements.txt
REM ============================================================

setlocal
REM This file lives in scheduler\; the repo root is one level up.
set ROOT=%~dp0..\
set PYTHON=python

REM Try py launcher first (standard Windows Python install)
where py >nul 2>&1
if %ERRORLEVEL%==0 set PYTHON=py

echo.
echo Daily Recon File Updater
echo Run date: %DATE%
echo.

if "%~1"=="" (
    %PYTHON% "%ROOT%pipeline\run_daily_refresh.py"
) else (
    %PYTHON% "%ROOT%pipeline\run_daily_refresh.py" %*
)

set EXIT_CODE=%ERRORLEVEL%

if %EXIT_CODE% NEQ 0 (
    echo.
    echo One or more reports had issues. Check the summary in:
    echo %ROOT%summaries\
    echo.
) else (
    echo.
    echo All reports updated successfully.
    echo.
)

REM Keep window open if double-clicked. Interactive sessions define
REM SESSIONNAME=Console; Task Scheduler does NOT define it. The old
REM "if not defined" check was inverted and made scheduled runs hang at
REM "Press any key" until the task's 1-hour timeout (verified 2026-07-07).
if "%~1"=="" if defined SESSIONNAME pause

endlocal
exit /b %EXIT_CODE%
