@echo off
REM Weekly system check - double-click to run, or add to Task Scheduler (argument: /nopause).
REM run_weekly.ps1 (same folder) does the weekly steps:
REM   [1/3] Kettle  [2/3] monitor_check  [3/3] fill_check (check sheet + tracking sheet)
REM Event logs are collected every day by run_daily.bat; fill_check reads the daily CSVs.
REM All settings are in config.json (same folder): paths, log_dir, eventlog, monitor, weekly
REM   weekly.kitchen    = Kettle Kitchen.bat
REM   weekly.kettle_job = Kettle monitor job (.kjb)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0run_weekly.ps1"
set RC=%ERRORLEVEL%
if /i not "%~1"=="/nopause" (
    echo.
    pause
)
exit /b %RC%
