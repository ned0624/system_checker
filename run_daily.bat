@echo off
REM Daily event log collection - add to Task Scheduler every day after midnight (argument: /nopause).
REM Collects yesterday 00:00 ~ today 00:00 from every server in the server list:
REM   CSV  paths.csv_dir\yyyyMMdd_<server>.csv (yyyyMMdd = yesterday)
REM   log  log_dir\yyyyMMdd.log (today)
REM All settings are in config.json (same folder): paths, log_dir, eventlog, weekly
REM   weekly.collector = EventLogCheck.ps1 (server list, remote) or EventLogCheck_Local.ps1 (this computer)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0run_weekly.ps1" -Mode daily
set RC=%ERRORLEVEL%
if /i not "%~1"=="/nopause" (
    echo.
    pause
)
exit /b %RC%
