@echo off
chcp 65001 >nul
set "TASK_NAME=OutlookVaultDailySync"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unregister-ScheduledTask -TaskName '%TASK_NAME%' -Confirm:$false -ErrorAction SilentlyContinue"
echo Scheduled task %TASK_NAME% removed.
pause
