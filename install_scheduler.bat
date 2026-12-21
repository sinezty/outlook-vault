@echo off
chcp 65001 >nul
set "BASE_DIR=%~dp0"
if "%BASE_DIR:~-1%"=="\" set "BASE_DIR=%BASE_DIR:~0,-1%"
set "TASK_NAME=OutlookVaultDailySync"
set "SYNC_TIME=13:00"

echo ============================================================
echo   Outlook Vault - Daily Background Sync Scheduler Setup
echo ============================================================
echo   Directory : %BASE_DIR%
echo   Task Name : %TASK_NAME%
echo   Schedule  : Daily at %SYNC_TIME% (runs at startup if missed)
echo ============================================================
echo.

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$action = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument ('\"' + $env:BASE_DIR + '\run_silent.vbs\"') -WorkingDirectory $env:BASE_DIR; " ^
  "$trigger = New-ScheduledTaskTrigger -Daily -At $env:SYNC_TIME; " ^
  "$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 2) -MultipleInstances IgnoreNew; " ^
  "Register-ScheduledTask -TaskName $env:TASK_NAME -Action $action -Trigger $trigger -Settings $settings -Description 'Silently archives new Outlook Classic attachments daily and updates the offline WebUI.' -Force | Out-Null; " ^
  "Get-ScheduledTask -TaskName $env:TASK_NAME | Select-Object TaskName, State | Format-Table -AutoSize"

if %errorlevel%==0 (
    echo Installed! Daily silent sync will run at %SYNC_TIME%.
    echo Logs: %BASE_DIR%\logs\last_run.log
) else (
    echo ERROR: Could not register scheduled task.
)
pause
