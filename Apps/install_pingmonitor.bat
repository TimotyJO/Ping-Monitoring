@echo off
echo === Install PingMonitor Tasks ===
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "C:\Apps\Install-PingMonitorTasks.ps1"
echo.
echo Selesai. Cek Task Scheduler -> \Company\PingMonitor dan \Company\PingMonitorWatchdog
pause
