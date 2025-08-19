param(
  [string]$TaskFolder = "\Company\",
  [string]$AppTask    = "PingMonitor",
  [string]$WdTask     = "PingMonitorWatchdog"
)
Unregister-ScheduledTask -TaskName $WdTask -TaskPath $TaskFolder -Confirm:$false -ErrorAction SilentlyContinue
Unregister-ScheduledTask -TaskName $AppTask -TaskPath $TaskFolder -Confirm:$false -ErrorAction SilentlyContinue
Write-Host "Selesai: Tasks dihapus (jika ada)."
