# ====== INSTALLER AUTO-DETECT EXE DI C:\Apps ======
param(
  [string]$TaskFolder = "\Company\",
  [string]$AppTask    = "PingMonitor",
  [string]$WdTask     = "PingMonitorWatchdog",
  [string]$WorkingDir = "C:\Apps",
  [int]$DelaySec      = 30
)
$exe = Get-ChildItem -Path $WorkingDir -Filter *.exe -ErrorAction SilentlyContinue |
       Where-Object { $_.Name -notmatch "Install|Uninstall|Setup" } |
       Select-Object -First 1
if (-not $exe) { throw "Tidak ditemukan file .exe di $WorkingDir" }
$ExePath = $exe.FullName
$svc = New-Object -ComObject "Schedule.Service"; $svc.Connect()
try { $svc.GetFolder($TaskFolder) | Out-Null } catch { $svc.GetFolder("\").CreateFolder($TaskFolder) | Out-Null }
$principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Highest
$action1  = New-ScheduledTaskAction -Execute $ExePath -WorkingDirectory $WorkingDir
$trigger1 = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME; $trigger1.Delay = [TimeSpan]::FromSeconds($DelaySec)
$settings1 = New-ScheduledTaskSettingsSet -StartWhenAvailable -MultipleInstances IgnoreNew -AllowStartIfOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 0) -RunOnlyIfNetworkAvailable
Register-ScheduledTask -TaskName $AppTask -TaskPath $TaskFolder -Action $action1 -Trigger $trigger1 -Principal $principal -Settings $settings1 -Force | Out-Null
$WatchScript = Join-Path $WorkingDir "watch_ping.ps1"
if (-not (Test-Path $WatchScript)) { throw "Watchdog script tidak ditemukan: $WatchScript" }
$action2 = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$WatchScript`"" -WorkingDirectory $WorkingDir
$start = (Get-Date).AddMinutes(1); $trigger2 = New-ScheduledTaskTrigger -Once -At $start
$trigger2.Repetition = (New-ScheduledTaskTrigger -Once -At $start -RepetitionInterval (New-TimeSpan -Minutes 1)).Repetition
$settings2 = New-ScheduledTaskSettingsSet -StartWhenAvailable -MultipleInstances IgnoreNew -AllowStartIfOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 0)
Register-ScheduledTask -TaskName $WdTask -TaskPath $TaskFolder -Action $action2 -Trigger $trigger2 -Principal $principal -Settings $settings2 -Force | Out-Null
Write-Host "SUKSES: Task dibuat -> $TaskFolder$AppTask & $TaskFolder$WdTask"
