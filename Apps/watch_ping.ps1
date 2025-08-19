# ===================== WATCHDOG AUTO-DETECT =====================
$WorkingDir = "C:\Apps"
$exe = Get-ChildItem -Path $WorkingDir -Filter *.exe -ErrorAction SilentlyContinue |
       Where-Object { $_.Name -notmatch "Install|Uninstall|Setup" } |
       Select-Object -First 1
if (-not $exe) { exit }
$ExePath   = $exe.FullName
$Signature = $exe.Name
function Is-Running { param([string]$needle)
  try { (Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -like "*$needle*" }).Count -gt 0 }
  catch { $name = [System.IO.Path]::GetFileNameWithoutExtension($ExePath); (Get-Process -Name $name -ErrorAction SilentlyContinue) -ne $null }
}
function Start-App { Start-Process -FilePath $ExePath -WorkingDirectory $WorkingDir }
if (-not (Is-Running -needle $Signature)) { Start-App }
