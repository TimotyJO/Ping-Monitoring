@echo off
REM === Build PingMonitor.exe using spec ===
REM Prereqs: pip install pyinstaller pillow
setlocal
set SPEC=pingmonitor.spec

if not exist "ping_monitor_clean.py" (
  echo [ERROR] ping_monitor_clean.py not found in current folder.
  echo Put ping_monitor_clean.py, ping.ico, pingmonitor.spec, version_info.txt in the same folder.
  exit /b 1
)

pyinstaller --clean --noconfirm "%SPEC%"
if errorlevel 1 (
  echo Build failed.
  exit /b 1
)

echo.
echo Build OK. EXE: dist\PingMonitor\PingMonitor.exe
pause
