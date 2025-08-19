PyInstaller Spec — PingMonitor

FILES IN THIS FOLDER:
- pingmonitor.spec       → PyInstaller spec (onefile, windowed, icon)
- version_info.txt       → optional version resource
- ping.ico               → app icon
- build_with_spec.bat    → convenience build script

HOW TO BUILD (on a build machine):
1) Put your application script here as: ping_monitor_clean.py
2) Open CMD in this folder, then:
   pip install pyinstaller pillow
   build_with_spec.bat

OUTPUT:
- dist\PingMonitor\PingMonitor.exe

DEPLOY:
- Copy PingMonitor.exe to target PCs at C:\Apps\
- Then use your auto-deploy package (Install-PingMonitorTasks.ps1 etc.) to register tasks.
