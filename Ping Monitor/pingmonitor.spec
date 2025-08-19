# PyInstaller spec for PingMonitor (Tkinter)
# - Onefile, windowed (no console), custom icon, high DPI awareness.
# - Place this .spec next to ping_monitor_clean.py then run build_with_spec.bat

import sys
from PyInstaller.utils.hooks import collect_submodules
from PyInstaller.building.build_main import Analysis, PYZ, EXE, COLLECT

block_cipher = None

# Entry script
script = 'ping_monitor_clean.py'

# Hidden imports (pystray, PIL backends, etc.)
hidden = collect_submodules('pystray') + collect_submodules('PIL')

a = Analysis(
    [script],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=hidden,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    name='PingMonitor',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,             # windowed (no console)
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='ping.ico',           # icon in same folder
    uac_admin=False,           # set True only if you want UAC prompt
    version_file='version_info.txt'  # optional version metadata
)
