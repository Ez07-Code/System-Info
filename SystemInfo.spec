# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['InfoSystem_GUI.py'],
    pathex=[],
    binaries=[],
    datas=[('systeminfo.png', '.'), ('SysInf.ico', '.')],
    hiddenimports=['win32timezone', 'win32com', 'pythoncom', 'wmi', 'win32net', 'win32security'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='SystemInfo',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['SysInf.ico'],
    version='version_info.txt',
)
