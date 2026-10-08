# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['account_v2.8.1.py'],
    pathex=[],
    binaries=[],
    datas=[('派能科技LOGO英文彩横.png', '.'), ('calculator_hd.png', '.')],
    hiddenimports=['windnd'],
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
    name='成本核算-新',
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
    icon=['calculator_hd.ico'],
)
