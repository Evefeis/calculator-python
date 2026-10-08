# -*- mode: python ; coding: utf-8 -*-
# 由 研发工具箱.py --make-spec 自动生成；直接执行：pyinstaller 研发工具箱.spec
a = Analysis(
    [r'C:/Users/LENOVO/WorkBuddy/2026-09-11-15-51-32/versions/deepseekv1/研发工具箱v2.3.py'],
    pathex=[r'C:/Users/LENOVO/WorkBuddy/2026-09-11-15-51-32/versions/deepseekv1'],
    binaries=[],
    datas=[(r'C:/Users/LENOVO/WorkBuddy/2026-09-11-15-51-32/versions/deepseekv1/工具源码', '工具源码')],
    hiddenimports=['pandas', 'openpyxl', 'PIL', 'PIL.Image', 'PIL.ImageTk', 'ctypes'],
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
    name='研发工具箱',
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
    icon=r'C:/Users/LENOVO/WorkBuddy/2026-09-11-15-51-32/versions/deepseekv1/研发工具箱.ico',
)
