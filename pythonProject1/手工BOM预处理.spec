# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['D:/calculator_python/pythonProject1/bom_flatten_v1.0.py'],
    pathex=[],
    binaries=[],
    datas=[('D:/calculator_python/pythonProject1/bom_flatten.ico', '.'), ('D:/calculator_python/pythonProject1/bom_flatten.png', '.')],
    hiddenimports=['openpyxl', 'openpyxl.styles', 'openpyxl.utils', 'openpyxl.worksheet._writer'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pandas', 'numpy', 'scipy', 'matplotlib'],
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
    name='手工BOM预处理',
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
    icon=['D:/calculator_python/pythonProject1/bom_flatten.ico'],
)
