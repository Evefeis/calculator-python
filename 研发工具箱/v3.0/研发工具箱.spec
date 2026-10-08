# -*- mode: python ; coding: utf-8 -*-
# 由 研发工具箱.py --make-spec 自动生成（v3.0）
# 直接执行：pyinstaller 研发工具箱.spec
a = Analysis(
    [r'C:/Users/LENOVO/WorkBuddy/2026-09-11-15-51-32/versions/deepseekv2/研发工具箱v3.0.py'],
    pathex=[r'C:/Users/LENOVO/WorkBuddy/2026-09-11-15-51-32/versions/deepseekv2'],
    binaries=[],
    datas=[(r'C:/Users/LENOVO/WorkBuddy/2026-09-11-15-51-32/versions/deepseekv2/工具源码', '工具源码')],
    hiddenimports=[
        'pandas', 'openpyxl', 'openpyxl.styles', 'openpyxl.utils', 'openpyxl.workbook',
        'PIL', 'PIL.Image', 'PIL.ImageTk',
        'ctypes', 'ctypes.wintypes',
        'tkinter', 'tkinter.ttk', 'tkinter.filedialog', 'tkinter.messagebox',
        'tkinter.scrolledtext', 'tkinter.font',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # ★ v3.0：把 pandas 用不到的大块头全排掉——包体积小 200MB+，冷启动快 1~2 秒
    excludes=[
        'matplotlib', 'scipy', 'IPython', 'jupyter', 'notebook',
        'pytest', 'setuptools', 'pip', 'wheel', 'distutils',
        'PyQt5', 'PyQt6', 'PySide2', 'PySide6', 'wx',
        'sqlite3', 'pydoc_data', 'lib2to3', 'unittest', 'test',
        'numpy.f2py', 'numpy.distutils',
    ],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,           # ★ v3.0：onedir（不是 onefile）
    name='研发工具箱',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,                       # ★ v3.0：关 UPX（UPX 会让冷启动更慢）
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=r'C:/Users/LENOVO/WorkBuddy/2026-09-11-15-51-32/versions/deepseekv2/研发工具箱.ico',
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='研发工具箱',
)
