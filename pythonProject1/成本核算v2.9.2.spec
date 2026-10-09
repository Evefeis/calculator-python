# -*- mode: python ; coding: utf-8 -*-
# ============================================================================
#  成本核算 v2.9.2 打包配置
#
#  从 v2.9.1 的 `成本核算v2.9.2.spec` 演进而来（本版只换源文件，其余四处配置原样沿用）：
#
#   1. 源文件  account_v2.9.1.py  →  account_v2.9.2.py
#   2. 拖放库  windnd            →  tkinterdnd2
#      v2.9.1 源码用 `from tkinterdnd2 import TkinterDnD, DND_FILES`（try/except 包裹，
#      失败则 HAS_TKDND=False 降级为普通 Tk）。venv 内 hooks-contrib 2026.7 自带
#      hook-tkinterdnd2.py，会自动把 win-x64\libtkdnd2.10.2.dll 与同目录 *.tcl
#      收进 tkinterdnd2/tkdnd/win-x64/，无需手写 datas。
#   3. 新增「品类字典内置兜底副本」
#      源码 category_dict_candidates() 第 6 条找 RESOURCE_DIR（PyInstaller onefile 解包目录）
#      下的「品类映射-成本口径.xlsx」。带上它，exe 拷到干净电脑上也能出「总览」。
#      注意优先级：exe 同目录那份（第 2 条）会覆盖包内副本，换字典不用重打包。
#   4. 排除重库（pandas / numpy / scipy / matplotlib / pytest …）
#      本工具只用 openpyxl + PIL，排除后体积接近腰斩（22.3 MB → 约 18 MB），
#      与 v1.1.7 的 `成本核算v1.1.7.spec` 同一策略。
#
#  打包命令（在 D:\calculator_python\pythonProject1 下执行）：
#      .venv\Scripts\pyinstaller.exe --noconfirm --distpath dist --workpath build 成本核算v2.9.2.spec
# ============================================================================

a = Analysis(
    ['D:/calculator_python/pythonProject1/account_v2.9.2.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('D:/calculator_python/pythonProject1/派能科技LOGO英文彩横.png', '.'),
        ('D:/calculator_python/pythonProject1/calculator_hd.png', '.'),
        ('D:/工作/成本核算-脚本版/_品类映射/品类映射-成本口径.xlsx', '.'),
    ],
    hiddenimports=['tkinterdnd2'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pandas', 'numpy', 'scipy', 'matplotlib', 'IPython', 'pytest', 'setuptools'],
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
    name='成本核算v2.9.2',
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
    icon=['D:/calculator_python/pythonProject1/calculator_hd.ico'],
)
