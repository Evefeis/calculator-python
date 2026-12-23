# -*- coding: utf-8 -*-
"""把 Python 引擎冻结成单文件 exe（Tauri sidecar）。

产物：`<根>/dist/engine.exe`，拷到 rd-toolbox.exe 同级即被 Rust 侧自动识别
（见 src-tauri/src/engine.rs 的 resolve_engine()）。

用法：
    python engine/build_engine.py            # 只打包
    python engine/build_engine.py --deploy   # 打包并拷到 target/release 供联调

几个刻意的取舍：
    · `--exclude-module tkinter` —— 业务源码顶层有 `import tkinter`，只为它自己的
      GUI 入口。引擎是无界面进程，loader.py 已用空壳顶上，这里再把它从打包里
      摘掉，省下 tcl/tk 运行时（约 10MB）并避免无桌面会话下的怪问题。
    · `--add-data 工具源码` —— 业务源码作为**数据文件**随包分发，不当模块 import。
      这样算法仍以磁盘上的原文件为单一真源，PyInstaller 也不必去分析它。
    · `--onefile` —— sidecar 需要单文件。代价是首次启动要解压到 %TEMP%
      （pandas 体量大，约 2~5s），前端因此必须有加载态。
"""

import argparse
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)

PYI = r"D:\calculator_python\pythonProject1\.venv\Scripts\pyinstaller.exe"
DIST = os.path.join(ROOT, "dist")
WORK = os.path.join(ROOT, "build", "engine")
SPEC = os.path.join(ROOT, "build")
SRC_DIR = os.path.join(ROOT, "工具源码")
ENTRY = os.path.join(HERE, "engine_main.py")

DEPLOY_TO = os.path.join(ROOT, "src-tauri", "target", "release")

EXCLUDES = [
    "tkinter",
    "PyQt5", "PyQt6", "PySide2", "PySide6",
    "matplotlib",
    # "PIL" 不在这里 —— 见下面 hidden-import 处的说明（openpyxl 读图要用真货）
    "IPython", "notebook", "pytest",
    "scipy", "numpy.f2py", "pandas.tests", "pandas.io.clipboard",
]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deploy", action="store_true",
                    help="打包后拷到 src-tauri/target/release（供直接联调）")
    args = ap.parse_args()

    if not os.path.exists(PYI):
        print(f"找不到 PyInstaller：{PYI}")
        return 2
    if not os.path.isdir(SRC_DIR):
        print(f"找不到业务源码目录：{SRC_DIR}")
        return 2

    cmd = [
        PYI,
        "--noconfirm", "--clean",
        "--onefile",
        "--name", "engine",
        "--distpath", DIST,
        "--workpath", WORK,
        "--specpath", SPEC,
        "--add-data", f"{SRC_DIR}{os.pathsep}工具源码",
        "--add-data", f"{os.path.join(ROOT, 'resources', 'project-template.xlsx')}{os.pathsep}resources",
        "--hidden-import", "openpyxl",
        "--hidden-import", "openpyxl.styles",
        "--hidden-import", "openpyxl.utils",
        # ★ PIL 是**必须发的**，别再加回 EXCLUDES。
        #   openpyxl 读带图片的 xlsx 时会 `isinstance(obj, PILImage.Image)` ——
        #   拿空壳顶 PIL 会当场 `TypeError: isinstance() arg 2 must be a type`
        #   （PIL.Image.Image 本来是**类**，空壳只能给它一个模块）。
        #   实测踩过：冻结后 cost_inspect 打不开带图表的 BOM。
        #   业务源码那句顶层 `from PIL import Image, ImageTk` 里，
        #   只有 ImageTk 真依赖 tkinter —— 那个由 loader 单独顶空壳。
        "--hidden-import", "PIL",
        "--hidden-import", "PIL.Image",
        "--log-level", "WARN",
    ]
    for m in EXCLUDES:
        cmd += ["--exclude-module", m]
    cmd.append(ENTRY)

    print("执行：\n  " + " ".join(f'"{c}"' if " " in c else c for c in cmd) + "\n")
    r = subprocess.run(cmd)
    if r.returncode != 0:
        print(f"\n打包失败，退出码 {r.returncode}")
        return r.returncode

    out = os.path.join(DIST, "engine.exe")
    if not os.path.exists(out):
        print(f"打包结束但没找到产物：{out}")
        return 3
    size = os.path.getsize(out)
    print(f"\n产物：{out}  ({size:,} 字节 / {size/1048576:.1f} MB)")

    if args.deploy:
        os.makedirs(DEPLOY_TO, exist_ok=True)
        dst = os.path.join(DEPLOY_TO, "engine.exe")
        shutil.copy2(out, dst)
        print(f"已部署：{dst}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
