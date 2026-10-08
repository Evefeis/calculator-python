# -*- coding: utf-8 -*-
"""打包「成本核算 v1.1.7」为单文件 exe。

用哪个解释器跑（必须是装了 PyInstaller + openpyxl + Pillow 的那个 venv）：
    D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe build_exe_v1.1.7.py

做的事：
    1. 前置校验：字典是真 xlsx（PK 头）、主程序能编译
    2. 调 PyInstaller —— **用显式命令行参数，不走 spec 文件**
       （踩过：PyInstaller 会把 spec 重写成一版没有 datas 的简洁版，字典就悄悄丢了）
    3. 断言「字典真的进了包」——不靠日志，直接读 exe 的归档目录
    4. 提示下一步：跑 test_exe_v1.1.7.py 做冻结路径 + 功能等价性验收

命名注意：本目录已有 build_exe.py / build_exe_bom_flatten.py（别的产品在用），
所以这个打包脚本单独起名，不要覆盖它们。
"""
import hashlib
import os
import subprocess
import sys

PROJ = r"D:\calculator_python\pythonProject1"
SRC_PY = os.path.join(PROJ, "account_v1.1.7.py")
DICT = r"D:\工作\成本核算-脚本版\_品类映射\品类映射-成本口径.xlsx"
APP_NAME = "成本核算v1.1.7"

# 瘦身：openpyxl 的 hook 会经 openpyxl.utils.dataframe 把 pandas/numpy 链拽进来。
# ★ PIL 不能排 —— openpyxl.drawing.image 是硬导入 `from PIL import Image`，排了 import openpyxl 直接失败。
EXCLUDES = ["pandas", "numpy", "scipy", "matplotlib", "IPython", "pytest", "setuptools"]


def die(msg):
    print(f"[x] {msg}")
    sys.exit(1)


print("=" * 88)
print("1. 前置校验")
print("=" * 88)

for p, what in ((SRC_PY, "主程序"), (DICT, "品类映射表")):
    if not os.path.isfile(p):
        die(f"{what}不存在：{p}")
    print(f"    [OK] {what:<8} {os.path.getsize(p):>10,} B  {p}")

with open(DICT, "rb") as f:
    head = f.read(4)
if head != b"PK\x03\x04":
    die(f"映射表不是真 xlsx（文件头 {head!r}，应为 b'PK\\x03\\x04'）")
print(f"    [OK] 映射表是真 xlsx，md5 = {hashlib.md5(open(DICT,'rb').read()).hexdigest()}")

r = subprocess.run([sys.executable, "-m", "py_compile", SRC_PY], capture_output=True, text=True)
if r.returncode != 0:
    die(f"主程序编译失败：\n{r.stderr}")
print("    [OK] 主程序 py_compile 通过")

print()
print("=" * 88)
print("2. 调 PyInstaller（显式参数，不依赖 spec 文件）")
print("=" * 88)
cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean",
       "--onefile", "--windowed", "--name", APP_NAME,
       "--add-data", f"{DICT}{os.pathsep}."]
for m in EXCLUDES:
    cmd += ["--exclude-module", m]
cmd.append(SRC_PY)
print("    " + " ".join(cmd))
r = subprocess.run(cmd, cwd=PROJ, capture_output=True, text=True,
                   encoding="utf-8", errors="replace")
for line in (r.stdout or "").splitlines()[-12:]:
    print("    " + line)
if r.returncode != 0:
    print((r.stderr or "")[-4000:])
    die(f"PyInstaller 失败 rc={r.returncode}")

EXE = os.path.join(PROJ, "dist", APP_NAME + ".exe")
if not os.path.isfile(EXE):
    die(f"没生成 exe：{EXE}")
print(f"    [OK] 生成 {EXE}  {os.path.getsize(EXE):,} B")

print()
print("=" * 88)
print("3. 断言「映射表真的进了包」（不靠日志，直接读归档目录）")
print("=" * 88)
try:
    from PyInstaller.archive.readers import CArchiveReader
    toc = list(CArchiveReader(EXE).toc)
except Exception as e:
    die(f"读取 exe 归档失败：{e}")
hit = [n for n in toc if os.path.basename(DICT)[:6] in str(n)]
print(f"    归档条目数：{len(toc)}")
if hit:
    print(f"    [OK] 包内找到映射表：{hit}")
else:
    die("包内没有映射表！--add-data 没生效，打包算失败")

# 注意：openpyxl 的 .pyc 在 PYZ 子归档里，不在顶层 toc —— 所以这里只能证明
# 「模块归档存在」，真正「openpyxl 能用」要由 exe 跑 --selftest 里的功能冒烟来证明。
pyz = [str(n) for n in toc if "PYZ" in str(n).upper()]
if pyz:
    print(f"    [OK] 模块归档存在：{pyz[:3]}（openpyxl 实际可用性由 --selftest 冒烟验证）")
else:
    print(f"    [!] 顶层 toc 里没看到 PYZ 条目，仅作提醒（顶层前几项：{list(map(str, toc))[:6]}）")

print()
print("=" * 88)
print("下一步：跑验收脚本（冻结路径 + 功能等价性）")
print("=" * 88)
print(f"    {sys.executable} D:\\calculator_python\\BOM成本核算\\v1.1.7\\test_exe_v1.1.7.py")
print()
print("结果: 打包完成 ✅")
