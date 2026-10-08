# -*- coding: utf-8 -*-
"""
v1.1.5 一键回归：依次运行全部验证脚本，汇总关键结论。
（本机 Git Bash 缺 grep/tail，所以用 Python 过滤输出）

运行：D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe run_all_v1.1.5.py
"""
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PY = r"D:\calculator_python\pythonProject1\.venv\Scripts\python.exe"

# (标题, 脚本名, 需要抓出来的关键行关键字)
CASES = [
    ("保留含税单价 + 价税合计公式", "test_v1.1.5.py", ("全部预期比对", "高亮比对", "不符")),
    ("最低价 + 数量对齐 + 价税合计公式", "test_lowest_v1.1.5.py", ("全部比对", "不符")),
    ("核算完成弹窗（是否打开目标文件夹）", "test_openfolder_v1.1.5.py", ("全部通过", "全部", "不符")),
    ("界面冒烟（控件不裁切 / 文案联动）", "test_ui_v1.1.5.py", ("完成", "裁切", "复选", "文案检查")),
]

KEYWORDS = ("通过", "不符", "OK", "裁切", "完成", "复选", "文案检查", "结论")

all_ok = True
for title, script, _extra in CASES:
    path = os.path.join(HERE, script)
    print("=" * 78)
    print(f"### {title}   ({script})")
    print("=" * 78)
    if not os.path.exists(path):
        print("  脚本不存在，跳过")
        all_ok = False
        continue
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    proc = subprocess.run([PY, path], cwd=HERE, env=env,
                          capture_output=True, text=True, encoding="utf-8", errors="replace")
    for line in (proc.stdout or "").splitlines():
        if any(k in line for k in KEYWORDS):
            print("  " + line.strip())
    if proc.stderr and proc.stderr.strip():
        tail = [ln for ln in proc.stderr.strip().splitlines() if "shell-runtime" not in ln]
        if tail:
            print("  [stderr]", " | ".join(tail[:3]))
    ok = proc.returncode == 0
    print(f"  -> 退出码 {proc.returncode}  {'OK ✅' if ok else '失败 ❌'}")
    all_ok &= ok
    print()

print("=" * 78)
print("一键回归总结果:", "全部通过 ✅" if all_ok else "存在失败 ❌")
print("=" * 78)
sys.exit(0 if all_ok else 1)
