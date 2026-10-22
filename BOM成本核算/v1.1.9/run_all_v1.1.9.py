# -*- coding: utf-8 -*-
"""v1.1.9 一键回归：依次跑全部验证脚本并汇总结论。

用法（在本目录下）：
    D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe run_all_v1.1.9.py
解释器必须是带 openpyxl 的那个 venv（本机 managed/system python 都没有 openpyxl），
脚本会自动检测，不行就回退到 venv 路径重新拉起自己。

注意：本机 Git Bash 缺 grep/tail/dirname，所以这里一律用 Python 过滤 subprocess 输出，
不写 shell 管道。
"""
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
VENV_PY = r"D:\calculator_python\pythonProject1\.venv\Scripts\python.exe"

SCRIPTS = [
    ("test_currency_v1.1.9.py",
     "USD 折算专项：恰好 ×1.13 / 币种写法容错 / 折算先于比价 / 备份还原不冲掉"),
    ("test_upgrade_v1.1.9.py",
     "升级等价性：与 v1.1.8 逐格对照（勾/不勾总览各一遍），必须 0 差异"),
    ("test_summary_v1.1.9.py", "总览功能验证（A 端到端 / B 与 v1.1.7 逐格对照 / C 口径对照 / D 容量规则 / E 容错）"),
    ("test_category_edit_v1.1.9.py",
     "品类列专项：自动写出 + Excel 下拉 / 改品类金额与 WH成本联动 / 未分类归位"),
    ("test_startup_v1.1.9.py", "启动专项：窗口闪白框 / 卡顿 / 外观零变化 / 界面高恒定"),
    ("test_frozen_lookup_v1.1.9.py", "冻结查找：打包后换电脑能否找到品类字典"),
    ("batch_check_v1.1.9.py", "真实原始数据批量验收（26 份：24 处理 + 2 跳过别的模板）"),
]

# 需要先打包才能跑，单独列出（跑不了只提醒，不算失败）
OPTIONAL = [
    ("test_exe_v1.1.9.py", "exe 验收：隔离环境自检 / 字典覆盖 / 真的起得来界面"),
]


def _has_openpyxl():
    try:
        import openpyxl  # noqa: F401
        return True
    except ImportError:
        return False


def main():
    if not _has_openpyxl() and os.path.isfile(VENV_PY) and os.path.abspath(sys.executable) != os.path.abspath(VENV_PY):
        print(f"[i] 当前解释器没有 openpyxl，改用 {VENV_PY} 重新执行")
        return subprocess.call([VENV_PY, os.path.abspath(__file__)])

    if not _has_openpyxl():
        print("[x] 找不到 openpyxl。请用 D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe 运行。")
        return 2

    print("=" * 100)
    print("v1.1.9 一键回归")
    print("=" * 100)

    results = []
    for name, desc in SCRIPTS:
        path = os.path.join(HERE, name)
        print(f"\n>>> {name}  ——  {desc}")
        print("-" * 100)
        if not os.path.isfile(path):
            print(f"    [x] 脚本不存在：{path}")
            results.append((name, None))
            continue
        # 逐行透传，同时抓取脚本自己给的结论行
        proc = subprocess.Popen([sys.executable, path], cwd=HERE,
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                text=True, encoding="utf-8", errors="replace")
        tail = []
        for line in proc.stdout:
            line = line.rstrip("\n")
            print("    " + line)
            if line.strip():
                tail.append(line.strip())
        proc.wait()
        verdict = next((t for t in reversed(tail) if t.startswith("结果:")), f"退出码 {proc.returncode}")
        results.append((name, proc.returncode, verdict))

    # 可选：需要先打包 exe
    for name, desc in OPTIONAL:
        path = os.path.join(HERE, name)
        exe = r"D:\calculator_python\pythonProject1\dist\成本核算v1.1.9.exe"
        print(f"\n>>> {name}  ——  {desc}")
        print("-" * 100)
        if not os.path.isfile(path):
            print(f"    [x] 脚本不存在：{path}")
            results.append((name, None, "脚本缺失"))
            continue
        if not os.path.isfile(exe):
            print(f"    [skip] 还没打包（缺 {exe}），先跑 build_exe_v1.1.9.py 再回来")
            results.append((name, 0, "已跳过（未打包）"))
            continue
        proc = subprocess.Popen([sys.executable, path], cwd=HERE,
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                text=True, encoding="utf-8", errors="replace")
        tail = []
        for line in proc.stdout:
            line = line.rstrip("\n")
            print("    " + line)
            if line.strip():
                tail.append(line.strip())
        proc.wait()
        verdict = next((t for t in reversed(tail) if t.startswith("结果:")), f"退出码 {proc.returncode}")
        results.append((name, proc.returncode, verdict))

    print("\n" + "=" * 100)
    print("汇总")
    print("=" * 100)
    all_ok = True
    for r in results:
        name, code = r[0], r[1]
        verdict = r[2] if len(r) > 2 else "脚本缺失"
        if code == 0:
            print(f"  [OK]   {name:<28} {verdict}")
        else:
            all_ok = False
            print(f"  [FAIL] {name:<28} {verdict}")
    print("-" * 100)
    print("总结果：" + ("全部通过 ✅" if all_ok else "存在失败 ❌"))
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
