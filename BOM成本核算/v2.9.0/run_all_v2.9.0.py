# -*- coding: utf-8 -*-
"""
v2.9.0 一键回归
======================================================================
把 v2.9.0 的三套验证按顺序跑完，汇总通过情况：

  1) verify_v290_equivalence.py   等价性：v2.9.0「一步走」≡ v1.0展开→v2.8.7核算「两步走」
  2) test_v290_edge_cases.py      边界用例：缩进展开 / 页码偏移 / 缺列兜底 / 不重复展开 ...
  3) gui_smoke_v2.9.0.py          GUI 冒烟：真跑 mainloop，点「开始成本核算」到出结果全链路

用法（必须用项目自带 venv 的 python，才有 tkinter + openpyxl + Pillow）：

  "D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe" run_all_v2.9.0.py

退出码：0 = 全部通过；1 = 有套件失败。
======================================================================
"""
import os
import subprocess
import sys
import time

V_DIR = os.path.dirname(os.path.abspath(__file__))

SUITES = [
    ("等价性验证  一步走 ≡ 两步走", "verify_v290_equivalence.py", "5 轮逐格比对"),
    ("边界用例    A~J 共 63 项", "test_v290_edge_cases.py", "合成 BOM + 真实表 + 弹窗次数 + 启动观感"),
    ("GUI 冒烟    真跑界面全链路", "gui_smoke_v2.9.0.py", "装表→算→出结果"),
]

BAR = "=" * 72


def main():
    t_all = time.time()
    print(BAR)
    print("v2.9.0 一键回归  ·  python = %s" % sys.version.split()[0])
    print("目录 = %s" % V_DIR)
    print(BAR)

    rows = []
    for title, fn, note in SUITES:
        path = os.path.join(V_DIR, fn)
        print("\n" + BAR)
        print("▶ %s   [%s]   %s" % (title, fn, note))
        print(BAR)
        if not os.path.isfile(path):
            print("  ! 脚本缺失：%s" % path)
            rows.append((title, "MISSING", -1, 0.0))
            continue
        t0 = time.time()
        proc = subprocess.run([sys.executable, path], cwd=V_DIR,
                              stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        out = proc.stdout.decode("utf-8", "replace")
        print(out.rstrip())
        rows.append((title, "OK" if proc.returncode == 0 else "FAIL",
                     proc.returncode, time.time() - t0))

    print("\n" + BAR)
    print("汇总")
    print(BAR)
    n_fail = 0
    for title, status, rc, dt in rows:
        flag = "✓" if status == "OK" else "✗"
        if status != "OK":
            n_fail += 1
        print("  %s %-34s %-8s rc=%-4s %5.1fs" % (flag, title, status, rc, dt))
    print("-" * 72)
    print("  总耗时 %.1fs   套件 %d 个   失败 %d 个" % (time.time() - t_all, len(rows), n_fail))
    print(BAR)
    if n_fail:
        print("结论：存在失败项，请回看上面的明细。")
    else:
        print("结论：全部通过 ✓")
    return 1 if n_fail else 0


if __name__ == "__main__":
    sys.exit(main())
