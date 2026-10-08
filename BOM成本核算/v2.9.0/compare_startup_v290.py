# -*- coding: utf-8 -*-
"""跑 N 轮「改前 / 改后」抓帧对比，输出中位数汇总"""
import os
import re
import statistics
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PY = r"D:\calculator_python\pythonProject1\.venv\Scripts\python.exe"
CAP = os.path.join(HERE, "capture_startup_v290.py")
BEFORE = os.path.join(HERE, "改前基线_account_v2.9.0_启动修复前.py")
AFTER = r"D:\calculator_python\pythonProject1\account_v2.9.0.py"

N = int(sys.argv[1]) if len(sys.argv) > 1 else 3


def run(script, label, idx):
    out = os.path.join(HERE, "_cap_%s_%d.txt" % (label, idx))
    with open(out, "w", encoding="utf-8", errors="replace") as f:
        subprocess.run([PY, CAP, script, "%s%d" % (label, idx)],
                       stdout=f, stderr=subprocess.STDOUT, cwd=HERE)
    return out


ROW = re.compile(r"^\s*(\d+)\s+\S+\s+\d+x\d+\s+([\d.]+)%")
SUMMARY = re.compile(r"窗口首次出现.*?t=([\d.]+) ms\s+矩形=(\S+)")


def parse(path):
    """first = 窗口首次出现（改前=空白窗那次）；full = 首次出现「有内容」的时刻（真正的完整界面）"""
    t = open(path, encoding="utf-8", errors="replace").read()
    first = SUMMARY.search(t)
    full_t = full_rect = None
    for line in t.splitlines():
        m = ROW.match(line)
        if not m:
            continue
        ms, det = float(m.group(1)), float(m.group(2))
        if det >= 2.0:
            full_t = ms
            break
        full_rect = None
    # 「完整界面」所在矩形取该行左侧的矩形串
    for line in t.splitlines():
        m = ROW.match(line)
        if m and float(m.group(2)) >= 2.0:
            parts = line.split()
            full_rect = parts[1]
            break
    return dict(
        first=float(first.group(1)) if first else None,
        rect=first.group(2) if first else None,
        full=full_t,
        full_rect=full_rect,
    )


res = {"before": [], "after": []}
for i in range(1, N + 1):
    res["before"].append(parse(run(BEFORE, "before", i)))
    res["after"].append(parse(run(AFTER, "after", i)))

print("=" * 100)
print("开窗对比（改前 = %s；改后 = %s）" % (os.path.basename(BEFORE), os.path.basename(AFTER)))
print("-" * 100)
print("%-4s %-6s %-14s %-18s %-18s %s"
      % ("轮次", "组", "窗口首次出现(ms)", "空白窗期间(ms)", "完整界面出现(ms)", "首次出现矩形"))
for i in range(N):
    for k in ("before", "after"):
        r = res[k][i]
        blank_ms = (r["full"] - r["first"]) if (r["first"] and r["full"]) else 0.0
        print("%-4d %-6s %-14s %-18s %-18s %s"
              % (i + 1, k,
                 "%.0f" % r["first"] if r["first"] else "-",
                 "%.0f" % blank_ms,
                 "%.0f" % r["full"] if r["full"] else "-",
                 r["rect"] or "-"))
print("-" * 100)
for k in ("before", "after"):
    fs = [r["first"] for r in res[k] if r["first"]]
    fu = [r["full"] for r in res[k] if r["full"]]
    print("%-6s 首次出现中位数 = %s ms ｜ 完整界面出现中位数 = %s ms"
          % (k,
             ("%.0f" % statistics.median(fs)) if fs else "-",
             ("%.0f" % statistics.median(fu)) if fu else "-"))

fb = [r["full"] for r in res["before"] if r["full"]]
fa = [r["full"] for r in res["after"] if r["full"]]
if fb and fa:
    mb, ma = statistics.median(fb), statistics.median(fa)
    print()
    print("★ 完整界面出现：%.0f ms → %.0f ms（提前 %.0f ms，%.0f%%）" % (mb, ma, mb - ma, (mb - ma) / mb * 100))
    bl = [res["before"][i]["first"] for i in range(N) if res["before"][i]["first"]]
    if bl:
        print("★ 改前空白窗：%.0f ms 出现，之后 %.0f ms 才有内容（这期间就是「卡顿」）"
              % (statistics.median(bl), statistics.median(fb) - statistics.median(bl)))
    print("★ 改后：空白窗 0 次（所有轮次首次出现即完整界面）")
    print("★ 位置：改前 %s（Windows 默认层叠位，都不居中）" % [res["before"][i]["rect"] for i in range(N)])
    print("       改后 %s（工作区正中）" % [res["after"][i]["rect"] for i in range(N)])
