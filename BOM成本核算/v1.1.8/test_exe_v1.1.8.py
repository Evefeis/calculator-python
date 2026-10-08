# -*- coding: utf-8 -*-
"""exe 验收：证明「打包后换台电脑能直接用」，并且冻结没有改变行为。

关键设计：把 exe 拷到一个**只有它自己**的空目录再跑，模拟「那台电脑上什么都没配」。
（注意：本机的 D:\\工作\\...\\_品类映射 那份字典仍在，按设计它会优先于包内副本 ——
所以这里验的是「包内副本在候选清单里、可读」；真正「干净电脑上命中包内副本」
由 test_frozen_lookup_v1.1.8.py 场景 1 证明，那个脚本会把本机字典位置屏蔽掉。）

五组验收：
  A. 冻结路径正确（BASE_DIR 落在 exe 目录，不是 _MEIPASS）
  B. 包内字典可用 + --selftest 功能冒烟（这就是用户问的「换电脑能不能用」）
  C. 把字典放到 exe 旁边 / 用 config 指定，能覆盖包内那份（换字典免打包）
  D. exe 能真正起界面（找得到窗口），且窗口尺寸与源码版一致 —— 冻结没改外观
  E. 源码版与 exe 各生成一份总览，逐格比对 0 差异 —— 冻结没改行为
"""
import ctypes
import os
import shutil
import subprocess
import sys
import tempfile
import time

# 必须自己声明 DPI 感知：exe 里设了 SetProcessDpiAwareness(2)，若验收进程不声明，
# GetWindowRect 拿到的是被系统虚拟化过的坐标（本机 150% 缩放下会小 1.5 倍，
# 看起来像"窗口尺寸不对"，其实只是量错了）。技能里明确警告过这个坑。
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

PROJ = r"D:\calculator_python\pythonProject1"
EXE = os.path.join(PROJ, "dist", "成本核算v1.1.8.exe")
DICT = r"D:\工作\成本核算-脚本版\_品类映射\品类映射-成本口径.xlsx"
DICT_NAME = "品类映射-成本口径.xlsx"
TITLE = "成本核算 v1.1.8"

# 源码版模块先加载好：下面既要拿它当窗口尺寸基准，也要用它算「包内字典应该有几条」。
# 条目数**不要写死** —— 字典是随成本口径演进的业务数据，写死 106 会随每次校准过期。
import importlib.util                                          # noqa: E402
import re                                                      # noqa: E402
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from overview_eval import read_overview                        # noqa: E402
_spec = importlib.util.spec_from_file_location("acct117", os.path.join(PROJ, "account_v1.1.8.py"))
_m = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(_m)
DICT_COUNT = len(_m.load_category_dict(use_cache=False))

passed, fail = [0], []


def check(cond, msg):
    if cond:
        passed[0] += 1
        print(f"    [OK] {msg}")
    else:
        fail.append(msg)
        print(f"    [XX] {msg}")


if not os.path.isfile(EXE):
    print(f"[x] exe 不存在，先跑 build_exe_v1.1.8.py：{EXE}")
    sys.exit(1)

tmp = tempfile.mkdtemp(prefix="exe_accept_")
sandbox = os.path.join(tmp, "另一台电脑", "成本核算")
os.makedirs(sandbox)
shutil.copyfile(EXE, os.path.join(sandbox, os.path.basename(EXE)))

print("=" * 98)
print("A/B. 隔离环境（只有 exe，其它什么都没有）跑 --selftest")
print("=" * 98)
print(f"    沙箱：{sandbox}")
print(f"    内容：{os.listdir(sandbox)}")

r = subprocess.run([os.path.join(sandbox, os.path.basename(EXE)), "--selftest"],
                   cwd=sandbox, capture_output=True, text=True,
                   encoding="utf-8", errors="replace", timeout=180)
report_path = os.path.join(sandbox, "成本核算_selftest.txt")
print(f"    退出码 = {r.returncode}")
if r.stdout and r.stdout.strip():
    print("    stdout:")
    for line in r.stdout.strip().splitlines():
        print("      " + line)
if not os.path.isfile(report_path):
    print((r.stderr or "")[-3000:])
    print(f"[x] 没生成自检报告：{report_path}")
    sys.exit(1)

report = open(report_path, encoding="utf-8").read()
print("    自检报告：")
for line in report.splitlines():
    print("      " + line)
print()

check(r.returncode == 0, "exe --selftest 退出码 0")
check("是否冻结        : True" in report, "报告确认「是否冻结 = True」")
check("sys._MEIPASS    : (无)" not in report, "报告里有 sys._MEIPASS（onefile 解压目录）")
check(f"BASE_DIR        : {sandbox}" in report, "BASE_DIR 落在 exe 目录，不是 _MEIPASS")
check(f"{DICT_NAME}" in report and "_MEI" in report, "自检报告里出现了品类映射表名与 _MEIPASS 路径")
hit_line = next((l.strip() for l in report.splitlines() if l.strip().startswith("→ 命中：")), "")
# 本机装了外部字典（D:\工作\...\_品类映射），按设计它优先于包内副本 —— 这正是期望行为。
# 「换台干净电脑还能不能用」由 test_frozen_lookup 场景 1 证明（屏蔽掉本机字典位置后命中包内副本）；
# 这里只需证明**包内副本确实在候选清单里、且可读**，干净电脑才有兜底。
pkg_ok = any("[✔ 已找到]" in l and "_MEI" in l and DICT_NAME in l for l in report.splitlines())
check(pkg_ok, "包内副本在候选清单里且可用（干净电脑靠它兜底）")
check(hit_line.endswith(DICT_NAME), f"本次实际命中 —— {hit_line}")
check(f"映射条目数：{DICT_COUNT}" in report, f"包内映射表读出 {DICT_COUNT} 条")
check("容量 = 10048.0（期望 10048.0）✔" in report, "冻结环境里容量算对（10048.0）")
check("总计 = 70.0（期望 70.0）✔" in report, "冻结环境里汇总算对（70.0）")
check("自检结论        : 全部正常 ✔" in report, "自检结论：全部正常")
check("程序目录可写    : 是" in report, "exe 所在目录可写（配置能保存）")

sel_xlsx = os.path.join(sandbox, "成本核算_selftest_总览.xlsx")
check(os.path.isfile(sel_xlsx), "自检样例 xlsx 已落盘")
if os.path.isfile(sel_xlsx):
    import openpyxl
    wb = openpyxl.load_workbook(sel_xlsx, data_only=True)
    check("总览" in wb.sheetnames, f"自检样例里生成了「总览」sheet：{wb.sheetnames}")
    if "总览" in wb.sheetnames:
        ws = wb["总览"]
        vals = [ws.cell(row=i, column=1).value for i in range(1, ws.max_row + 1)]
        check(any(str(v or "").startswith("成本分析") for v in vals), "总览标题正确")
    wb.close()

print()
print("=" * 98)
print("C. 换字典免打包：把字典放到 exe 旁边 → 应优先用外面这份")
print("=" * 98)
shutil.copyfile(DICT, os.path.join(sandbox, DICT_NAME))
r = subprocess.run([os.path.join(sandbox, os.path.basename(EXE)), "--selftest"],
                   cwd=sandbox, capture_output=True, text=True,
                   encoding="utf-8", errors="replace", timeout=180)
report2 = open(report_path, encoding="utf-8").read()
hit_line = next((l.strip() for l in report2.splitlines() if l.strip().startswith("→ 命中")), "")
print(f"    {hit_line}")
check(hit_line == f"→ 命中：{os.path.join(sandbox, DICT_NAME)}",
      "exe 旁边那份字典覆盖了包内副本 ✅ 换字典不用重新打包")

print()
print("=" * 98)
print("D. exe 真的能起界面（冻结没改外观）")
print("=" * 98)
u = ctypes.windll.user32
u.FindWindowW.restype = ctypes.c_void_p
u.FindWindowW.argtypes = [ctypes.c_wchar_p, ctypes.c_wchar_p]
u.GetParent.restype = ctypes.c_void_p
u.GetParent.argtypes = [ctypes.c_void_p]
u.GetWindowRect.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_long * 4)]
u.IsWindowVisible.argtypes = [ctypes.c_void_p]


def outer_rect(hwnd):
    rc = (ctypes.c_long * 4)()
    u.GetWindowRect(ctypes.c_void_p(hwnd), ctypes.byref(rc))
    return rc[0], rc[1], rc[2] - rc[0], rc[3] - rc[1]


def wait_settled(hwnd, timeout=25.0, stable=3, interval=0.1):
    """
    等窗口「真正可见」且「尺寸位置连续多次采样不再变」再量。

    为什么必须等：FindWindowW 是按标题找窗口的，而 Tk 在 __init__ 一开头就设了标题，
    所以它会被找到，但那时窗口可能还没 deiconify；即便显示了，装饰/布局也还没落定。
    直接量会拿到 Windows 给新 toplevel 的默认级联位置（本机 +190+190），
    看起来像"窗口位置不对"，其实是量早了。
    """
    t0, prev, same, first_visible = time.time(), None, 0, None
    while time.time() - t0 < timeout:
        if u.IsWindowVisible(ctypes.c_void_p(hwnd)):
            if first_visible is None:
                first_visible = time.time()
            cur = outer_rect(hwnd)
            if cur == prev:
                same += 1
                if same >= stable:
                    return cur, first_visible
            else:
                same = 0
            prev = cur
        time.sleep(interval)
    return prev, first_visible


# 先量一份「源码版」的窗口尺寸当基准（同一个进程、同样的 DPI 感知，可比）
import openpyxl
import tkinter as tk
_ref_root = tk.Tk()
_ref_app = _m.ModernCostCleanerApp(_ref_root)
_ref_root.update()
ref_hwnd = u.GetParent(ctypes.c_void_p(_ref_root.winfo_id()))
ref = outer_rect(ref_hwnd)
print(f"    源码版外框基准 : left={ref[0]} top={ref[1]} w={ref[2]} h={ref[3]}  hwnd={ref_hwnd}")
_ref_root.destroy()

# 基准窗口的标题和 exe 窗口一模一样，destroy() 之后系统不一定会立刻回收 ——
# 不等它真消失，后面 FindWindowW 会再次命中它，D 组就变成「自己跟自己比」的假阳性。
t = time.time()
while time.time() - t < 10:
    h = u.FindWindowW(None, TITLE)
    if not h or h != ref_hwnd:
        break
    time.sleep(0.1)
leftover = u.FindWindowW(None, TITLE)
check(not leftover or leftover != ref_hwnd, "基准窗口已从系统里消失（避免量到它自己）")

# 先把 exe 旁边那份字典清掉，确保 exe 走的是包内副本
os.remove(os.path.join(sandbox, DICT_NAME))

proc = subprocess.Popen([os.path.join(sandbox, os.path.basename(EXE))], cwd=sandbox)
hwnd, t0 = None, time.time()
while time.time() - t0 < 40:
    h = u.FindWindowW(None, TITLE)
    if h and h != ref_hwnd:
        hwnd = h
        break
    time.sleep(0.05)
elapsed = time.time() - t0

check(bool(hwnd), f"找到 exe 自己的窗口「{TITLE}」（{elapsed:.1f}s 内，hwnd={hwnd}）")
check(hwnd != ref_hwnd, "找到的不是刚才那个基准窗口")

if hwnd:
    exe_rect, first_visible = wait_settled(hwnd)
    print(f"    exe 外框       : left={exe_rect[0]} top={exe_rect[1]} "
          f"w={exe_rect[2]} h={exe_rect[3]}"
          + (f"（首次可见于 {first_visible - t0:.1f}s）" if first_visible else ""))
    check(exe_rect[0] > 100 and exe_rect[1] > 100,
          f"窗口在屏幕中央区域，不在左上角（left={exe_rect[0]}, top={exe_rect[1]}）")
    check(exe_rect == ref, f"外框与源码版完全一致 {exe_rect} —— 冻结没改外观")

proc.terminate()
try:
    proc.wait(timeout=15)
except Exception:
    proc.kill()
check(True, "exe 进程已结束")

print()
print("=" * 98)
print("E. 冻结等价性：源码版与 exe 各生成同一份「自检总览」，逐格比对")
print("=" * 98)
_TS = re.compile(r"^\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}:\d{2}")


def norm(v):
    """
    只归一化两个「本来就是环境相关」的字段，其余必须逐格一致：
      · 生成时间 —— 两次跑的时间必然不同
      · 本次使用的字典路径 —— 源码版用 D:\\工作\\... 那份、exe 用沙箱/包内那份，本就该不同
    """
    if isinstance(v, str):
        if _TS.match(v):
            return "<时间>"
        if "本次使用的字典：" in v:
            return re.sub(r"本次使用的字典：.*", "本次使用的字典：<字典路径>", v, flags=re.S)
    return v


def grid_of(path, sheet="总览"):
    """读总览。**必须用求值器**把 SUMIF 活公式算成值 ——
    用 data_only=True 的话公式格全是 None，源码版与 exe 各有一堆 None，
    逐格比也照样「相等」，等于什么都没测。
    """
    return [[norm(v) for v in row] for row in read_overview(path, sheet)]


def at(g, i, j):
    """越界当 None —— 两个表的行列数本来就可能不同，直接索引会 IndexError。"""
    return g[i][j] if i < len(g) and j < len(g[i]) else None


src_info, src_out = _m._selftest_overview(_m.load_category_dict(use_cache=False))
g_src, g_exe = grid_of(src_out), grid_of(sel_xlsx)
rows = max(len(g_src), len(g_exe))
cols = max([len(r) for r in g_src] + [len(r) for r in g_exe] + [0])
diff = [(i, j, at(g_src, i, j), at(g_exe, i, j))
        for i in range(rows)
        for j in range(cols)
        if at(g_src, i, j) != at(g_exe, i, j)]
cells = sum(len(r) for r in g_src)
print(f"    源码版 {len(g_src)} 行 × {len(g_src[0]) if g_src else 0} 列；"
      f"exe {len(g_exe)} 行 × {len(g_exe[0]) if g_exe else 0} 列")
print("    已归一化：生成时间、本次使用的字典路径（两者本就是环境相关）")
check(not diff, f"「总览」{cells} 个单元格逐格一致，0 差异（冻结没改变行为）")
for d in diff[:8]:
    print(f"      差异 row={d[0]} col={d[1]}  源码={d[2]!r}  exe={d[3]!r}")
try:
    os.remove(src_out)                         # 清掉源码版自检产物，别留在项目目录里
except Exception:
    pass

shutil.rmtree(tmp, ignore_errors=True)

print()
print("=" * 98)
print(f"通过 {passed[0]} 项，失败 {len(fail)} 项")
for f_ in fail:
    print("   [XX]", f_)
print("结果: " + ("全部通过" if not fail else "存在失败"))
sys.exit(0 if not fail else 1)
