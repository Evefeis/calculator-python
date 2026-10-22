# -*- coding: utf-8 -*-
"""v1.1.9 启动专项测试：窗口闪白框 / 启动卡顿。

背景（实测数据，屏幕 2560x1440）：
    tk.Tk() 一返回，窗口就已经被 Windows 映射到屏幕上了 —— 默认 200x200、贴在 +38+38。
    搭界面 + 算尺寸要 80~200ms，这段时间用户看到的就是「左边闪一下小白框」，
    等 center_window() 把它挪到屏幕中央才变成正式界面。
    而且窗口可见时每加一个控件都要实时重绘：实测 206ms → withdraw 后 85ms，就是那下卡顿。

本测试钉死四件事：
    A. 搭界面期间窗口必须不可见（ismapped == 0）
    B. 窗口第一次可见时就已经是终态（不是 200x200、不在左上角 +38+38、已居中）
    C. 修正前后「最终几何」完全一致 —— 这次只改显示时机，不许动外观
    D. 界面高度仍恒定（v1.1.6 结论回归）+「?」徽标齐全、悬停仍能弹出气泡

只开窗口、不跑业务，所以不需要 openpyxl。
"""
import ctypes
import importlib.util
import sys
import time
import tkinter as tk

SRC = r"D:\calculator_python\pythonProject1\account_v1.1.9.py"

passed = [0]
fail = []


def check(cond, msg):
    if cond:
        passed[0] += 1
        print(f"    [OK] {msg}")
    else:
        fail.append(msg)
        print(f"    [XX] {msg}")


def parse_geo(geo):
    """'640x517+960+462' -> (640, 517, 960, 462)"""
    size, _, rest = geo.partition("+")
    w, _, h = size.partition("x")
    x, _, y = rest.partition("+")
    return int(w), int(h), int(x), int(y)


_u = ctypes.windll.user32
_u.GetParent.restype = ctypes.c_void_p
_u.GetWindowRect.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_long * 4)]


def outer_rect(root):
    """窗口外框（含标题栏与边框）——这是用户眼睛真正看到的那块。"""
    hwnd = _u.GetParent(ctypes.c_void_p(root.winfo_id()))
    rc = (ctypes.c_long * 4)()
    _u.GetWindowRect(ctypes.c_void_p(hwnd), ctypes.byref(rc))
    return rc[0], rc[1], rc[2] - rc[0], rc[3] - rc[1]


spec = importlib.util.spec_from_file_location("acct119", SRC)
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)


class Probe(m.ModernCostCleanerApp):
    """记录搭界面几个关键时刻的窗口状态。"""

    def __init__(self, root):
        self.seen = {}
        super().__init__(root)                    # withdraw -> 搭界面 -> 居中 -> deiconify
        self.seen["after_init"] = (self.root.winfo_ismapped(), self.root.geometry())

    def create_widgets(self):
        self.seen["before_create"] = (self.root.winfo_ismapped(), self.root.geometry())
        super().create_widgets()
        self.seen["after_create"] = (self.root.winfo_ismapped(), self.root.geometry())

    def center_window(self):
        self.seen["at_center"] = (self.root.winfo_ismapped(), self.root.geometry())
        super().center_window()
        self.seen["after_center"] = (self.root.winfo_ismapped(), self.root.geometry())


print("=" * 92)
print("C. 先取「旧流程」（窗口一开始就可见）的最终几何，作为外观基准")
print("=" * 92)
ref_root = tk.Tk()
ref_app = m.ModernCostCleanerApp(ref_root)      # 内部会 withdraw/deiconify，这里只关心结果
ref_root.update()
ref_outer = outer_rect(ref_root)
ref_client = (ref_root.winfo_width(), ref_root.winfo_height())
ref_geo = ref_root.geometry()
print(f"    旧流程 client={ref_client[0]}x{ref_client[1]}  外框 l,t,w,h={ref_outer}  geometry={ref_geo}")
ref_root.destroy()

print()
print("=" * 92)
print("A. 搭界面期间窗口不可见")
print("=" * 92)
t0 = time.perf_counter()
root = tk.Tk()
root.withdraw()                                  # ← 与 __main__ 里一致
t_tk = time.perf_counter()
app = Probe(root)
t_done = time.perf_counter()

for k in ("before_create", "after_create", "at_center", "after_center", "after_init"):
    mapped, geo = app.seen[k]
    print(f"    {k:<14} ismapped={mapped}  geometry={geo}")

check(app.seen["before_create"][0] == 0, "开始搭界面前：窗口未映射")
check(app.seen["after_create"][0] == 0, "搭完控件（还在算尺寸）：窗口仍未映射")
check(app.seen["at_center"][0] == 0, "居中计算时：窗口仍未映射")
check(app.seen["after_center"][0] == 0, "居中完成、尚未 deiconify：窗口仍未映射")
check(app.seen["after_init"][0] == 1, "全部就绪后才显示窗口")
print(f"    tk.Tk()+withdraw = {(t_tk - t0) * 1000:.1f} ms，构造全程 = {(t_done - t_tk) * 1000:.1f} ms")

print()
print("=" * 92)
print("B. 第一次可见时已是终态（不闪 200x200、不跳位置）")
print("=" * 92)
root.update()
geo = root.geometry()
w, h, x, y = parse_geo(geo)
sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
print(f"    最终 geometry = {geo}   屏幕 = {sw}x{sh}")

check((w, h) != (200, 200), f"不是 Windows 默认的 200x200（实测 {w}x{h}）")
check(abs(x - (sw // 2 - w // 2)) <= 2 and abs(y - (sh // 2 - h // 2)) <= 2,
      f"已居中：期望 +{sw // 2 - w // 2}+{sh // 2 - h // 2}，实得 +{x}+{y}")
check(abs(x - 38) > 2 or abs(y - 38) > 2, "不在屏幕左上角 +38+38")
check((root.winfo_width(), root.winfo_height()) == (w, h),
      f"实际 client 尺寸与 geometry 一致（{root.winfo_width()}x{root.winfo_height()}）")

new_outer = outer_rect(root)
check(new_outer == ref_outer, f"外框与旧流程完全一致：{new_outer}（基准 {ref_outer}）")
check((root.winfo_width(), root.winfo_height()) == ref_client,
      f"client 尺寸与旧流程完全一致：{root.winfo_width()}x{root.winfo_height()}")
check(geo == ref_geo, f"geometry 串与旧流程完全一致：{geo}")

print()
print("=" * 92)
print("D. 界面高度恒定 + 「?」徽标齐全、悬停仍能弹气泡")
print("=" * 92)
heights = {}
for keep_p, low, summ in ((False, False, False), (True, False, False),
                          (False, True, False), (True, True, True)):
    app.var_keep_all_prices.set(keep_p)
    app.var_keep_lowest.set(low)
    app.var_make_summary.set(summ)
    root.update_idletasks()
    heights[(keep_p, low, summ)] = root.winfo_reqheight()

print("    " + "  ".join(f"{k}={v}" for k, v in heights.items()))
check(len(set(heights.values())) == 1, f"四种勾选组合窗口高一致（{sorted(set(heights.values()))}）")
check(max(heights.values()) == h, f"窗口高与居中时一致（{h}）")

badges = [b for b in getattr(app, "help_badges", []) if b is not None]
check(len(badges) == 4, f"「?」徽标 4 个（标题 1 + 三个复选框各 1），实得 {len(badges)}")

tip = app.badge_make_summary.tip
tip.show()                                       # 直接弹（绕过 200ms 延迟）
root.update()
live = getattr(type(tip), "_live", None)
check(bool(live), "悬停气泡能弹出（HelpTip._live 里有它）")
if live:
    check(tip in live, "弹出的正是刚悬停的那个气泡")
    tg = parse_geo(tip._tip.winfo_geometry())
    check(0 <= tg[2] <= root.winfo_screenwidth() and 0 <= tg[3] <= root.winfo_screenheight(),
          f"气泡位置在屏幕内：{tip._tip.winfo_geometry()}")
    tip.hide()
    root.update()
    check(not getattr(type(tip), "_live", None), "移开后气泡收起、_live 清空")

print()
print("=" * 92)
print(f"通过 {passed[0]} 项，失败 {len(fail)} 项")
if fail:
    for f_ in fail:
        print("   [XX]", f_)
    print("结果: 存在失败")
else:
    print("结果: 全部通过")

root.destroy()
sys.exit(0 if not fail else 1)
