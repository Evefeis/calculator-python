# -*- coding: utf-8 -*-
"""只读对照实验：把「窗口在错误位置可见了多久」量化出来。

⚠️ 上一版这个探针是错的：直接继承 ModernCostCleanerApp，而它的 __init__ 里已经有
   withdraw() 了，所以「旧流程」那支其实跑的还是新代码。这里改成手写两个 __init__。

旧流程 = tk.Tk() 后不 withdraw（v1.1.6 / v1.1.7 修正前）
新流程 = tk.Tk() 后立刻 withdraw，全部就绪再 deiconify（本次修正后）

测量点：center_window() 里的 update_idletasks() 是 Tk 第一次真正把窗口映射到屏幕的时刻。
在那之后、geometry() 之前采样，就能看到窗口是否「以 Windows 默认尺寸和位置」露过面。
"""
import importlib.util
import time
import tkinter as tk

SRC = r"D:\calculator_python\pythonProject1\account_v1.1.7.py"
spec = importlib.util.spec_from_file_location("acct117", SRC)
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)


def instrumented_center_window(rec):
    """复刻 center_window 的实现，只在里面插采样点（不改行为）。"""

    def _fn(self):
        self.root.update_idletasks()
        rec["mapped_after_uit"] = self.root.winfo_ismapped()
        rec["geo_after_uit"] = self.root.geometry()
        t_uit = time.perf_counter()
        w = max(640, self.root.winfo_reqwidth())
        h = self.root.winfo_reqheight()
        x = (self.root.winfo_screenwidth() // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")
        rec["wrong_pos_visible_ms"] = (time.perf_counter() - t_uit) * 1000
        rec["geo_after_geom"] = self.root.geometry()

    return _fn


def run(withdraw):
    """手写 __init__：withdraw=False 即完全复刻修正前的代码。"""
    rec = {}
    t0 = time.perf_counter()
    root = tk.Tk()
    if withdraw:
        root.withdraw()
    t_tk = time.perf_counter()
    rec["mapped_at_tk"] = root.winfo_ismapped()
    rec["geo_at_tk"] = root.geometry()

    root.title("成本核算 v1.1.7")
    root.configure(bg="#F4F6F9")

    app = m.ModernCostCleanerApp.__new__(m.ModernCostCleanerApp)   # 不跑原 __init__
    app.root = root
    app.config = m.load_config()
    app.selected_files = []
    app.setup_styles()
    app.create_widgets()
    root.resizable(False, False)

    app.center_window = instrumented_center_window(rec).__get__(app)
    app.center_window()
    if withdraw:
        root.deiconify()                       # 新流程：就绪后才显示

    rec["build_ms"] = (time.perf_counter() - t_tk) * 1000
    root.update_idletasks()
    rec["final"] = root.geometry()
    rec["client"] = f"{root.winfo_width()}x{root.winfo_height()}"
    root.destroy()
    return rec


old = run(False)
new = run(True)

print("=" * 98)
print("启动时窗口状态对照  ——  「左边闪一下白框」的量化解剖")
print("=" * 98)
for name, r in (("旧流程（不 withdraw，修正前）", old), ("新流程（withdraw，修正后）", new)):
    print(f"\n{name}")
    print(f"    tk.Tk() 刚返回              : mapped={r['mapped_at_tk']}  geometry={r['geo_at_tk']}")
    print(f"    update_idletasks() 之后     : mapped={r['mapped_after_uit']}  geometry={r['geo_after_uit']}")
    print(f"    设完 geometry 之后          : geometry={r['geo_after_geom']}")
    print(f"    ★ 窗口在错误位置可见        : {'是' if r['mapped_after_uit'] else '否'}  "
          f"（可见时长 {r['wrong_pos_visible_ms']:.2f} ms）")
    print(f"    搭界面耗时                  : {r['build_ms']:.1f} ms")
    print(f"    最终                        : client={r['client']}  {r['final']}")

print()
print("=" * 98)
print("结论")
print("=" * 98)
print(f"  窗口有没有以 Windows 默认尺寸/位置露过面 : "
      f"{'有 → 就是那个白框' if old['mapped_after_uit'] else '无'}  →  "
      f"{'有' if new['mapped_after_uit'] else '无'}")
print(f"  露面的位置                            : {old['geo_after_uit']}"
      f"   （Windows 新建 toplevel 的默认值 200x200，本机屏幕 2560x1440 上落在左上角）")
print(f"  搭界面耗时（可见窗口要实时重绘）        : {old['build_ms']:.1f} ms  →  {new['build_ms']:.1f} ms")
print(f"  最终外观                              : {old['client']}  →  {new['client']}   "
      f"{'完全一致 ✅（只改显示时机，没动外观）' if old['client'] == new['client'] and old['final'] == new['final'] else '有变化 ❌'}")
