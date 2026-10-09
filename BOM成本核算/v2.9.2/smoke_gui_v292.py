# -*- coding: utf-8 -*-
"""v2.9.2 GUI 冒烟：独立模式 + 内嵌 HostFrame 模式都能正常起来。

不弹窗给用户看，全部 withdraw 后跑 update 循环。
另加一条：选项提示里必须出现「USD 折算」（本次并入的能力是常开的，只在文案上体现）。
"""
import importlib.util
import os
import sys
import tkinter as tk

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = r"D:\calculator_python\pythonProject1"
FAILS = []
N_OK = [0]


def ck(cond, label, extra=""):
    if cond:
        N_OK[0] += 1
        print("  [OK]   %s %s" % (label, extra))
    else:
        FAILS.append(label)
        print("  [FAIL] %s %s" % (label, extra))


def load_mod(path, alias):
    spec = importlib.util.spec_from_file_location(alias, path)
    m = importlib.util.module_from_spec(spec)
    sys.modules[alias] = m
    spec.loader.exec_module(m)
    return m


m = load_mod(os.path.join(PROJ, "account_v2.9.2.py"), "smoke292")

print("=" * 68)
print("[1] 独立模式：tk.Tk() 直接宿主")
root = tk.Tk()
root.withdraw()
try:
    app = m.ModernCostCleanerApp(root)
    for _ in range(6):
        root.update()
    ck(root.title().find("v2.9.2") >= 0, "标题带 v2.9.2", root.title())
    ck(hasattr(app, "var_make_summary"), "有「核算总览」复选框变量")
    ck(hasattr(app, "run_process"), "有 run_process")
    ck(root.winfo_exists(), "窗口对象存活")
    # USD 折算常开，只体现在提示文案上
    app.refresh_option_hint()
    for _ in range(3):
        root.update()
    txt = ""
    try:
        txt = str(app.label_option_hint.cget("text"))
    except Exception as e:  # noqa: BLE001
        txt = "<读取失败 %r>" % e
    ck("USD" in txt and "1.3" in txt, "选项提示里出现 USD 折算说明", txt[:90])
finally:
    try:
        root.destroy()
    except Exception:
        pass

print("=" * 68)
print("[2] 内嵌模式：HostFrame 伪装宿主（工具箱的做法）")


class HostFrame(tk.Frame):
    """模拟工具箱里的 HostFrame：把内嵌工具的窗口操作变成空操作。"""

    def withdraw(self):
        pass

    def deiconify(self):
        pass

    def geometry(self, *a):
        pass

    def title(self, *a):
        pass

    def attributes(self, *a, **k):
        pass

    def minsize(self, *a):
        pass

    def resizable(self, *a):
        pass


outer = tk.Tk()
outer.withdraw()
host = HostFrame(outer)
try:
    app2 = m.ModernCostCleanerApp(host)
    for _ in range(6):
        outer.update()
    ck(hasattr(app2, "var_make_summary"), "内嵌模式构造成功（含总览开关）")
    ck(hasattr(host, "_center") is False, "宿主无 _center（确认无需该能力）")
    ck(hasattr(app2, "setup_drag_and_drop"), "setup_drag_and_drop 仍存在（供工具箱禁名）")
finally:
    try:
        outer.destroy()
    except Exception:
        pass

print("=" * 68)
print("GUI 冒烟：通过 %d 项 / 失败 %d 项" % (N_OK[0], len(FAILS)))
sys.exit(1 if FAILS else 0)
