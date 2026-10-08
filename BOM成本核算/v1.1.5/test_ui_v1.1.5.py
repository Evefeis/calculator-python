# -*- coding: utf-8 -*-
"""
v1.1.5 界面冒烟测试（过程文件）
验证窗口可正常构建、两种选项的 4 种组合下控件都不被裁切、提示文案与配置落盘正常。
运行：D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe test_ui_v1.1.5.py
     加 UI_SHOT=1 顺便截一张界面预览图。
"""
import os
import sys
import importlib.util
import tkinter as tk

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = r"D:\calculator_python\pythonProject1\account_v1.1.5.py"

spec = importlib.util.spec_from_file_location("account_v115_ui", SRC)
mod = importlib.util.module_from_spec(spec)
sys.modules["account_v115_ui"] = mod
spec.loader.exec_module(mod)

root = tk.Tk()
app = mod.ModernCostCleanerApp(root)
root.update_idletasks()
root.update()

w, h = root.winfo_width(), root.winfo_height()
bottom = app.btn_run.winfo_y() + app.btn_run.winfo_height()
print(f"窗口尺寸: {w} x {h}   内容底部: {bottom}   是否被裁切: {'否' if bottom <= h else '是 ❌'}")
print("初始值: 保留所有含税单价 =", app.var_keep_all_prices.get(),
      "| 按最低价核算 =", app.var_keep_lowest.get())

fail = []
for keep_prices, keep_lowest in ((False, False), (True, False), (False, True), (True, True)):
    app.var_keep_all_prices.set(keep_prices)
    app.var_keep_lowest.set(keep_lowest)
    app.on_toggle_options()
    root.update_idletasks()
    root.update()
    h2 = root.winfo_height()
    b2 = app.btn_run.winfo_y() + app.btn_run.winfo_height()
    clipped = b2 > h2
    if clipped:
        fail.append(f"组合(单价={keep_prices},最低价={keep_lowest}) 被裁切")
    first_line = app.label_option_hint.cget("text").splitlines()[0][:36]
    print(f"  保留单价={str(keep_prices):<5} 最低价={str(keep_lowest):<5} | 窗口高 {h2} 内容底部 {b2} "
          f"{'OK' if not clipped else '裁切!'} | 首行提示: {first_line}...")

# 两个复选框必须是相互独立的两个控件
chk_ok = (app.chk_keep_prices is not app.chk_keep_lowest
          and app.chk_keep_prices.cget("text") == "保留所有含税单价"
          and app.chk_keep_lowest.cget("text") == "按最低价核算")
if not chk_ok:
    fail.append("两个复选框控件异常")
print("两个选项的复选框:", "正常 ✅" if chk_ok else "异常 ❌")

# 提示文案联动检查
app.var_keep_all_prices.set(True); app.var_keep_lowest.set(False)
app.refresh_option_hint()
t_only_prices = app.label_option_hint.cget("text")
app.var_keep_all_prices.set(False); app.var_keep_lowest.set(True)
app.refresh_option_hint()
t_only_lowest = app.label_option_hint.cget("text")
app.var_keep_all_prices.set(False); app.var_keep_lowest.set(False)
app.refresh_option_hint()
t_none = app.label_option_hint.cget("text")
for name, cond in (
    ("仅勾保留单价时只提单价", "保留所有含税单价" in t_only_prices and "按最低价" not in t_only_prices),
    ("仅勾最低价时只提最低价", "按最低价核算" in t_only_lowest and "保留所有含税单价" not in t_only_lowest),
    ("都不勾时为默认说明", "未启用" in t_none),
):
    print(f"  文案检查 {name}: {'OK' if cond else '异常 ❌'}")
    if not cond:
        fail.append(name)

# 配置落盘检查
cfg = mod.load_config()
print("配置落盘: keep_all_prices =", cfg.get("keep_all_prices"),
      "| keep_lowest_price =", cfg.get("keep_lowest_price"))
if "keep_lowest_price" not in cfg:
    fail.append("keep_lowest_price 未写入配置")

if os.environ.get("UI_SHOT") == "1":
    try:
        import time
        from PIL import ImageGrab
        app.var_keep_all_prices.set(True)
        app.var_keep_lowest.set(True)
        app.on_toggle_options()
        root.attributes("-topmost", True)
        root.lift()
        root.focus_force()
        root.update_idletasks()
        root.update()
        time.sleep(0.6)
        root.update()
        time.sleep(0.4)
        x, y = root.winfo_rootx(), root.winfo_rooty()
        img = ImageGrab.grab((x, y, x + root.winfo_width(), y + root.winfo_height()), all_screens=True)
        p = os.path.join(HERE, "v1.1.5_界面预览.png")
        img.save(p)
        print("界面截图:", p, img.size)
    except Exception as e:
        print("截图失败:", e)

root.destroy()
print()
print("界面冒烟测试:", "完成 ✅" if not fail else f"存在问题 ❌ {fail}")
sys.exit(0 if not fail else 1)
