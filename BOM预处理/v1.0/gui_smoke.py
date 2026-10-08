# -*- coding: utf-8 -*-
"""界面冒烟测试：真跑 mainloop，跑完截图。文件名带点号 -> 用 importlib 动态加载。

本版测**多选批量**：一次选 2 个源文件 + 指定输出文件夹，走完整流程。
"""
import importlib.util
import os
import shutil
import sys
import time

import tkinter as tk
import openpyxl
from PIL import ImageGrab

HERE = os.path.dirname(os.path.abspath(__file__))
PROG = r'D:\calculator_python\pythonProject1\bom_flatten_v1.0.py'
SRC = r'D:\工作\成本核算\NE3S-B-I核算\260904-NE3S-I&NE3S-B\NE3S-I V1整机PCBA-BOM\BOM导出-2PCBA01-20267 (4).xlsx'

OUT_DIR = os.path.join(HERE, 'out_gui_smoke')
os.makedirs(OUT_DIR, exist_ok=True)
SRC2 = os.path.join(OUT_DIR, 'BOM导出-2PCBA01-20267 (4) 副本.xlsx')
if not os.path.isfile(SRC2):
    shutil.copy2(SRC, SRC2)
DSTS = [os.path.join(OUT_DIR, 'BOM导出-2PCBA01-20267 (4)-展开.xlsx'),
        os.path.join(OUT_DIR, 'BOM导出-2PCBA01-20267 (4) 副本-展开.xlsx')]
for f in DSTS:
    if os.path.isfile(f):
        os.remove(f)          # 清掉上次的产物，否则会先弹「覆盖确认」打断流程

spec = importlib.util.spec_from_file_location("bom_flat", PROG)
mod = importlib.util.module_from_spec(spec)
sys.modules["bom_flat"] = mod
spec.loader.exec_module(mod)

events = []
orig = {k: getattr(mod.messagebox, k) for k in
        ('showinfo', 'showwarning', 'showerror', 'askyesno')}
mod.messagebox.showinfo = lambda t, m, **kw: events.append(('info', t))
mod.messagebox.showwarning = lambda t, m, **kw: events.append(('warn', t))
mod.messagebox.showerror = lambda t, m, **kw: events.append(('error', t))
mod.messagebox.askyesno = lambda t, m, **kw: (events.append(('ask', t)), False)[1]


def grab(win, name):
    """置顶后全屏抓，再按 DPI 比例换算窗口矩形裁切（tk 坐标 ≠ 物理像素）"""
    win.attributes("-topmost", True)
    win.lift()
    win.focus_force()
    time.sleep(0.9)
    win.update()
    img = ImageGrab.grab(all_screens=True)
    sw = win.winfo_screenwidth() or img.width
    k = img.width / float(sw)
    x, y = win.winfo_rootx() * k, win.winfo_rooty() * k
    w, h = win.winfo_width() * k, win.winfo_height() * k
    box = (max(0, int(x - 8)), max(0, int(y - 40)),
           min(img.width, int(x + w + 8)), min(img.height, int(y + h + 8)))
    img.crop(box).save(os.path.join(HERE, name))
    return box


root = tk.Tk()
app = mod.App(root)
app._set_srcs([SRC, SRC2])          # 多选：2 个源文件
app.out_dir = OUT_DIR
app._refresh_out_text()
app.var_fill_qty.set(True)
app.var_group_cols.set(True)
app.var_renumber.set(True)
app.var_keep_price.set(False)       # 默认：含税单价 / 价税合计留空
app.var_keep_src.set(False)
app.refresh_option_hint()

state = {"started": False, "done": False}


def shot1():
    grab(root, "ui_1_ready.png")
    state["started"] = True
    app.run()


def poll():
    if state["started"] and not app.busy:
        state["done"] = True
        root.quit()
    else:
        root.after(150, poll)


root.after(700, shot1)
root.after(1000, poll)
root.after(120000, root.quit)
root.mainloop()

for k, v in orig.items():
    setattr(mod.messagebox, k, v)

# 裁切自检（用 tk 坐标比，不涉及 DPI）
root.update_idletasks()
bottom = app.btn_run.winfo_rooty() + app.btn_run.winfo_height()
win_bottom = root.winfo_rooty() + root.winfo_height()
print("窗口底部 %d px，控件最低点 %d px，裁切：%s"
      % (win_bottom, bottom, "无" if bottom <= win_bottom else "有！"))
print("窗口尺寸：%d x %d" % (root.winfo_width(), root.winfo_height()))
print("状态栏：", app.var_status.get())
print("源清单显示：", app.var_src.get())
print("输出位置显示：", app.var_out.get())
print("弹窗序列：", [e[0] for e in events], "（期望 ['info','ask']）")

ok = True
for f in DSTS:
    e = os.path.isfile(f)
    ok = ok and e
    print("输出文件存在：", os.path.basename(f), e)
if ok:
    ws = openpyxl.load_workbook(DSTS[0])["物料清单-展开"]
    hdr = [ws.cell(row=1, column=c).value for c in (17, 20, 21)]
    print("结果表头 17/20/21 =", hdr)
    print("结果表行数 =", ws.max_row - 1)
    blankp = all(ws.cell(row=r, column=20).value is None for r in range(2, ws.max_row + 1))
    blanka = all(ws.cell(row=r, column=21).value is None for r in range(2, ws.max_row + 1))
    print("含税单价/价税合计 全空：", blankp, blanka)
    print("裁切/表头/留空 全部符合：",
          hdr == [mod.OUT_HEADERS[16], "含税单价", "价税合计"] and blankp and blanka and ok)
grab(root, "ui_2_done.png")
root.destroy()
print("界面冒烟测试结束，完成标志 =", state["done"])
sys.exit(0 if state["done"] and ok else 1)
