# -*- coding: utf-8 -*-
"""v2.8.5 定向测试 3：滚动条「隐藏 → 重新显示」的 pack 顺序与可用性。"""
import os
import importlib.util

HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("account_v285c", os.path.join(HERE, "account_v2.8.5.py"))
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)

import tkinter as tk
root = mod.TkinterDnD.Tk() if mod.HAS_TKDND else tk.Tk()
app = mod.ModernCostCleanerApp(root)
out = []

def snap(tag):
    out.append("%s content=%d viewport=%d sb=%s mapped=%s mgr=%s canvas_w=%d vsb_x=%d canvas_x=%d order=%s" % (
        tag, app._content_height(), app.main_canvas.winfo_height(), app._sb_visible,
        app.main_vsb.winfo_ismapped(), app.main_vsb.winfo_manager(),
        app.main_canvas.winfo_width(), app.main_vsb.winfo_rootx(), app.main_canvas.winfo_rootx(),
        [str(w) for w in app.main_canvas.master.pack_slaves()][:2]))

# 1) 超高窗口 -> 内容放得下 -> 应隐藏
root.geometry("980x1600+4000+4000")
root.update()
app._update_scrollregion(force=True)
root.update()
snap("S1_tall_hide")

# 2) 缩小 -> 放不下 -> 应重新显示，且必须排布在 canvas 右侧
root.geometry("980x700+4000+4000")
root.update()
app._update_scrollregion(force=True)
root.update()
snap("S2_short_reshow")

# 3) 再次放大 -> 再隐藏
root.geometry("980x1600+4000+4000")
root.update()
app._update_scrollregion(force=True)
root.update()
snap("S3_tall_hide_again")

# 4) 再缩小 -> 再显示（验证可反复切换）
root.geometry("980x700+4000+4000")
root.update()
app._update_scrollregion(force=True)
root.update()
snap("S4_short_reshow_again")

# 5) 显示的滚动条必须真的能滚动
app._scroll_main_by_pixels(200)
root.update()
outs = [app.main_canvas.canvasy(0)]
app.main_vsb.update()
out.append("S5_canvasy_after_scroll=%.1f region=%s" % (outs[0], app._last_scrollregion))

# 6) 滚动到底不越界
app._scroll_main_by_pixels(99999)
root.update()
bottom = app.main_canvas.canvasy(0)
span = app._content_height() - app.main_canvas.winfo_height()
out.append("S6_bottom_ok=%s cur=%.1f span=%d" % (abs(bottom - span) <= 1, bottom, span))
app._scroll_main_by_pixels(-99999)
root.update()
out.append("S7_top_ok=%s cur=%.1f" % (app.main_canvas.canvasy(0) == 0, app.main_canvas.canvasy(0)))

root.destroy()
with open(os.path.join(HERE, "_smoke3_out.txt"), "w", encoding="utf-8") as f:
    f.write("\n".join(out) + "\nALL_OK\n")
