# -*- coding: utf-8 -*-
"""v2.8.5 冒烟测试：不弹窗打扰用户（窗口放到屏幕外），验证滚动/日志/预览链路无异常。"""
import os
import sys
import time
import importlib.util
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
TARGET = os.path.join(HERE, "account_v2.8.5.py")

spec = importlib.util.spec_from_file_location("account_v285", TARGET)
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)

print("IMPORT_OK")

import tkinter as tk

if mod.HAS_TKDND:
    root = mod.TkinterDnD.Tk()
else:
    root = tk.Tk()
root.geometry("980x950+4000+4000")   # 屏幕外，避免打扰

app = mod.ModernCostCleanerApp(root)
root.update()
print("APP_OK title=", root.title())
print("tree class =", app.tree_preview.winfo_class())

# --- 1) Sheet 勾选区批量重建 ---
app.sheet_infos = {}
for i in range(2, 22):
    app.sheet_infos["Sheet%d" % i] = {
        "col_letters": ["A", "B", "C", "D", "E", "F", "G", "H"],
        "raw_rows": [[("c%d_%d" % (r, c)) for c in range(8)] for r in range(7)],
        "dropdown_options": ["[A] 料号", "[B] 名称", "[C] 数量", "[D] 单价", "[E] 金额"],
        "auto_code": "A", "auto_price": "D", "auto_amount": "E",
        "code_col": "A", "price_col": "D", "amount_col": "E",
        "bom_type": "manual",
    }
app.render_sheet_checkboxes(list(app.sheet_infos.keys()))
root.update()
print("CHECKBOX_OK count=", len(app.sheet_checkbox_vars))

# --- 2) 手工 BOM 预览切换 + 去重 ---
app._preview_sheet("Sheet5")
root.update()
sig1 = app._manual_preview_sig
app._preview_sheet("Sheet5")
root.update()
print("PREVIEW_OK visible=", app.manual_preview_visible,
      "dedupe_same=", sig1 == app._manual_preview_sig,
      "rows=", len(app.manual_preview_tree.get_children()))

app._preview_sheet("Sheet9")
root.update()
print("PREVIEW_SWITCH_OK sig_changed=", sig1 != app._manual_preview_sig)

# --- 3) 价格库透视渲染 + 去重 + clear ---
db_rows = [[("x%d_%d" % (r, c)) for c in range(10)] for r in range(12)]
app.render_preview_grid(["A", "B", "C", "D", "E", "F", "G", "H", "I", "J"], db_rows)
root.update()
print("DBPREVIEW_OK rows=", len(app.tree_preview.get_children()),
      "cols=", app.tree_preview["columns"])
app.clear_preview()
root.update()
print("CLEAR_PREVIEW_OK rows=", len(app.tree_preview.get_children()))

# --- 4) 滚动区校准 + 拖动冻结 + 滚动条显隐 ---
app._update_scrollregion(force=True)
root.update()
print("SCROLLREGION1 =", app._last_scrollregion, "sb_visible=", app._sb_visible)
app._begin_scroll_drag()
frozen_before = app._scroll_frozen
before = app._last_scrollregion
app.main_frame.event_generate("<Configure>")
root.update()
print("DRAG_FROZEN_OK frozen=", frozen_before, "region_unchanged=", before == app._last_scrollregion)
app._end_scroll_drag()
root.update()
print("DRAG_END_OK frozen=", app._scroll_frozen)

# 收起所有卡片内容 -> 滚动条应自动隐藏
app._hide_manual_bom_preview()
app.render_sheet_checkboxes(["(选择 Excel 后在此处勾选 Sheet)"])
try:
    app.manual_preview_card.pack_forget()
except Exception:
    pass
app._update_scrollregion(force=True)
root.update()
print("SB_AUTOHIDE_CHECK content_h=", app._content_height(),
      "viewport_h=", app.main_canvas.winfo_height(), "sb_visible=", app._sb_visible)

# 还原到有内容状态
app.render_sheet_checkboxes(list(app.sheet_infos.keys()))
app._preview_sheet("Sheet5")
app._update_scrollregion(force=True)
root.update()
print("SB_RESTORE sb_visible=", app._sb_visible, "region=", app._last_scrollregion)


# --- 5) 滚轮路由 ---
class FakeEvt(object):
    def __init__(self, x, y, delta):
        self.x_root = x
        self.y_root = y
        self.delta = delta
        self.widget = app.main_canvas


tx = app.tree_preview.winfo_rootx() + 30
ty = app.tree_preview.winfo_rooty() + 20
r1 = app._on_global_wheel(FakeEvt(tx, ty, -120))
print("WHEEL_OVER_TREE ->", r1)

cx = app.main_canvas.winfo_rootx() + 30
cy = app.main_canvas.winfo_rooty() + 5
before_pos = app.main_canvas.canvasy(0)
app._on_global_wheel(FakeEvt(cx, cy, -120))
root.update()
after_pos = app.main_canvas.canvasy(0)
print("WHEEL_OVER_CANVAS dy=", round(after_pos - before_pos, 2), "(负值=向下滚)")

# --- 6) 日志洪泛 + 限长 ---
for i in range(6000):
    app.log("压力日志 %d" % i)
t0 = time.time()
for _ in range(30):
    root.update()
    time.sleep(0.01)
app._flush_logs()
root.update()
lines = int(str(app.log_text.index("end-1c")).split(".")[0])
print("LOG_OK lines=", lines, "max=", app.LOG_MAX_LINES, "queue_left=", app._log_queue.qsize())

# --- 7) inspect 缓存 ---
mod.clear_inspect_cache()
print("CACHE_API_OK")

root.destroy()
print("ALL_OK")
