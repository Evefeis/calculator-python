# -*- coding: utf-8 -*-
"""v2.8.5 定向测试 2：滚动条自动显隐、日志限长、真实切换 Sheet 时的重新渲染。"""
import os
import sys
import time
import importlib.util

HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("account_v285b", os.path.join(HERE, "account_v2.8.5.py"))
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)

import tkinter as tk
root = mod.TkinterDnD.Tk() if mod.HAS_TKDND else tk.Tk()
root.geometry("980x1400+4000+4000")
app = mod.ModernCostCleanerApp(root)
root.update()

out = []

def sheet_info(tag):
    return {
        "col_letters": ["A", "B", "C", "D"],
        "raw_rows": [[("%s-%d-%d" % (tag, r, c)) for c in range(4)] for r in range(6)],
        "dropdown_options": ["[A] 料号", "[B] 名称", "[C] 数量", "[D] 单价"],
        "auto_code": "A", "auto_price": "D", "auto_amount": "", "bom_type": "manual",
    }

# --- A) 窗口很高（内容放不下 / 放得下）时滚动条自动显隐 ---
app.sheet_infos = {"S1": sheet_info("a"), "S2": sheet_info("b")}
app.render_sheet_checkboxes(["S1", "S2"])
app._preview_sheet("S1")
app._update_scrollregion(force=True)
root.update()
out.append("A1 tall_window content=%d viewport=%d sb=%s" % (
    app._content_height(), app.main_canvas.winfo_height(), app._sb_visible))

root.geometry("980x760+4000+4000")
root.update()
app._update_scrollregion(force=True)
root.update()
out.append("A2 short_window content=%d viewport=%d sb=%s" % (
    app._content_height(), app.main_canvas.winfo_height(), app._sb_visible))
# 再放大，验证 pack(before=canvas) 能正确复原
root.geometry("980x1400+4000+4000")
root.update()
app._preview_sheet("S1")
app._update_scrollregion(force=True)
root.update()
out.append("A3 back_to_tall sb=%s canvas_w=%d" % (app._sb_visible, app.main_canvas.winfo_width()))

# --- B) 真实切换 Sheet 应重新渲染 ---
app._preview_sheet("S2")
root.update()
rows = app.manual_preview_tree.item(app.manual_preview_tree.get_children()[0], "values")
out.append("B1 switch_to_S2 first_row=%s" % (rows,))
app._preview_sheet("S1")
root.update()
rows = app.manual_preview_tree.item(app.manual_preview_tree.get_children()[0], "values")
out.append("B2 switch_back_S1 first_row=%s" % (rows,))
app._preview_sheet("S1")
root.update()
out.append("B3 same_sheet_rows=%d" % len(app.manual_preview_tree.get_children()))

# --- C) 日志限长 ---
for i in range(9000):
    app.log("L%d" % i)
for _ in range(40):
    app._flush_logs()
root.update()
lines = int(str(app.log_text.index("end-1c")).split(".")[0])
first_line = app.log_text.get("1.0", "1.end")
out.append("C1 lines=%d max=%d queue=%d" % (lines, app.LOG_MAX_LINES, app._log_queue.qsize()))
out.append("C2 head_trimmed=%s" % (("L0" not in first_line),))

# --- D) 清理 ---
app._clear_log()
root.update()
out.append("D1 after_clear_lines=%d queue=%d" % (
    int(str(app.log_text.index("end-1c")).split(".")[0]), app._log_queue.qsize()))

root.destroy()
with open(os.path.join(HERE, "_smoke2_out.txt"), "w", encoding="utf-8") as f:
    f.write("\n".join(out) + "\nALL_OK\n")
