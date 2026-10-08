# -*- coding: utf-8 -*-
"""v2.8.5 真实环境校验：用本机 cleaner_config.json（真实参考库）启动，检查日志有无异常。"""
import os
import importlib.util

HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("account_v285e", os.path.join(HERE, "account_v2.8.5.py"))
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)

import tkinter as tk
root = mod.TkinterDnD.Tk() if mod.HAS_TKDND else tk.Tk()
root.geometry("980x950+4000+4000")
app = mod.ModernCostCleanerApp(root)
root.update()
app._flush_logs()
root.update()

lines = app.log_text.get("1.0", "end-1c")
err = [l for l in lines.splitlines() if ("失败" in l or "Traceback" in l or "异常" in l)]
res = []
res.append("CONFIG dbs=%d" % len(app.price_db_list))
for it in app.price_db_list:
    res.append("  db: %s | code=%s price=%s | exists=%s" % (
        os.path.basename(it.get("path", "")), it.get("code_col"), it.get("price_col"),
        os.path.exists(it.get("path", ""))))
res.append("PREVIEW_ROWS=%d COLS=%s" % (
    len(app.tree_preview.get_children()), app.tree_preview["columns"]))
res.append("COMBO code=%r price=%r" % (app.combo_code.get(), app.combo_price.get()))
res.append("SCROLLREGION=%s sb_visible=%s" % (app._last_scrollregion, app._sb_visible))
res.append("ERROR_LINES=%d" % len(err))
for e in err[:8]:
    res.append("  ! " + e)

with open(os.path.join(HERE, "_realenv_out.txt"), "w", encoding="utf-8") as f:
    f.write("\n".join(res) + "\n")
root.destroy()
