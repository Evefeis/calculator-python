# -*- coding: utf-8 -*-
"""v2.8.5 定向测试 4：验证滚轮命中判定（winfo_containing）与内层表格真实滚动。"""
import os
import importlib.util

HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("account_v285d", os.path.join(HERE, "account_v2.8.5.py"))
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)

import tkinter as tk
root = mod.TkinterDnD.Tk() if mod.HAS_TKDND else tk.Tk()
root.geometry("980x820+4000+4000")
app = mod.ModernCostCleanerApp(root)
root.update()
out = []

# 给两个内部表格塞满数据
rows = [[("v%d_%d" % (r, c)) for c in range(8)] for r in range(40)]
app.render_preview_grid(["A", "B", "C", "D", "E", "F", "G", "H"], rows)
root.update()


class FakeEvt(object):
    def __init__(self, x, y, delta, widget):
        self.x_root = x
        self.y_root = y
        self.delta = delta
        self.widget = widget


def probe(tag, widget):
    x = widget.winfo_rootx() + 20
    y = widget.winfo_rooty() + 15
    got = root.winfo_containing(x, y)
    out.append("%s containing=%s (%s)" % (tag, str(got), type(got).__name__ if got else "-"))
    return x, y


# 1) 命中判定
tx, ty = probe("P1_tree_preview", app.tree_preview)
cx, cy = probe("P2_canvas", app.main_canvas)
lx, ly = probe("P3_log_text", app.log_text)

# 2) 内层表格滚动：滚轮后 treeview 的 yview 应变化，外层 canvas 不应变化
app.tree_preview.yview_moveto(0)
root.update()
canvas_before = app.main_canvas.canvasy(0)
app._on_global_wheel(FakeEvt(tx, ty, -120, app.tree_preview))
root.update()
out.append("T1 tree_yview=%s canvas_delta=%.1f" % (
    tuple(round(v, 3) for v in app.tree_preview.yview()), app.main_canvas.canvasy(0) - canvas_before))

# 3) 日志框滚动：应滚日志，不动外层
app.log_text.yview_moveto(0)
root.update()
canvas_before = app.main_canvas.canvasy(0)
app._on_global_wheel(FakeEvt(lx, ly, -120, app.log_text))
root.update()
out.append("T2 text_yview=%s canvas_delta=%.1f" % (
    tuple(round(v, 3) for v in app.log_text.yview()), app.main_canvas.canvasy(0) - canvas_before))

# 4) 空白画布区滚动：应滚外层
canvas_before = app.main_canvas.canvasy(0)
app._on_global_wheel(FakeEvt(cx, cy, -120, app.main_canvas))
root.update()
out.append("T3 canvas_delta=%.1f tree_delta=%.4f" % (
    app.main_canvas.canvasy(0) - canvas_before,
    app.tree_preview.yview()[0]))

# 5) 类级默认绑定是否已摘除（避免一次滚轮滚两处）
for cls in ("Treeview", "Text", "TkText"):
    out.append("B_%s wheel_bind_empty=%s" % (cls, not bool(root.bind_class(cls, "<MouseWheel>"))))

root.destroy()
with open(os.path.join(HERE, "_smoke4_out.txt"), "w", encoding="utf-8") as f:
    f.write("\n".join(out) + "\nALL_OK\n")
