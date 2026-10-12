# -*- coding: utf-8 -*-
"""下拉改版取证：抓「供应商下拉」展开/收起（浅色 + 深色）的窗口实拍图。

用法：python shot_dropdown.py   → 输出到 视觉校验_下拉改版\
（v2.3.7 起改为页内展开时新增，用来核对观感。）"""
import importlib.util
import os
import sys
import tkinter as tk

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, '研发工具箱v2.3.7.py')
sys.argv = ['probe']
spec = importlib.util.spec_from_file_location('tbprobe3', SRC)
m = importlib.util.module_from_spec(spec)
sys.modules['tbprobe3'] = m
spec.loader.exec_module(m)

NAMES = ['三河同飞制冷股份有限公司', '上海优联智造科技有限公司', '上海惊蛰仲源电子科技有限公司',
         '上海汇祯电子科技有限公司', '上海铁人消防成套设备有限公司', '东莞市千辉五金电子有限公司',
         '众科技（江苏）有限公司', '句容朗锐声电子科技有限公司', '南京中车浦镇海泰制动设备有限公司',
         '南京华士电子科技有限公司', '南通江海储能技术有限公司']

root = tk.Tk()
app = m.ToolBoxApp(root)
try:
    app.cfg['preload_embeds'] = False
    app._preload_pending = None
except Exception:
    pass
app.apply_theme('light', persist=False)
root.geometry('1440x920+40+20')
for _ in range(20):
    root.update_idletasks()
    root.update()
app.switch('po')
for _ in range(25):
    root.update_idletasks()
    root.update()

dd = app.sup_dropdown
dd.set_values(NAMES)
for _ in range(5):
    root.update()
dd._open_panel()
for _ in range(10):
    root.update_idletasks()
    root.update()

out_dir = os.path.join(HERE, '视觉校验_下拉改版')
os.makedirs(out_dir, exist_ok=True)
p1 = os.path.join(out_dir, 'dd_open.png')
m._capture_window(root.winfo_id(), p1)
print('展开态 ->', p1, os.path.getsize(p1), 'B')

dd._close_panel()
for _ in range(6):
    root.update_idletasks()
    root.update()
p2 = os.path.join(out_dir, 'dd_closed.png')
m._capture_window(root.winfo_id(), p2)
print('收起态 ->', p2, os.path.getsize(p2), 'B')

# 深色主题也看一眼（切主题会重建界面，必须重新取实例）
app.apply_theme('dark', persist=False)
for _ in range(12):
    root.update_idletasks()
    root.update()
dd2 = app.sup_dropdown
dd2.set_values(NAMES)
for _ in range(4):
    root.update()
dd2._open_panel()
for _ in range(10):
    root.update_idletasks()
    root.update()
p3 = os.path.join(out_dir, 'dd_open_dark.png')
m._capture_window(root.winfo_id(), p3)
print('深色展开 ->', p3, os.path.getsize(p3), 'B')

try:
    root.destroy()
except Exception:
    pass
