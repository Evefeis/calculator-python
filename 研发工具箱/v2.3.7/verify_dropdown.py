# -*- coding: utf-8 -*-
"""一次性功能实测：验证「供应商下拉」已改成页内展开、且面板内滚轮真的能用。
跑完即删。"""
import importlib.util
import os
import sys
import tkinter as tk

SRC = os.path.join(os.path.dirname(os.path.abspath(__file__)), '研发工具箱v2.3.7.py')
sys.argv = ['probe']
spec = importlib.util.spec_from_file_location('tbprobe2', SRC)
m = importlib.util.module_from_spec(spec)
sys.modules['tbprobe2'] = m
spec.loader.exec_module(m)

ok, fail = [], []


def chk(name, cond, extra=''):
    (ok if cond else fail).append('%s %s' % (name, extra))
    print('  %s %s %s' % ('✓' if cond else '✗', name, extra))


NAMES = ['三河同飞制冷股份有限公司', '上海优联智造科技有限公司', '上海惊蛰仲源电子科技有限公司',
         '上海汇祯电子科技有限公司', '上海铁人消防成套设备有限公司', '东莞市千辉五金电子有限公司',
         '众科技（江苏）有限公司', '句容朗锐声电子科技有限公司', '南京中车浦镇海泰制动设备有限公司',
         '南京华士电子科技有限公司', '南通江海储能技术有限公司', '厦门宏发电声股份有限公司',
         '宁波三星医疗电气股份有限公司', '宁波均胜群英汽车饰件有限公司', '安徽中鼎密封件股份有限公司',
         '安徽皖仪科技股份有限公司', '常州武进中瑞电子科技股份有限公司', '广东天诚密封件股份有限公司',
         '广州市白云化工实业有限公司', '张家港中集圣达因低温装备有限公司', '成都宏明双新科技股份有限公司',
         '无锡会通轻质材料股份有限公司', '江苏中天科技股份有限公司', '江苏亨通线缆科技有限公司',
         '江西三川智慧科技股份有限公司', '深圳市长盈精密技术股份有限公司']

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
row = dd.frame.master
box = row.master
c3 = box.master
body = c3.master

print('--- 结构 ---')
chk('面板初始未创建', dd.panel is None)
chk('触发框挂在 sup_row 上', row is not box)
chk('sup_row 在 sup_box 里', row.master is box)
chk('sup_box 在卡片3里', box.master is c3)

dd.set_values(NAMES)
for _ in range(5):
    root.update()
chk('候选值 26 个 / 默认全选', len(dd.values) == 26 and len(dd.get_selected()) == 26,
    '(%d / %d)' % (len(dd.values), len(dd.get_selected())))

dd._open_panel()
for _ in range(8):
    root.update_idletasks()
    root.update()

print('--- 展开形态 ---')
chk('面板已创建并显示', dd.panel is not None and dd.panel.winfo_ismapped())
chk('面板是同一个窗口的子控件（不是独立窗）',
    dd.panel.winfo_toplevel() is root, '-> %s' % dd.panel.winfo_toplevel())
chk('面板控件类是 Frame（不是 Toplevel）', dd.panel.winfo_class() == 'Frame',
    '-> %s' % dd.panel.winfo_class())
chk('面板挂在 sup_box 里（第二行撑开）', dd.panel.master is box)
chk('箭头已翻成 ▲', dd.arrow.cget('text') == '▲')
chk('触发框边框跟主题走（不是额外黑框）',
    str(dd.frame.cget('highlightbackground')).lower() == str(m.C_BORDER).lower(),
    '-> %s' % dd.frame.cget('highlightbackground'))
chk('展开面板边框跟主题走（不是额外黑框）',
    str(dd.panel.cget('highlightbackground')).lower() == str(m.C_BORDER).lower(),
    '-> %s' % dd.panel.cget('highlightbackground'))

print('--- 滚轮 ---')
rows = [w for w in dd._list_inner.winfo_children() if w.winfo_class() == 'Checkbutton']
chk('列表行数 = 26', len(rows) == 26, '(%d)' % len(rows))
no_wheel = [w for w in rows if '<MouseWheel>' not in w.bind()]
chk('每一行都挂了 <MouseWheel>', not no_wheel, '未挂 %d 个' % len(no_wheel))
for extra in (dd.panel, dd._list_inner, dd._cv):
    if '<MouseWheel>' not in extra.bind():
        chk('容器 %s 挂了滚轮' % extra.winfo_class(), False)
        break
else:
    chk('面板/内层/画布都挂了滚轮', True)

before = dd._cv.yview()
rows[20].event_generate('<MouseWheel>', delta=-120)
for _ in range(3):
    root.update()
after = dd._cv.yview()
chk('在复选框上滚轮 → 列表真的滚动了', after != before,
    '%.4f -> %.4f' % (before[0], after[0]))
before = after
rows[20].event_generate('<MouseWheel>', delta=120)
for _ in range(3):
    root.update()
after = dd._cv.yview()
chk('反向滚轮 → 回滚', after != before, '%.4f -> %.4f' % (before[0], after[0]))


class _Ev(object):
    delta = -120


chk("滚轮处理函数返回 'break'（不穿透）", dd._on_wheel(_Ev()) == 'break')

print('--- 几何 / 不裁切 ---')
win_top = root.winfo_rooty()
win_h = root.winfo_height()
panel_bottom = dd.panel.winfo_rooty() + dd.panel.winfo_height()
dock = (m._DOCK_BOX.get('docks') or [None])[0]
dock_top = dock.winfo_rooty() if dock is not None else win_top + win_h
print('  窗口 %dx%d / 面板底 %d / dock 顶 %d / 距离 %d'
      % (root.winfo_width(), win_h, panel_bottom, dock_top, dock_top - panel_bottom))
chk('面板没有被窗口底裁掉', panel_bottom <= win_top + win_h)
chk('面板没有压到 dock', panel_bottom <= dock_top)
chk('列表高度在 90~260 之间',
    dd.LIST_MIN_H <= dd._cv.winfo_height() <= dd.LIST_MAX_H,
    '-> %d' % dd._cv.winfo_height())

print('--- 收起 ---')
dd._close_panel()
for _ in range(3):
    root.update()
chk('收起后不再显示', not dd.panel.winfo_ismapped())
chk('箭头回到 ▼', dd.arrow.cget('text') == '▼')

# 点外面自动收起
dd._open_panel()
for _ in range(3):
    root.update()
dd._on_global_click(type('E', (), {'widget': dd._list_inner.winfo_children()[0]})())
chk('点面板内 → 不收起', dd.panel.winfo_ismapped())
dd._on_global_click(type('E', (), {'widget': c3})())
chk('点面板外 → 自动收起', not dd.panel.winfo_ismapped())

print('--- 切主题后边框仍在（防止被主题归一化冲掉）---')
app.apply_theme('dark', persist=False)
for _ in range(12):
    root.update_idletasks()
    root.update()
dd2 = app.sup_dropdown          # 切主题会重建界面，必须重新取实例
dd2.set_values(NAMES)
for _ in range(4):
    root.update()
dd2._open_panel()
for _ in range(8):
    root.update_idletasks()
    root.update()
chk('深色下触发框边框仍跟主题走',
    str(dd2.frame.cget('highlightbackground')).lower() == str(m.C_BORDER).lower(),
    '-> %s' % dd2.frame.cget('highlightbackground'))
chk('深色下展开面板边框仍跟主题走',
    str(dd2.panel.cget('highlightbackground')).lower() == str(m.C_BORDER).lower(),
    '-> %s' % dd2.panel.cget('highlightbackground'))
chk('深色下复选框底色跟卡片走（不是白块）',
    str(dd2._list_inner.winfo_children()[0].cget('selectcolor'))
    == str(dd2.panel.cget('bg')))

try:
    root.destroy()
except Exception:
    pass

print('\n通过 %d / 失败 %d' % (len(ok), len(fail)))
if fail:
    print('失败项：')
    for f in fail:
        print('  -', f)
sys.exit(1 if fail else 0)
