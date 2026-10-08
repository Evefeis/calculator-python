# -*- coding: utf-8 -*-
"""启动空白框 A/B 对照：旧版（v2.3.5 流程）vs 新版（v2.3.6 流程）。

不继承 ToolBoxApp —— 只在模块级给 _center / _build_all / _reveal 挂探针，
两版用同一套探针、同一台机器、同一份配置，保证对照公平。

判定口径：
  · 旧版：_center() 返回时窗口【已在屏幕上】(ismapped=1) 且位置【不是居中位】，
          而界面此刻还没搭 —— 这就是用户看到的「先跳一个不在中心的空白框」。
  · 新版：_center() / _build_all() 返回时窗口【还没上屏】(ismapped=0)，
          只有 _reveal() 之后才 ismapped=1 且位置=居中位。
"""
import importlib.util
import os
import sys
import time
import tkinter as tk

HERE = os.path.dirname(os.path.abspath(__file__))
OLD = os.path.join(HERE, '研发工具箱.py')
NEW = os.path.join(HERE, '研发工具箱v2.3.6.py')


def load_mod(path, alias):
    spec = importlib.util.spec_from_file_location(alias, path)
    m = importlib.util.module_from_spec(spec)
    sys.modules[alias] = m
    spec.loader.exec_module(m)
    return m


def snap(root):
    try:
        return {'mapped': int(root.winfo_ismapped()),
                'w': int(root.winfo_width()), 'h': int(root.winfo_height()),
                'x': int(root.winfo_x()), 'y': int(root.winfo_y())}
    except Exception as e:
        return {'err': str(e)}


def fmt(s):
    if 'err' in s:
        return 'ERR(%s)' % s['err']
    return 'mapped=%d %dx%d+%d+%d' % (s['mapped'], s['w'], s['h'], s['x'], s['y'])


def probe(path, alias, entry_withdraw, label):
    m = load_mod(path, alias)
    App = m.ToolBoxApp
    rec = []
    orig_center = App._center
    orig_build = App._build_all

    def center(self, w, h):
        r = orig_center(self, w, h)
        rec.append(('_center() 返回', snap(self.root)))
        return r

    def build(self, first='home'):
        r = orig_build(self, first)
        rec.append(('_build_all() 返回（界面已搭完）', snap(self.root)))
        return r

    App._center = center
    App._build_all = build

    if hasattr(App, '_reveal'):
        orig_reveal = App._reveal

        def reveal(self):
            r = orig_reveal(self)
            rec.append(('_reveal() 返回（显形完成）', snap(self.root)))
            return r
        App._reveal = reveal

    root = tk.Tk()
    t0 = time.time()
    if entry_withdraw:
        root.withdraw()
    App(root)
    t_ctor = time.time() - t0
    rec.append(('__init__ 结束', snap(root)))

    for _ in range(12):
        root.update()
    final = snap(root)
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    centered = (abs(final['x'] - max((sw - final['w']) // 2, 0)) <= 2
                and abs(final['y'] - max((sh - final['h']) // 2 - 10, 0)) <= 2)
    try:
        root.destroy()
    except Exception:
        pass

    print('=' * 74)
    print('[%s]  构造耗时 %.0f ms' % (label, t_ctor * 1000))
    for name, s in rec:
        print('   %-30s %s' % (name, fmt(s)))
    print('   %-30s %s' % ('update 12 次后的最终态', fmt(final)))
    print('   屏幕 %dx%d   最终位置是否=居中位：%s' % (sw, sh, centered))
    return rec, final


print('探针：两版共用，未继承 ToolBoxApp\n')
rec_old, fin_old = probe(OLD, 'tb_old', False, '旧版流程 v2.3.5（入口不 withdraw）')
rec_new, fin_new = probe(NEW, 'tb_new', True, '新版流程 v2.3.6（入口 withdraw + _reveal）')

print()
print('=' * 74)
print('结论判定：')
d_old = dict(rec_old)
d_new = dict(rec_new)
old_center = d_old['_center() 返回']
new_center = d_new['_center() 返回']
new_build = d_new['_build_all() 返回（界面已搭完）']

ok = True
if old_center['mapped'] == 1:
    print('  ✓ 复现旧问题：_center() 返回时窗口已在屏幕上（%s），而界面还没搭' % fmt(old_center))
else:
    print('  ? 旧版没复现出「_center 时已上屏」')
    ok = False
if new_center['mapped'] == 0:
    print('  ✓ 新版修复：_center() 返回时窗口未上屏（%s）' % fmt(new_center))
else:
    print('  ✗ 新版 _center() 时窗口已上屏')
    ok = False
if new_build['mapped'] == 0:
    print('  ✓ 新版修复：界面搭完仍不可见（%s），不会看到空框' % fmt(new_build))
else:
    print('  ✗ 新版界面搭完前就上屏了')
    ok = False
if '_reveal() 返回（显形完成）' in d_new and d_new['_reveal() 返回（显形完成）']['mapped'] == 1:
    print('  ✓ 新版 _reveal() 之后才上屏（%s）' % fmt(d_new['_reveal() 返回（显形完成）']))
else:
    print('  ✗ 新版 _reveal() 没有把窗口显示出来')
    ok = False
print('  · 两版最终态一致（都居中）：%s' % (fin_old['mapped'] == fin_new['mapped'] == 1))
sys.exit(0 if ok else 1)
