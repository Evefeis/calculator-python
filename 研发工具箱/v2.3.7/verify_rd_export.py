# -*- coding: utf-8 -*-
"""研发订单导出端到端验证（v2.3.7 追加改版）。

不看源码、看**产出的 xlsx**：用真实源表跑一遍 clean_table，
再分别走两条导出路径，然后逐格核对
  ① 两条路径的导出表边框都是黑色细线（FF000000）；
  ② 每个 sheet 的表头最后一列都是「交期」，且该列所有数据行都是空的。

跑法：<venv-python> verify_rd_export.py
输出：out_rd_test/（过程产物，.gitignore 已挡，不进版本库）
"""
import importlib.util
import json
import os
import shutil
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, '研发工具箱v2.3.7.py')
PO_SRC = os.path.join(HERE, '工具源码', 'everyweek_RD_PO.py')
OUT = os.path.join(HERE, 'out_rd_test')

sys.argv = ['probe']
spec = importlib.util.spec_from_file_location('tbexport', SRC)
m = importlib.util.module_from_spec(spec)
sys.modules['tbexport'] = m
spec.loader.exec_module(m)

import pandas as pd

ok, fail = [], []


def chk(name, cond, extra=''):
    (ok if cond else fail).append(name)
    print('  %s %s %s' % ('✓' if cond else '✗', name, extra))


ORDER = ['上海', '仪征', '仪征委外', '合肥', '合肥委外']
# ★ 黑框必须是 8 位 ARGB：'000000' 会被 openpyxl 补成 '00000000'（alpha=00），
#   部分渲染器当没边框 —— 见 fix_border_argb_v237.py。
BLACK = 'FF000000'


def border_of(cell):
    b = cell.border
    colors = set()
    styles = set()
    for s in (b.left, b.right, b.top, b.bottom):
        styles.add(s.style)
        colors.add(s.color.rgb if (s.color is not None) else None)
    return styles, colors


def read_sheet(path, sheet=None):
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet] if sheet else wb.active
    return wb, ws


# ─────────────────────────────────────────── 1. 真实源表 -> 清洗
cfg_path = os.path.join(HERE, 'toolbox_config.json')
cfg = json.load(open(cfg_path, encoding='utf-8')) if os.path.exists(cfg_path) else {}
files = [p for p in cfg.get('po_files', []) if os.path.exists(p)]
print('源表 %d 个：' % len(files))
for p in files:
    print('   %s  (%.1f MB)' % (os.path.basename(p), os.path.getsize(p) / 1048576.0))
if not files:
    sys.exit('✗ 配置里没有可用的源表')

po_tool = [t for t in m.TOOLS if t['key'] == 'po'][0]
ns = m.load_tool_namespace(po_tool, PO_SRC)
clean_table, fmt_ws = ns['clean_table'], ns['format_worksheet']
match_type = ns['match_table_type']

bucket = {k: [] for k in ORDER}
for fp in files:
    ftype = match_type(os.path.basename(fp))
    for sh in pd.ExcelFile(fp).sheet_names:
        mt = match_type(sh) or ftype
        if not mt:
            continue
        try:
            df = pd.read_excel(fp, sheet_name=sh, skiprows=1)
        except Exception:
            continue
        if df is None or df.empty:
            continue
        df.columns = df.columns.astype(str).str.strip()
        c = clean_table(df, mt)
        if not c.empty:
            bucket[mt].append(c)
            print('   + %-6s %-8s %4d 行' % (os.path.basename(fp)[14:22], sh, len(c)))

if not any(bucket.values()):
    sys.exit('✗ 没有清洗出任何数据')

merged = {k: (pd.concat(v, ignore_index=True) if v else None) for k, v in bucket.items()}
for k in ORDER:
    if merged[k] is not None:
        cols = list(merged[k].columns)
        print('   %-6s %3d 行 / %2d 列  末列=%s' % (k, len(merged[k]), len(cols), cols[-1]))

# ─────────────────────────────────────────── 2. 导出（合并总表 + 按供应商拆分）
if os.path.isdir(OUT):
    shutil.rmtree(OUT)
os.makedirs(OUT, exist_ok=True)

merged_path = os.path.join(OUT, '合并总表_研发订单.xlsx')
with pd.ExcelWriter(merged_path, engine='openpyxl') as writer:
    for sn in ORDER:
        if merged[sn] is not None:
            merged[sn].to_excel(writer, sheet_name=sn, index=False)
            fmt_ws(writer.sheets[sn])
print('\n合并总表 -> %s' % merged_path)

# 挑两个供应商做拆分导出
sups = []
for k in ORDER:
    if merged[k] is None:
        continue
    col = m._find_supplier_col(merged[k])
    if not col:
        continue
    for v in merged[k][col].astype(str).str.strip().unique():
        if v and v.lower() != 'nan' and v not in sups:
            sups.append(v)
picked = sups[:2]
print('拆分导出抽样供应商：%s' % picked)
split_files = m.export_by_supplier(merged, OUT, picked, on_log=lambda s: print('   ' + s))

# ─────────────────────────────────────────── 3. 核对合并总表
print('\n── A. 合并总表 ──')
wb = openpyxl.load_workbook(merged_path)
for sn in wb.sheetnames:
    ws = wb[sn]
    hdr = [c.value for c in ws[1]]
    chk('sheet「%s」表头末列 = 交期' % sn, hdr[-1] == '交期', '-> %r' % hdr[-1])
    blanks = all((ws.cell(row=r, column=len(hdr)).value or '') == ''
                 for r in range(2, ws.max_row + 1))
    chk('sheet「%s」交期列 %d 行全空' % (sn, ws.max_row - 1), blanks)
    bad = []
    for r in (1, 2, ws.max_row):
        for c in (1, len(hdr), max(1, len(hdr) - 1)):
            styles, colors = border_of(ws.cell(row=r, column=c))
            if styles != {'thin'} or colors != {'FF000000'}:
                bad.append((ws.cell(row=r, column=c).coordinate, styles, colors))
    chk('sheet「%s」边框全黑细线（抽 9 格）' % sn, not bad, str(bad[:2]))
wb.close()

# ─────────────────────────────────────────── 4. 核对拆分导出
print('\n── B. 按供应商拆分 ──')
chk('拆出文件数 = %d' % len(picked), len(split_files) == len(picked),
    '-> %d' % len(split_files))
for fp in split_files:
    wb2, ws2 = read_sheet(fp)
    hdr = [c.value for c in ws2[1]]
    chk('%s 表头末列 = 交期' % os.path.basename(fp), hdr[-1] == '交期',
        '-> %r（共 %d 列）' % (hdr[-1], len(hdr)))
    bad = []
    for r in range(1, ws2.max_row + 1):
        for c in (1, len(hdr)):
            styles, colors = border_of(ws2.cell(row=r, column=c))
            if styles != {'thin'} or colors != {'FF000000'}:
                bad.append((ws2.cell(row=r, column=c).coordinate, styles, colors))
                break
        if bad:
            break
    chk('%s 边框全黑细线' % os.path.basename(fp), not bad, str(bad[:1]))
    n_blank = sum(1 for r in range(2, ws2.max_row + 1)
                  if (ws2.cell(row=r, column=len(hdr)).value or '') == '')
    chk('%s 交期列全空' % os.path.basename(fp),
        n_blank == ws2.max_row - 1, '空 %d / 共 %d' % (n_blank, ws2.max_row - 1))
    wb2.close()

# ─────────────────────────────────────────── 5. 老口径反证：边框不该还是 D1D5DB
print('\n── C. 反证 ──')
wb3, ws3 = read_sheet(merged_path, None)
ws3 = wb3[wb3.sheetnames[0]]
styles, colors = border_of(ws3.cell(row=1, column=1))
chk('边框不再是旧灰 FFD1D5DB', 'FFD1D5DB' not in colors, '-> %s' % colors)
wb3.close()

print('\n通过 %d / 失败 %d' % (len(ok), len(fail)))
if fail:
    print('失败项：')
    for f in fail:
        print('  -', f)
print('\n产出目录：%s' % OUT)
sys.exit(1 if fail else 0)
