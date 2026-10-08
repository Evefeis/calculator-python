# -*- coding: utf-8 -*-
"""人工维护的 PACK-EU 表：能否用「物料编码 -> 品类字典」复现 FH-PLUS-EU 基准列"""
import os, sys, openpyxl
from collections import OrderedDict

import importlib.util
_spec = importlib.util.spec_from_file_location(
    "acc117", r"D:\calculator_python\pythonProject1\account_v1.1.7.py")
m = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(m)
print("字典命中路径:", m.find_category_dict())
entries = m.load_category_dict()
print("字典条数:", len(entries))

SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
wb = openpyxl.load_workbook(SRC, data_only=True)

CAND = ['PACK-EU-非加热20007-带消防', 'PACK-EU-非加热20002-不带消防',
        'PACK-EU-GX-加热20006-带消防(40g)', 'PACK-EU-加热20003-不带消防']

BASE = {"PCBA":112.3045,"包材":67.9396,"电气":14.5,"辅材":52.3415,"结构":522.82,
        "连接器":39.404,"铜铝排":11.8,"线束":70.32,"消防":25,"总计":916.4296}

def num(v):
    if v is None: return None
    if isinstance(v, (int, float)): return float(v)
    try: return float(str(v).replace(",", "").strip())
    except Exception: return None

for name in CAND:
    ws = wb[name]
    print("=" * 100)
    print(f"### {name!r}")
    # 定位表头行（含「物料编码」）
    hrow = None
    for r in range(1, 6):
        vals = [str(ws.cell(row=r, column=c).value or "") for c in range(1, 45)]
        if any("物料编码" in v for v in vals):
            hrow = r
            break
    print("表头行:", hrow)
    hdr = {}
    for c in range(1, 45):
        v = ws.cell(row=hrow, column=c).value
        if v is not None:
            hdr.setdefault(str(v).strip().replace("\n", ""), c)
    print("表头:", hdr)
    c_code = hdr.get("物料编码") or hdr.get("物料编码（涂绿色表示已核对MBO…")
    c_tot  = hdr.get("总价") or hdr.get("更新后总价")
    c_upd  = hdr.get("更新后总价")
    c_qty  = hdr.get("数量")
    c_name = hdr.get("品名")
    print(f"  列: code={c_code} name={c_name} qty={c_qty} 总价={c_tot} 更新后总价={c_upd}")

    last = 0
    for r in range(1, 300):
        if any(ws.cell(row=r, column=c).value is not None for c in range(1, 45)):
            last = r
    n_fill = 0; tot_all = 0.0; tot_upd = 0.0
    agg, unmatched = OrderedDict(), []
    for r in range(hrow + 1, last + 1):
        code = ws.cell(row=r, column=c_code).value
        if code is None: continue
        code = str(code).strip()
        a = num(ws.cell(row=r, column=c_tot).value) if c_tot else None
        if a is not None:
            n_fill += 1; tot_all += a
            cat = m.lookup_category(entries, code)
            if cat is None: unmatched.append((code, a))
            else: agg[cat] = agg.get(cat, 0.0) + a
    print(f"  有总价的行数={n_fill}  总价合计={round(tot_all,6)}")
    print(f"  按字典分类汇总（{len(agg)} 类，未匹配 {len(unmatched)} 行）:")
    for k, v in sorted(agg.items(), key=lambda x: -x[1]):
        b = BASE.get(k)
        tag = "" if b is None else ("  OK" if abs(v-b) < 1e-6 else f"  ≠基准{b}")
        print(f"    {k:<8} {round(v,6):>12}{tag}")
    if unmatched:
        print("  未匹配样例:", unmatched[:8])
wb.close()
