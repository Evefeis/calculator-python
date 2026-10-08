# -*- coding: utf-8 -*-
"""交叉核对：人工表里手填的「品类」列 vs 我们的品类映射字典"""
import openpyxl
from collections import OrderedDict
import importlib.util
_spec = importlib.util.spec_from_file_location(
    "acc117", r"D:/calculator_python/pythonProject1/account_v1.1.7.py")
m = importlib.util.module_from_spec(_spec); _spec.loader.exec_module(m)
entries = m.load_category_dict()
KNOWN = set(m.CATEGORY_FIXED_ORDER)

SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
wb = openpyxl.load_workbook(SRC, data_only=True)

agree = OrderedDict()   # (手填, 字典) -> [次数, 样例]
disagree = []
n_cls_sheets = 0
all_pairs = OrderedDict()

for name in wb.sheetnames:
    ws = wb[name]
    # 找表头行 + 品类列 + 物料编码列
    hrow = c_cls = c_code = None
    for r in range(1, 6):
        for c in range(1, min(ws.max_column, 46) + 1):
            v = ws.cell(row=r, column=c).value
            if v is None: continue
            s = str(v).strip().replace("\n", "")
            if s == "品类" and c_cls is None:
                hrow, c_cls = r, c
        if c_cls is not None:
            for c in range(1, min(ws.max_column, 46) + 1):
                v = ws.cell(row=hrow, column=c).value
                if v and ("物料编码" in str(v) or "料品编码" in str(v)):
                    c_code = c; break
            break
    if c_cls is None or c_code is None:
        continue
    n_cls_sheets += 1
    print(f"--- sheet {name!r} 表头行={hrow} 品类列={c_cls} 编码列={c_code}")
    for r in range(hrow + 1, min(ws.max_row, 400) + 1):
        code = ws.cell(row=r, column=c_code).value
        v = ws.cell(row=r, column=c_cls).value
        if code is None or v is None: continue
        man = str(v).strip()
        if man not in KNOWN:      # 手填不是 11 类之一（可能填了别的）
            continue
        code = str(code).strip()
        dic = m.lookup_category(entries, code)
        all_pairs.setdefault(code, (man, dic))
        key = (man, dic or "(未匹配)")
        if dic == man:
            rec = agree.setdefault(key, [0, code]); rec[0] += 1
        else:
            disagree.append((name, r, code, man, dic or "(未匹配)"))

print(f"\n含「品类」列的 sheet 数: {n_cls_sheets}")
print(f"可比对料号数: {len(all_pairs)}")
n_ag = sum(v[0] for v in agree.values())
print(f"一致 {n_ag} / 不一致 {len(disagree)} → 一致率 {n_ag/(n_ag+len(disagree))*100:.1f}%")
print("\n不一致明细（手填品类 vs 字典）：")
for x in disagree:
    print(f"  {x[0][:28]:<30} r{x[1]:<4} {x[2]:<18} 手填={x[3]:<6} 字典={x[4]}")
print("\n不一致的手填→字典 组合统计：")
comb = OrderedDict()
for x in disagree:
    comb[(x[3], x[4])] = comb.get((x[3], x[4]), 0) + 1
for k, v in sorted(comb.items(), key=lambda x: -x[1]):
    print(f"  手填 {k[0]:<6} → 字典 {k[1]:<8} : {v} 次")
wb.close()
