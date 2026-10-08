# -*- coding: utf-8 -*-
"""量化 260923 字典校准对 22 份真实报表的影响。

做法：直接读交付出来的字典，把「手填校准」条目摘掉得到「老字典」，
      两套规则对同一批输出文件逐行汇总，比较逐份逐品类的变化。
"""
import os
from collections import OrderedDict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
OUTDIR = os.path.join(HERE, "out_batch_v1.1.7")
DICT = os.path.join(HERE, "品类映射-成本口径.xlsx")
ALIAS = {"结构件": "结构", "铜排": "铜铝排", "电池": "电芯"}

wb = openpyxl.load_workbook(DICT, data_only=True)
ws = wb["品类映射"]
new, cal_codes = [], set()
for r in range(4, ws.max_row + 1):
    pre = ws.cell(row=r, column=1).value
    cat = ws.cell(row=r, column=2).value
    typ = ws.cell(row=r, column=3).value
    if pre is None or typ is None:
        continue
    typ = str(typ).strip()
    if typ not in ("完整编码", "7位精确", "7位多数派", "手填校准", "校准新增", "5位兜底"):
        continue
    pre = str(pre).strip()
    cat = ALIAS.get(str(cat).strip(), str(cat).strip())
    new.append((pre, cat))
    if typ in ("手填校准", "校准新增"):
        cal_codes.add(pre)
wb.close()
old = [(p, c) for p, c in new if p not in cal_codes]
print(f"字典 {len(new)} 条；其中校准条目 {len(cal_codes)} 条 -> 老字典 {len(old)} 条")


def lookup(entries, code):
    c = str(code or "").strip().upper()
    for e in sorted(entries, key=lambda x: -len(x[0])):
        if c.startswith(e[0].upper()):
            return e[1]
    return None


files = sorted(f for f in os.listdir(OUTDIR) if f.endswith(".xlsx") and not f.startswith("~$"))
touched = 0
for f in files:
    wb = openpyxl.load_workbook(os.path.join(OUTDIR, f), data_only=True)
    ws = wb[wb.sheetnames[0]]
    hdr = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
    if "料品编码" not in hdr or "价税合计" not in hdr:
        wb.close()
        continue
    cc, ac = hdr.index("料品编码") + 1, hdr.index("价税合计") + 1
    nc = hdr.index("料品名称") + 1 if "料品名称" in hdr else cc
    o, n, diffs = OrderedDict(), OrderedDict(), []
    for r in range(2, ws.max_row + 1):
        code = ws.cell(row=r, column=cc).value
        if code is None:
            continue
        code = str(code).strip()
        try:
            amt = float(ws.cell(row=r, column=ac).value or 0)
        except (TypeError, ValueError):
            amt = 0.0
        co, cn = lookup(old, code), lookup(new, code)
        o[co] = o.get(co, 0.0) + amt
        n[cn] = n.get(cn, 0.0) + amt
        if co != cn:
            diffs.append((code, str(ws.cell(row=r, column=nc).value or "")[:22], co, cn, amt))
    wb.close()
    if not diffs:
        print(f"{f:<36} 无变化")
        continue
    touched += 1
    print(f"{f:<36} {len(diffs)} 行改类，金额 {round(sum(d[4] for d in diffs), 4)} 元")
    for k in set(list(o) + list(n)):
        a, b = o.get(k, 0.0), n.get(k, 0.0)
        if abs(a - b) > 1e-9:
            print(f"      {(k or '(未分类)'):<8} {round(a,6):>12} -> {round(b,6):>12}  ({round(b-a,6):+})")
    for code, nm, co, cn, amt in diffs:
        print(f"        {code:<20}{nm:<24}{str(co or '(未分类)'):<8}-> {cn}   金额={round(amt,4)}")
print(f"\n受影响文件数: {touched}/{len(files)}")
