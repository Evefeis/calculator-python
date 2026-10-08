# -*- coding: utf-8 -*-
"""只读探针：新旧 FB-20 输出逐行比对，找出 73.3 元差在哪、为什么。"""
import os
from collections import OrderedDict
from openpyxl import load_workbook

OLD = r"D:\工作\成本核算-脚本版\核算后数据\260825-11FB20000ZA-20001.xlsx"
NEW = r"D:\calculator_python\BOM成本核算\v1.1.7\out_summary_check\260825-11FB20000ZA-20001.xlsx"


def read(p):
    wb = load_workbook(p, data_only=True)
    ws = wb[wb.sheetnames[0]]
    hd = {str(ws.cell(row=1, column=c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
    out = []
    for r in range(2, ws.max_row + 1):
        cd = ws.cell(row=r, column=hd["料品编码"]).value
        if cd is None:
            continue
        cd = str(cd).strip()
        if not cd or cd == "合计":
            continue
        out.append(dict(r=r, code=cd, lv=ws.cell(row=r, column=hd["展开级别"]).value,
                        tt=str(ws.cell(row=r, column=hd["子项类型"]).value or "").strip(),
                        name=str(ws.cell(row=r, column=hd["料品名称"]).value or ""),
                        price=ws.cell(row=r, column=hd["含税单价"]).value,
                        amt=ws.cell(row=r, column=hd["价税合计"]).value))
    wb.close()
    return out


old = read(OLD)
new = read(NEW)
print(f"旧 {len(old)} 行 / 新 {len(new)} 行")
print(f"旧总额 {sum((t['amt'] or 0) for t in old if isinstance(t['amt'], (int, float))):.5f}")
print(f"新总额 {sum((t['amt'] or 0) for t in new if isinstance(t['amt'], (int, float))):.5f}")


def by_code(rows):
    d = OrderedDict()
    for t in rows:
        d.setdefault(t["code"], []).append(t)
    return d


do, dn = by_code(old), by_code(new)
print(f"\n仅旧有的编码 {len(set(do) - set(dn))} 个 | 仅新有的编码 {len(set(dn) - set(do))} 个")

print("\n=== 金额发生变化的行（同一编码按出现次序配对）===")
changed = []
for code in set(do) & set(dn):
    for a, b in zip(do[code], dn[code]):
        av = a["amt"] if isinstance(a["amt"], (int, float)) else 0
        bv = b["amt"] if isinstance(b["amt"], (int, float)) else 0
        if abs(av - bv) > 1e-9:
            changed.append((code, a, b, av, bv))
changed.sort(key=lambda x: -(abs(x[4] - x[3])))
print(f"共 {len(changed)} 行；差额合计 {sum(x[4] - x[3] for x in changed):+.5f}")
for code, a, b, av, bv in changed[:25]:
    print(f"  {code:<18} {a['name'][:24]:<26} 旧 单价={a['price']!s:<10} 金额={av:<12} [{a['tt']}]"
          f"  ->  新 单价={b['price']!s:<10} 金额={bv:<12} [{b['tt']}]")

print("\n=== 新文件里多出来的 46 行（电解电容）===")
add = [t for c in set(dn) - set(do) for t in dn[c]]
print(f"  共 {len(add)} 行，其中带单价 {sum(1 for t in add if isinstance(t['price'], (int, float)) and t['price'])} 行")

# 看看旧文件里 PCB 那个位置附近长什么样
print("\n=== 旧文件里 PCB(2PCB001-20098) 附近 8 行 ===")
for i, t in enumerate(old):
    if t["code"] == "2PCB001-20098":
        for x in old[max(0, i - 3):i + 8]:
            print(f"   行{x['r']:<4} L{x['lv']} [{x['tt']:<4}] {x['code']:<18} {x['name'][:24]:<26} 单价={x['price']}")
        break
print("\n=== 新文件里同一位置 8 行 ===")
for i, t in enumerate(new):
    if t["code"] == "2PCB001-20098":
        for x in new[max(0, i - 3):i + 8]:
            print(f"   行{x['r']:<4} L{x['lv']} [{x['tt']:<4}] {x['code']:<18} {x['name'][:24]:<26} 单价={x['price']}")
        break
