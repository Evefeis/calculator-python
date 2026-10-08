# -*- coding: utf-8 -*-
"""只读探针：把「丢了价格的 8 行」在新旧输出里的上下文各打印一遍。"""
import os
from collections import OrderedDict
from openpyxl import load_workbook

OLD = r"D:\工作\成本核算-脚本版\核算后数据\260825-11FB20000ZA-20001.xlsx"
NEW = r"D:\calculator_python\BOM成本核算\v1.1.7\out_summary_check\260825-11FB20000ZA-20001.xlsx"
TARGETS = ["5PMPA04-20128", "5STAS08-20742", "1PAQT01-00053", "5PMPA10-20050"]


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
                        qty=ws.cell(row=r, column=hd.get("实际用量", 8)).value,
                        price=ws.cell(row=r, column=hd["含税单价"]).value,
                        amt=ws.cell(row=r, column=hd["价税合计"]).value))
    wb.close()
    return out


old, new = read(OLD), read(NEW)

for tag, rows in (("旧", old), ("新", new)):
    print("=" * 100)
    print(f"【{tag}】文件（共 {len(rows)} 行）")
    for tgt in TARGETS:
        hits = [i for i, t in enumerate(rows) if t["code"] == tgt]
        print(f"\n  ── {tgt}（出现 {len(hits)} 次）")
        for i in hits:
            lo, hi = max(0, i - 5), min(len(rows), i + 3)
            for j in range(lo, hi):
                t = rows[j]
                mark = " <== 目标" if j == i else ""
                print(f"     行{t['r']:<4} L{t['lv']} [{t['tt']:<4}] {t['code']:<18} {t['name'][:22]:<24} "
                      f"数量={t['qty']!s:<8} 单价={t['price']!s:<10} 金额={t['amt']}{mark}")
