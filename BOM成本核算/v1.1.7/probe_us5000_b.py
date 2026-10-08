# -*- coding: utf-8 -*-
"""US5000 sheet 细节：层级分布 / 有无电芯行 / 有无标准用量列"""
import openpyxl
from collections import Counter
SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
wb = openpyxl.load_workbook(SRC, data_only=True)
ws = wb["US5000"]
last = 674
lvl = Counter(); n_cell = 0
for r in range(2, last + 1):
    v = ws.cell(row=r, column=1).value
    lvl[v] += 1
    nm = str(ws.cell(row=r, column=6).value or "")
    cd = str(ws.cell(row=r, column=3).value or "")
    if "电芯" in nm or cd.upper().startswith("4CACL") or cd.upper().startswith("4"):
        n_cell += 1
        print(f"  疑似电芯 r{r}: {cd} | {nm[:40]} | 标准={ws.cell(row=r,column=8).value} 实际={ws.cell(row=r,column=9).value} 分类={ws.cell(row=r,column=5).value}")
print("展开级别分布:", dict(sorted(lvl.items(), key=lambda x: str(x[0]))))
print("疑似电芯行数:", n_cell)
print("有「标准用量」列吗:", ws.cell(row=1, column=8).value)
print("有「实际用量」列吗:", ws.cell(row=1, column=9).value)
# 成品编码
print("成品编码:", ws.cell(row=2, column=2).value)
# 分类为空的那些行
print("\n分类为空的行：")
for r in range(2, last + 1):
    if ws.cell(row=r, column=5).value is None:
        print(f"  r{r}: lvl={ws.cell(row=r,column=1).value} code={ws.cell(row=r,column=3).value} "
              f"name={str(ws.cell(row=r,column=6).value)[:36]} 单价={ws.cell(row=r,column=12).value} 合计={ws.cell(row=r,column=13).value}")
wb.close()
