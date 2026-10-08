# -*- coding: utf-8 -*-
"""探测 260727-FH PLUS EU-系统BOM(1).xlsx 结构"""
import os
import openpyxl

SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"

print("存在:", os.path.exists(SRC))
if not os.path.exists(SRC):
    raise SystemExit(1)
print("大小:", os.path.getsize(SRC))

wb = openpyxl.load_workbook(SRC, data_only=True)
print("sheet 数:", len(wb.sheetnames))
for i, n in enumerate(wb.sheetnames):
    ws = wb[n]
    print(f"  [{i}] {n!r}  dims={ws.dimensions}  max_row={ws.max_row} max_col={ws.max_column}")

def dump(name, maxr=40, maxc=14):
    ws = wb[name]
    print("=" * 100)
    print(f"### sheet {name!r}  max_row={ws.max_row} max_col={ws.max_column}")
    for r in range(1, min(ws.max_row, maxr) + 1):
        cells = []
        for c in range(1, min(ws.max_column, maxc) + 1):
            v = ws.cell(row=r, column=c).value
            if v is None:
                cells.append("")
            else:
                s = str(v)
                if len(s) > 26:
                    s = s[:26] + "…"
                cells.append(s)
        if all(x == "" for x in cells):
            print(f"  r{r:<3}| <空行>")
        else:
            print(f"  r{r:<3}| " + " | ".join(cells))

# 目标 1：成本分析 sheet
for n in wb.sheetnames:
    if "成本分析" in n:
        dump(n, maxr=40, maxc=12)

wb.close()
