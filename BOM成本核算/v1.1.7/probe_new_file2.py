# -*- coding: utf-8 -*-
"""探测 PACK-EU 系列 / US5000 的列结构，判断是否 ERP 导出模板"""
import openpyxl

SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
wb = openpyxl.load_workbook(SRC, data_only=True)

TARGETS = ['PACK-EU-非加热20007-带消防',
           'PACK-EU-非加热20002-不带消防',
           'US5000',
           'EU主控（标准版）']

for name in TARGETS:
    ws = wb[name]
    print("=" * 110)
    print(f"### {name!r}  max_row={ws.max_row} max_col={ws.max_column}")
    # 先找真实有内容的最后一行（对付 dimensions 异常）
    real_last = 0
    for r in range(1, min(ws.max_row, 400) + 1):
        if any(ws.cell(row=r, column=c).value is not None for c in range(1, min(ws.max_column, 45) + 1)):
            real_last = r
    print(f"  真实最后一行 = {real_last}")
    for r in range(1, min(real_last, 12) + 1):
        cells = []
        for c in range(1, min(ws.max_column, 45) + 1):
            v = ws.cell(row=r, column=c).value
            s = "" if v is None else str(v).replace("\n", "\\n")
            if len(s) > 16:
                s = s[:16] + "…"
            cells.append(s)
        print(f"  r{r:<3}| " + " | ".join(cells))
wb.close()
