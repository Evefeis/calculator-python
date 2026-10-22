# -*- coding: utf-8 -*-
"""合成一份「非 ERP 缩进式」的手工 BOM，专供 col_map 专项验证。

为什么要造：
    `原始数据` 里那两份手工 BOM 都是**缩进式**（`物料编码` 列有跨行合并块），
    会被 `flatten_if_indented` 自动展开成「一行一料」；展开成功后业务源码
    **主动丢弃 `sheet_col_map`**（列位已变），col_map 本来就不生效 ——
    所以那种样本根本测不到 col_map。

这份文件刻意做成：
    · 表头 **没有**「物料编码」→ `looks_like_indented_manual_bom` 直接判 False，不展开；
    · 价格列表头叫「供应商报价」→ 业务源码的自动识别关键词
      （含税单价 / 原币含税单价 / 单价 / 单价值 / 价格 / 最终价）一个都不含
      → 自动识别不出价格列，**必须靠手填 col_map**。这正是用户实际会遇到的场景。
    · 料号取自真实参考库命中的编码，保证「填了列映射就能补到价」。

用法：
    python make_manual_bom.py
"""

import json
import os
import sys

import openpyxl
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)

OUT = os.path.join(HERE, "in", "manual_bom_synth.xlsx")
SRC_OF_CODES = os.path.join(HERE, "out", "cost", "E")
CFG = r"D:/calculator_python/pythonProject1/cleaner_config.json"

HEADER = ["料品编码", "料品名称", "规格", "实际用量", "供应商报价", "备注"]


def pick_codes(limit=6):
    """从已跑出的核算产物里挑真实料号（它们一定在参考库里有价）。"""
    import openpyxl as ox
    if not os.path.isdir(SRC_OF_CODES):
        return []
    for f in sorted(os.listdir(SRC_OF_CODES)):
        if not f.lower().endswith(".xlsx"):
            continue
        wb = ox.load_workbook(os.path.join(SRC_OF_CODES, f), data_only=False)
        try:
            ws = wb[wb.sheetnames[0]]
            hdr = {}
            for c in range(1, (ws.max_column or 0) + 1):
                v = ws.cell(row=1, column=c).value
                if v:
                    hdr.setdefault(str(v).strip(), c)
            cc = hdr.get("料品编码") or hdr.get("物料编码")
            nc = hdr.get("料品名称") or hdr.get("物料名称")
            sc = hdr.get("规格")
            if not cc:
                continue
            codes = []
            for r in range(2, (ws.max_row or 0) + 1):
                code = ws.cell(row=r, column=cc).value
                if code in (None, "", "合计"):
                    continue
                codes.append((
                    str(code).strip(),
                    str(ws.cell(row=r, column=nc).value or "") if nc else "",
                    str(ws.cell(row=r, column=sc).value or "") if sc else "",
                ))
                if len(codes) >= limit:
                    break
            if codes:
                return codes
        finally:
            wb.close()
    return []


def main():
    codes = pick_codes()
    if not codes:
        # 退路：参考库里随便抓几个料号
        cfg = json.load(open(CFG, encoding="utf-8"))
        db = (cfg.get("price_db_list") or [{}])[0].get("path")
        if db and os.path.exists(db):
            wb = openpyxl.load_workbook(db, data_only=True)
            try:
                ws = wb[wb.sheetnames[0]]
                col = (cfg["price_db_list"][0].get("code_col") or "A")
                ci = openpyxl.utils.column_index_from_string(col)
                codes = [(str(ws.cell(row=r, column=ci).value).strip(), "", "")
                         for r in range(2, min(ws.max_row or 2, 8) + 1)
                         if ws.cell(row=r, column=ci).value]
            finally:
                wb.close()
    if not codes:
        print("★ 拿不到料号，先跑 verify_cost.py 生成 out/cost/E 的产物")
        return 1

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "手工BOM"
    for i, h in enumerate(HEADER, start=1):
        c = ws.cell(row=1, column=i, value=h)
        c.font = Font(bold=True)
    for r, (code, name, spec) in enumerate(codes, start=2):
        ws.cell(row=r, column=1, value=code)
        ws.cell(row=r, column=2, value=name)
        ws.cell(row=r, column=3, value=spec)
        ws.cell(row=r, column=4, value=1)
        ws.cell(row=r, column=5, value=None)      # 供应商报价留空 → 靠 col_map + 参考库补
        ws.cell(row=r, column=6, value="合成样本")
    wb.save(OUT)
    print(f"已生成 {OUT}（{len(codes)} 行料号，价格列 = E「供应商报价」，刻意留空）")
    for code, name, _ in codes:
        print(f"  {code}  {name}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
