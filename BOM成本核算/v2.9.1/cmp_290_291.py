# -*- coding: utf-8 -*-
"""对照：同一份标准 BOM 数据，v2.9.0 与 v2.9.1 在「取价/标色」列上是否逐格一致。
目的：确认 v2.9.1 的标色行为是 2.9.0 固有，还是移植时被改动。"""
import importlib.util
import os
import sys

import openpyxl
from openpyxl import Workbook

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = r"D:\calculator_python\pythonProject1"
OUT = os.path.join(HERE, "out_v291")
os.makedirs(OUT, exist_ok=True)


def load_mod(path, alias):
    spec = importlib.util.spec_from_file_location(alias, path)
    m = importlib.util.module_from_spec(spec)
    sys.modules[alias] = m
    spec.loader.exec_module(m)
    return m


SRC_HEADER = ["行号", "展开级别", "料品编码", "子项类型", "料品名称", "规格", "单位名称",
              "实际用量", "采购时间", "币种", "含税单价", "价税合计",
              "生效日期", "标准用量", "子项项次", "类型", "未税单价", "平均含税单价"]

SRC_ROWS = [
    (0, "M1D-FINISHED-01", "",     "M1D成品模组",          "", 1,  None),
    (1, "2PCBA01-20196",   "标准", "PCBA",                "", 1,  100),
    (2, "1ACSE01-00001",   "标准", "IC芯片",               "", 2,  10),
    (1, "5STPT04-00001",   "标准", "结构件A",              "", 1,  5),
    (1, "4CACL01-20013",   "标准", "磷酸铁锂电芯-PCWX314", "", 10, 5),
    (1, "1PACA01-00001",   "标准", "辅材A标准件",          "", 2,  10),
    (1, "1PACA01-00002",   "替代", "辅材A替代件",          "", 2,  8),
    (1, "1PACA01-00011",   "标准", "辅材B标准件",          "", 3,  None),
    (1, "1PACA01-00012",   "替代", "辅材B替代件",          "", 1,  4),
    (1, "4XXXX01-00001",   "标准", "无效料号",             "", 1,  7),
    (1, "3EQPW01-00001",   "标准", "储能变流器",           "", 1,  1000),
]


def make_system_bom(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "物料清单"
    for _ in range(37):
        ws.append([])
    ws.cell(row=1, column=1).value = "产品名称"
    ws.cell(row=1, column=2).value = "M1D电池模组"
    for i, h in enumerate(SRC_HEADER, 1):
        ws.cell(row=38, column=i).value = h
    r = 39
    for lvl, code, typ, name, spec, qty, price in SRC_ROWS:
        vals = [r - 38, lvl, code, typ, name, spec, "PCS", qty,
                "2026-09-01", "CNY", price,
                (round(price * qty, 6) if price is not None else None),
                "2026-08-01", (qty if typ else None), 1, typ, None, None]
        for i, v in enumerate(vals, 1):
            ws.cell(row=r, column=i).value = v
        r += 1
    wb.save(path)


def fill_of(cell):
    f = cell.fill
    try:
        if f is None or not f.fill_type:
            return None
        return str(f.start_color.rgb)[-6:].upper()
    except Exception:
        return None


SRC = os.path.join(OUT, "cmp_标准BOM.xlsx")
make_system_bom(SRC)

COMPARE_COLS = ["料品编码", "实际用量", "采购时间", "币种", "含税单价", "价税合计"]
results = {}
for tag, fn in (("v2.9.0", "account_v2.9.0.py"), ("v2.9.1", "account_v2.9.1.py")):
    m = load_mod(os.path.join(PROJ, fn), "cmp_" + tag.replace(".", "_"))
    dst = os.path.join(OUT, "cmp_结果_%s.xlsx" % tag)
    m.process_excel_auto(SRC, dst, ["物料清单"], [], {}, False, False)
    wb = openpyxl.load_workbook(dst)
    ws = wb["物料清单"]
    hdr = {str(ws.cell(row=1, column=c).value or "").strip(): c
           for c in range(1, ws.max_column + 1)}
    rows = {}
    for r in range(2, ws.max_row + 1):
        code = str(ws.cell(row=r, column=hdr["料品编码"]).value or "").strip()
        if not code or code == "合计":
            continue
        rows[code] = {}
        for cname in COMPARE_COLS:
            c = hdr.get(cname)
            if c is None:
                continue
            cell = ws.cell(row=r, column=c)
            v = cell.value
            if isinstance(v, float):
                v = round(v, 8)
            rows[code][cname] = (v, fill_of(cell))
    results[tag] = rows
    print("[%s] sheetnames=%s 列=%d 行=%d" % (tag, wb.sheetnames, ws.max_column, ws.max_row))

print()
print("=" * 100)
print("逐格对照（值, 底色）：")
print("%-18s %-8s %-28s %-28s %s" % ("料品编码", "列", "v2.9.0", "v2.9.1", "一致?"))
diff = 0
for code in results["v2.9.0"]:
    for cname in COMPARE_COLS:
        a = results["v2.9.0"][code].get(cname)
        b = results["v2.9.1"].get(code, {}).get(cname)
        ok = a == b
        if not ok:
            diff += 1
        print("%-18s %-8s %-28s %-28s %s" % (code, cname, str(a), str(b), "OK" if ok else "*** DIFF ***"))
print()
print("差异总数 = %d" % diff)
