# -*- coding: utf-8 -*-
"""探针 v2：用重造后的数据集打印 v2.9.1 实际输出，用于校正测试期望值。"""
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

# (级别, 编码, 类型, 名称, 规格, 用量, 含税单价)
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


def make_system_bom(path, with_inline_category=False, inline_hint=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "物料清单"
    header = list(SRC_HEADER)
    if with_inline_category:
        header = header + ["分类"]
    for _ in range(37):
        ws.append([])
    ws.cell(row=1, column=1).value = "产品名称"
    ws.cell(row=1, column=2).value = "M1D电池模组"
    for i, h in enumerate(header, 1):
        ws.cell(row=38, column=i).value = h
    hint = inline_hint or {}
    r = 39
    for lvl, code, typ, name, spec, qty, price in SRC_ROWS:
        vals = [r - 38, lvl, code, typ, name, spec, "PCS", qty,
                "2026-09-01", "CNY", price,
                (round(price * qty, 6) if price is not None else None),
                "2026-08-01", (qty if typ else None), 1, typ, None, None]
        if with_inline_category:
            vals = vals + [hint.get(code)]
        for i, v in enumerate(vals, 1):
            ws.cell(row=r, column=i).value = v
        r += 1
    wb.save(path)


def make_catalog_dict(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "品类映射"
    ws.cell(row=3, column=1).value = "料品编码前缀"
    ws.cell(row=3, column=2).value = "品类"
    ws.cell(row=3, column=3).value = "条目类型"
    rows = [("2PCBA01", "PCBA", "7位精确"),
            ("1ACSE01", "电气", "7位精确"),
            ("5STPT04", "结构件", "7位精确"),
            ("1PACA", "辅材", "5位兜底"),
            ("4CACL", "电芯", "5位兜底"),
            ("", "", ""),
            ("5WRPY01-20913", "包材", "讲说明行")]
    for i, (a, b, c) in enumerate(rows, 4):
        ws.cell(row=i, column=1).value = a
        ws.cell(row=i, column=2).value = b
        ws.cell(row=i, column=3).value = c
    wb.save(path)


def fill_of(cell):
    f = cell.fill
    try:
        if f is None or not f.fill_type:
            return None
        return str(f.start_color.rgb)[-6:].upper()
    except Exception:
        return None


acc291 = load_mod(os.path.join(PROJ, "account_v2.9.1.py"), "acc291")
DICT = os.path.join(OUT, "品类映射-成本口径.xlsx")
make_catalog_dict(DICT)
acc291.load_config = lambda: {"category_dict_path": DICT}
acc291._CATEGORY_MAP_CACHE.clear()

SRC = os.path.join(OUT, "v291_测试标准BOM.xlsx")
DST = os.path.join(OUT, "v291_结果_标准BOM.xlsx")
make_system_bom(SRC)
acc291.process_excel_auto(SRC, DST, ["物料清单"], [], {}, False, False, make_summary=True)

wb = openpyxl.load_workbook(DST)
ws = wb["物料清单"]
print("=" * 100)
print("[物料清单] 输出：%d 行 x %d 列" % (ws.max_row, ws.max_column))
print("表头：", [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)])
print("-" * 100)
print("%3s %-18s %-6s %-20s %4s %9s %12s %8s %8s %8s" %
      ("行", "编码", "类型", "名称", "用量", "含税单价", "价税合计", "单价底色", "金额底色", "品类"))
for r in range(2, ws.max_row + 1):
    code = ws.cell(row=r, column=3).value
    print("%3d %-18s %-6s %-20s %4s %9s %12s %8s %8s %8s" % (
        r, str(code), str(ws.cell(row=r, column=4).value), str(ws.cell(row=r, column=5).value),
        str(ws.cell(row=r, column=8).value), str(ws.cell(row=r, column=11).value),
        str(ws.cell(row=r, column=12).value), str(fill_of(ws.cell(row=r, column=11))),
        str(fill_of(ws.cell(row=r, column=12))), str(ws.cell(row=r, column=13).value)))

print()
print("PCBA 标色检测：编码列/名称列")
for r in range(2, ws.max_row + 1):
    print("  行%2d %-18s 编码列=%s 名称列=%s" % (
        r, str(ws.cell(row=r, column=3).value),
        fill_of(ws.cell(row=r, column=3)), fill_of(ws.cell(row=r, column=5))))

# 静态口径
wb2 = openpyxl.load_workbook(DST)
ws2 = wb2["物料清单"]
acc291._CATEGORY_MAP_CACHE.clear()
acc291.build_overview_sheet(wb2, ws2, acc291.load_category_dict(), use_formulas=False,
                            sheet_title="总览_静态")
ov2 = wb2["总览_静态"]
print()
print("=" * 100)
print("[总览_静态] 数值口径：")
for r in range(1, ov2.max_row + 1):
    v1 = ov2.cell(row=r, column=1).value
    v2 = ov2.cell(row=r, column=2).value
    v3 = ov2.cell(row=r, column=3).value
    if v1 is None and v2 is None and v3 is None:
        continue
    print("%3d | %-44s | %-24s | %s" % (r, str(v1), str(v2), str(v3)))

# 表内自带分类
print()
print("=" * 100)
SRC_C = os.path.join(OUT, "v291_测试_自带分类.xlsx")
DST_C = os.path.join(OUT, "v291_结果_自带分类.xlsx")
make_system_bom(SRC_C, with_inline_category=True,
                inline_hint={"2PCBA01-20196": "PCBA", "1ACSE01-00001": "电气"})
acc291._CATEGORY_MAP_CACHE.clear()
acc291.process_excel_auto(SRC_C, DST_C, ["物料清单"], [], {}, False, False, make_summary=False)
wc = openpyxl.load_workbook(DST_C)["物料清单"]
print("[自带分类] 表头：", [wc.cell(row=1, column=c).value for c in range(1, wc.max_column + 1)])
for r in range(2, wc.max_row + 1):
    code = wc.cell(row=r, column=3).value
    if code is None:
        continue
    print("   %-18s -> 第13列=%r" % (str(code), wc.cell(row=r, column=13).value))
