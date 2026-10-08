# -*- coding: utf-8 -*-
"""v2.9.1 合并验证：功能（总览/品类/PCBA/容量/成本高亮）+ 手工 BOM 路径等价性。

用法：<venv-python> test_v291_merge.py

测试集设计（v2 版）——标准 BOM 样例刻意覆盖到「取用替代料」这一支：
  · 组A：标准(有价) + 替代(有价)  -> 替代未取用，价格/金额被清空
  · 组B：标准(无价) + 替代(有价)  -> 取用替代，含税单价+价税合计双双标黄、数量对齐标准料
  · 电芯行 -> 穿透清空；4 开头无效料号 -> 清空；字典外料号 -> 未分类
"""
import importlib.util
import io
import os
import re
import sys

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = r"D:\calculator_python\pythonProject1"
OUT = os.path.join(HERE, "out_v291")
os.makedirs(OUT, exist_ok=True)

FAILS = []
N_OK = [0]


def load_mod(path, alias):
    spec = importlib.util.spec_from_file_location(alias, path)
    m = importlib.util.module_from_spec(spec)
    sys.modules[alias] = m
    spec.loader.exec_module(m)
    return m


def ck(cond, label, extra=""):
    if cond:
        N_OK[0] += 1
    else:
        FAILS.append(label + ("  " + str(extra) if extra else ""))
        print("  [FAIL] %s %s" % (label, extra))


def fill_of(cell):
    f = cell.fill
    try:
        if f is None or not f.fill_type:
            return None
        return str(f.start_color.rgb)[-6:].upper()
    except Exception:
        return None


def val_of(cell):
    v = cell.value
    if isinstance(v, float):
        return round(v, 8)
    return v


# ============================================================ 造标准 BOM 样例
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
    # 组A：标准有价 + 替代有价 -> 替代未取用
    (1, "1PACA01-00001",   "标准", "辅材A标准件",          "", 2,  10),
    (1, "1PACA01-00002",   "替代", "辅材A替代件",          "", 2,  8),
    # 组B：标准无价 + 替代有价 -> 取用替代（标黄 + 数量对齐）
    (1, "1PACA01-00011",   "标准", "辅材B标准件",          "", 3,  None),
    (1, "1PACA01-00012",   "替代", "辅材B替代件",          "", 1,  4),
    (1, "4XXXX01-00001",   "标准", "无效料号",             "", 1,  7),
    (1, "3EQPW01-00001",   "标准", "储能变流器",           "", 1,  1000),
]

# 期望：PCBA 100 / 电气 20 / 结构 5 / 辅材 (2×10 + 4×3=12) = 32 / 未分类 1000
EXP_TOTAL = 100 + 20 + 5 + 32 + 1000          # 1157
EXP_CAPACITY = 10048.0                        # 3.2V × 314Ah × 10
EXP_HEADER = ["行号", "展开级别", "料品编码", "子项类型", "料品名称", "规格", "单位名称",
              "实际用量", "采购时间", "币种", "含税单价", "价税合计", "品类"]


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
            ("5STPT04", "结构件", "7位精确"),      # 验证别名 结构件 -> 结构
            ("1PACA", "辅材", "5位兜底"),
            ("4CACL", "电芯", "5位兜底"),
            ("", "", ""),                          # 空行应被忽略
            ("5WRPY01-20913", "包材", "讲说明行")]  # 非法条目类型应被忽略
    for i, (a, b, c) in enumerate(rows, 4):
        ws.cell(row=i, column=1).value = a
        ws.cell(row=i, column=2).value = b
        ws.cell(row=i, column=3).value = c
    wb.save(path)


# ============================================================ 加载两个版本
acc291 = load_mod(os.path.join(PROJ, "account_v2.9.1.py"), "acc291")
acc290 = load_mod(os.path.join(PROJ, "account_v2.9.0.py"), "acc290")

DICT = os.path.join(OUT, "品类映射-成本口径.xlsx")
make_catalog_dict(DICT)
acc291.load_config = lambda: {"category_dict_path": DICT}
acc291._CATEGORY_MAP_CACHE.clear()

SRC = os.path.join(OUT, "v291_测试标准BOM.xlsx")
DST = os.path.join(OUT, "v291_结果_标准BOM.xlsx")
make_system_bom(SRC)

print("=" * 68)
print("[A] 标准 BOM 端到端（品类列 + PCBA 标色 + 12 列 + 总览 + 成本高亮）")
acc291.process_excel_auto(SRC, DST, ["物料清单"], [], {}, False, False, make_summary=True)

wb = openpyxl.load_workbook(DST)
ws = wb["物料清单"]
header = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
ck(header == EXP_HEADER, "A1 输出列 = 12 列 + 品类", header)
ck("生效日期" not in header, "A2 生效日期已删除")
ck("采购时间" in header and "币种" in header, "A3 采购时间 / 币种 已保留")
ck("标准用量" not in header, "A4 标准用量已删除")

# 数据行定位（跳过合计行）
rows = [r for r in range(2, ws.max_row + 1)
        if str(ws.cell(row=r, column=3).value or "").strip() not in ("", "合计")]
ck(len(rows) == len(SRC_ROWS), "A5 数据行数", (len(rows), len(SRC_ROWS)))


def row_of(code):
    for r in rows:
        if str(ws.cell(row=r, column=3).value or "").strip() == code:
            return r
    return None


CAT_COL = 13
code_r = row_of("2PCBA01-20196")           # PCBA 本体
ic_r = row_of("1ACSE01-00001")             # PCBA 下级
std_r = row_of("5STPT04-00001")            # 结构件
cell_r = row_of("4CACL01-20013")           # 电芯（穿透清空）
alt_std_a_r = row_of("1PACA01-00001")      # 组A 标准（有价）
alt_drop_r = row_of("1PACA01-00002")       # 组A 替代（未取用）
alt_std_b_r = row_of("1PACA01-00011")      # 组B 标准（无价）
alt_used_r = row_of("1PACA01-00012")       # 组B 替代（取用 -> 标黄）
bad_r = row_of("4XXXX01-00001")            # 无效料号
unc_r = row_of("3EQPW01-00001")            # 字典外 -> 未分类

# 品类列取值
ck(ws.cell(row=code_r, column=CAT_COL).value == "PCBA", "A6 2PCBA01 -> PCBA")
ck(ws.cell(row=ic_r, column=CAT_COL).value == "电气", "A7 1ACSE01 -> 电气")
ck(ws.cell(row=std_r, column=CAT_COL).value == "结构", "A8 结构件别名归一为 结构")
ck(ws.cell(row=cell_r, column=CAT_COL).value == "电芯", "A9 4CACL -> 电芯")
ck(ws.cell(row=alt_std_a_r, column=CAT_COL).value == "辅材", "A10 1PACA -> 辅材")
ck(ws.cell(row=unc_r, column=CAT_COL).value is None, "A11 字典外料号不猜品类")

# 下拉
dvs = list(ws.data_validations.dataValidation)
ck(len(dvs) == 1 and dvs[0].type == "list", "A12 品类列挂了 list 下拉", len(dvs))
ck(dvs[0].formula1.count(",") == 10 if dvs else False, "A13 下拉是固定 11 类")

# PCBA 标色（编码列 + 名称列）
ck(fill_of(ws.cell(row=code_r, column=3)) == "BDD7EE", "A14 PCBA 本体编码列浅蓝")
ck(fill_of(ws.cell(row=ic_r, column=3)) == "BDD7EE", "A15 PCBA 下级编码列浅蓝")
ck(fill_of(ws.cell(row=ic_r, column=5)) == "BDD7EE", "A16 PCBA 下级名称列浅蓝")
ck(fill_of(ws.cell(row=std_r, column=3)) != "BDD7EE", "A17 非 PCBA 行不涂蓝")

# ★ 成本高亮：取用替代料（组B）——含税单价 + 价税合计 双双标黄，数量对齐标准料
ck(abs((ws.cell(row=alt_used_r, column=11).value or -1) - 4) < 1e-9,
   "A18 取用替代料含税单价 = 4", ws.cell(row=alt_used_r, column=11).value)
ck(fill_of(ws.cell(row=alt_used_r, column=11)) == "FFFF00",
   "A19 取用替代料含税单价标黄", fill_of(ws.cell(row=alt_used_r, column=11)))
ck(fill_of(ws.cell(row=alt_used_r, column=12)) == "FFFF00",
   "A20 取用替代料价税合计也标黄（v1.1.7 观感）",
   fill_of(ws.cell(row=alt_used_r, column=12)))
ck(abs((ws.cell(row=alt_used_r, column=8).value or -1) - 3) < 1e-9,
   "A21 取用替代料数量对齐同组标准料(3)", ws.cell(row=alt_used_r, column=8).value)
ck(fill_of(ws.cell(row=alt_std_b_r, column=11)) == "FFFF00"
   and fill_of(ws.cell(row=alt_std_b_r, column=12)) == "FFFF00",
   "A22 同组标准行同样标黄（单价+金额）",
   (fill_of(ws.cell(row=alt_std_b_r, column=11)),
    fill_of(ws.cell(row=alt_std_b_r, column=12))))
ck(str(ws.cell(row=alt_used_r, column=12).value).startswith("="),
   "A23 取用替代料价税合计走公式", ws.cell(row=alt_used_r, column=12).value)

# 穿透清空
ck(ws.cell(row=cell_r, column=11).value is None, "A24 电芯行价格已穿透清空")
ck(ws.cell(row=alt_drop_r, column=11).value is None
   and ws.cell(row=alt_drop_r, column=12).value is None,
   "A25 未取用替代料价格/金额已清空",
   (ws.cell(row=alt_drop_r, column=11).value, ws.cell(row=alt_drop_r, column=12).value))
ck(ws.cell(row=bad_r, column=11).value is None, "A26 4 开头无效料号价格已清空")

# 价税合计走公式
ck(str(ws.cell(row=code_r, column=12).value).startswith("="), "A27 价税合计是公式")

# 合计行
sum_row = ws.max_row
ck(str(ws.cell(row=sum_row, column=4).value or "").strip() == "合计", "A28 尾行有合计")
ck(str(ws.cell(row=sum_row, column=12).value).startswith("=SUM("), "A29 合计是 SUM 公式")

# 总览
ck("总览" in wb.sheetnames, "A30 生成了总览 sheet", wb.sheetnames)
ov = wb["总览"]
ov_rows = [[ov.cell(row=r, column=c).value for c in range(1, 4)] for r in range(1, ov.max_row + 1)]


def find_ov(label, col=1):
    for r, row in enumerate(ov_rows, 1):
        if str(row[col - 1] or "").strip() == label:
            return r
    return None


head_row = None
for r, row in enumerate(ov_rows, 1):
    if str(row[0] or "").strip() == "品类":
        head_row = r
        break
ck(head_row is not None, "A31 总览有品类表头")
cap_row = find_ov("容量")
ck(cap_row is not None, "A32 总览底部有「容量」行")
ck(cap_row is not None and abs((ov.cell(row=cap_row, column=2).value or 0) - EXP_CAPACITY) < 0.01,
   "A33 容量 = 3.2V x 314Ah x 10 = 10048Wh",
   ov.cell(row=cap_row, column=2).value if cap_row else None)
ck(find_ov("wh成本") is not None, "A34 总览底部有「wh成本」行")
pcba_ov = find_ov("PCBA")
ck(pcba_ov is not None and str(ov.cell(row=pcba_ov, column=2).value).startswith("=IF(SUMIF("),
   "A35 品类金额是 SUMIF 活公式")
tot_ov = find_ov("总计")
ck(tot_ov is not None and str(ov.cell(row=tot_ov, column=2).value).startswith("=SUM("),
   "A36 总计是 SUM 公式")
# 公式区间末端必须止于最后一条数据行（不能是合计行）
last_data_in_sheet = rows[-1]
m = re.match(r"^=SUM\('?物料清单'?!\$[A-Z]+\$2:\$[A-Z]+\$(\d+)\)$",
             str(ov.cell(row=tot_ov, column=2).value))
ck(bool(m) and int(m.group(1)) == last_data_in_sheet,
   "A37 SUM 区间止于最后数据行（不含合计行）",
   (m.group(1) if m else None, last_data_in_sheet))
ck("未分类合计" in str(ov.cell(row=find_ov("未分类合计（随数据表品类调整实时变化）") or 0, column=1).value),
   "A38 有未分类合计行")
ck(any("3EQPW01-00001" in str(row[0] or "") for row in ov_rows), "A39 未分类清单列出 3EQPW01")
# 9/24 瘦身后：说明块必须不存在
ck(not any("口径说明" in str(row[0] or "") for row in ov_rows), "A40 无口径说明（已瘦身）")
ck(not any("电芯构成明细" in str(row[0] or "") for row in ov_rows), "A41 无电芯构成明细（已瘦身）")
# 品类顺序 = 固定 11 类
order = [str(ov_rows[r - 1][0]) for r in range(head_row + 1, head_row + 12)]
ck(order == acc291.CATEGORY_FIXED_ORDER, "A42 品类按固定 11 类次序", order)

print("  A 组小计：%d 项通过" % N_OK[0])


# ============================================================ 静态口径数值（use_formulas=False）
print("=" * 68)
print("[B] 总览静态数值口径（use_formulas=False，直接调 build_overview_sheet）")
wb2 = openpyxl.load_workbook(DST)
ws2 = wb2["物料清单"]
acc291._CATEGORY_MAP_CACHE.clear()
info = acc291.build_overview_sheet(wb2, ws2, acc291.load_category_dict(), use_formulas=False,
                                   sheet_title="总览_静态")
ov2 = wb2["总览_静态"]


def ov2_get(label):
    for r in range(1, ov2.max_row + 1):
        if str(ov2.cell(row=r, column=1).value or "").strip() == label:
            return ov2.cell(row=r, column=2).value
    return None


ck(abs((ov2_get("PCBA") if isinstance(ov2_get("PCBA"), (int, float)) else -1) - 100) < 0.01,
   "B1 PCBA 总价 = 100", ov2_get("PCBA"))
ck(abs((ov2_get("电气") if isinstance(ov2_get("电气"), (int, float)) else -1) - 20) < 0.01,
   "B2 电气总价 = 20", ov2_get("电气"))
ck(abs((ov2_get("结构") if isinstance(ov2_get("结构"), (int, float)) else -1) - 5) < 0.01,
   "B3 结构总价 = 5", ov2_get("结构"))
ck(abs((ov2_get("辅材") if isinstance(ov2_get("辅材"), (int, float)) else -1) - 32) < 0.01,
   "B4 辅材总价 = 32（2×10 标准 + 4×3 取用替代）", ov2_get("辅材"))
ck(ov2_get("电芯") == "/", "B5 电芯被穿透清空 -> 显示 /", ov2_get("电芯"))
ck(abs((ov2_get("总计") or -1) - EXP_TOTAL) < 0.01, "B6 总计 = 1157", ov2_get("总计"))
ck(abs((ov2_get("未分类合计（随数据表品类调整实时变化）") or -1) - 1000) < 0.01,
   "B7 未分类合计 = 1000", ov2_get("未分类合计（随数据表品类调整实时变化）"))
ck(abs((ov2_get("wh成本") or -1) - EXP_TOTAL / EXP_CAPACITY) < 1e-6,
   "B8 wh成本 = 总计/容量", ov2_get("wh成本"))
ck(abs((ov2_get("容量") or 0) - EXP_CAPACITY) < 0.01, "B9 容量 = 10048")
print("  B 组小计：%d 项通过" % N_OK[0])


# ============================================================ 表内自带品类列
print("=" * 68)
print("[C] 源表自带「分类」列 -> 沿用不新建，且表内值优先于品类字典")
SRC_C = os.path.join(OUT, "v291_测试_自带分类.xlsx")
DST_C = os.path.join(OUT, "v291_结果_自带分类.xlsx")
make_system_bom(SRC_C, with_inline_category=True,
                inline_hint={"2PCBA01-20196": "PCBA",
                             "1ACSE01-00001": "电气",
                             "5STPT04-00001": "线束"})   # 字典说 结构，表内说 线束 -> 表内赢
acc291._CATEGORY_MAP_CACHE.clear()
acc291.process_excel_auto(SRC_C, DST_C, ["物料清单"], [], {}, False, False, make_summary=False)
wc = openpyxl.load_workbook(DST_C)["物料清单"]
hc = [str(wc.cell(row=1, column=c).value or "").strip() for c in range(1, wc.max_column + 1)]
ck(hc == EXP_HEADER[:-1] + ["分类"], "C1 沿用源表「分类」列，不追加品类", hc)
ck(len(list(wc.data_validations.dataValidation)) == 1, "C2 源表列也挂上下拉")


def c_row_of(code):
    for rr in range(2, wc.max_row + 1):
        if str(wc.cell(row=rr, column=3).value or "").strip() == code:
            return rr
    return None


r5 = c_row_of("1ACSE01-00001")
ck(r5 is not None and wc.cell(row=r5, column=13).value == "电气", "C3 表内值优先（电气）")
r_st = c_row_of("5STPT04-00001")
ck(r_st is not None and wc.cell(row=r_st, column=13).value == "线束",
   "C4 表内值与字典冲突时表内赢（线束 vs 结构）",
   wc.cell(row=r_st, column=13).value if r_st else None)
r_code = c_row_of("2PCBA01-20196")
ck(r_code is not None and wc.cell(row=r_code, column=13).value == "PCBA", "C5 表内值 PCBA")
r_unc = c_row_of("3EQPW01-00001")
ck(r_unc is not None and wc.cell(row=r_unc, column=13).value in (None, ""),
   "C6 表内没填且字典匹配不到 -> 留空", wc.cell(row=r_unc, column=13).value if r_unc else None)
print("  C 组小计：%d 项通过" % N_OK[0])


# ============================================================ 手工 BOM 路径等价性
print("=" * 68)
print("[D] 手工 / 常规 BOM 路径：v2.9.1 与 v2.9.0 逐格等价（值 + 底色）")


def make_manual_bom(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "手工清单"
    ws.append(["行号", "展开级别", "料品编码", "子项类型", "料品名称", "规格", "单位名称",
               "实际用量", "含税单价", "价税合计"])
    data = [(1, 0, "9ROOT-0001", "", "手工成品", "", "PCS", 1, None, None),
            (2, 1, "9STD-0001", "标准", "标准件A", "", "PCS", 2, 10, 20),
            (3, 1, "9ALT-0001", "替代", "替代件A", "", "PCS", 2, 8, 16),
            (4, 1, "9ALT-0002", "替代", "替代件B", "", "PCS", 2, 12, 24),
            (5, 1, "9NONE-001", "标准", "无价件", "", "PCS", 3, None, None)]
    for d in data:
        ws.append(list(d))
    wb.save(path)


SRC_M = os.path.join(OUT, "v291_测试_手工BOM.xlsx")
make_manual_bom(SRC_M)

# 4.1 源码级：手工 BOM 相关函数与展平函数必须逐字节一致
src290 = io.open(os.path.join(PROJ, "account_v2.9.0.py"), "r", encoding="utf-8", newline="").read().replace("\r\n", "\n")
src291 = io.open(os.path.join(PROJ, "account_v2.9.1.py"), "r", encoding="utf-8", newline="").read().replace("\r\n", "\n")
for fname in ("clean_sheet_manual_bom", "flatten_if_indented", "flatten_worksheet_inplace",
              "looks_like_indented_manual_bom", "detect_flatten_groups", "_rewrite_sheet_flat"):
    a = src290.split("def %s(" % fname)[1].split("\ndef ")[0]
    b = src291.split("def %s(" % fname)[1].split("\ndef ")[0]
    ck(a == b, "D1 %s 源码逐字节一致" % fname)

# 4.2 运行级：逐格比值 + 比底色
for opts in ((False, False), (True, False), (False, True), (True, True)):
    o290 = os.path.join(OUT, "d290_%s.xlsx" % ("".join("1" if x else "0" for x in opts)))
    o291 = os.path.join(OUT, "d291_%s.xlsx" % ("".join("1" if x else "0" for x in opts)))
    acc290.process_excel_auto(SRC_M, o290, ["手工清单"], [], {}, opts[0], opts[1])
    acc291.process_excel_auto(SRC_M, o291, ["手工清单"], [], {}, opts[0], opts[1])
    wa = openpyxl.load_workbook(o290)["手工清单"]
    wb_ = openpyxl.load_workbook(o291)["手工清单"]
    tag = "保留单价=%s/最低价=%s" % opts
    if (wa.max_row, wa.max_column) != (wb_.max_row, wb_.max_column):
        ck(False, "D2 行列数一致 [%s]" % tag, (wa.max_row, wa.max_column, wb_.max_row, wb_.max_column))
        continue
    ncell = wa.max_row * wa.max_column
    dif_v = dif_f = 0
    for r in range(1, wa.max_row + 1):
        for c in range(1, wa.max_column + 1):
            if val_of(wa.cell(row=r, column=c)) != val_of(wb_.cell(row=r, column=c)):
                dif_v += 1
            if fill_of(wa.cell(row=r, column=c)) != fill_of(wb_.cell(row=r, column=c)):
                dif_f += 1
    ck(dif_v == 0 and dif_f == 0, "D2 逐格等价 [%s] 共 %d 格" % (tag, ncell),
       ("值差异=%d 底色差异=%d" % (dif_v, dif_f)))
    ck("总览" not in openpyxl.load_workbook(o291).sheetnames, "D3 手工 BOM 不出总览 [%s]" % tag)
print("  D 组小计：%d 项通过" % N_OK[0])

print("=" * 68)
print("总计通过 %d 项 / 失败 %d 项" % (N_OK[0], len(FAILS)))
for f in FAILS:
    print("   [FAIL] " + f)
sys.exit(1 if FAILS else 0)
