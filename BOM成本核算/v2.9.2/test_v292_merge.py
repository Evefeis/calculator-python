# -*- coding: utf-8 -*-
"""v2.9.2 验证：v2.9.1 全部能力不回归 + v1.1.8 的「USD 行 ×1.3 折算」正确并入。

用法：<venv-python> test_v292_merge.py

测试集设计：
  [A] 标准 BOM 端到端（全 CNY）—— 期望与 v2.9.1 逐项一致（证明「无 USD 行时零影响」）
  [B] 总览静态数值口径（直接调 build_overview_sheet）
  [C] 源表自带「分类」列 —— 沿用不新建、表内值优先
  [D] 手工 BOM 路径 —— v2.9.2 与 v2.9.1 源码逐字节一致 + 运行逐格等价
  [E] ★ USD 折算专项（并入自 v1.1.8）
      E1 CNY 行不受影响
      E2 USD 行含税单价 ×1.3（5 位小数样例，验「原位数 + 1 位」修约无损）
      E3 币种别名 US$ / $ / 美元 都认
      E4 币种为空不折算
      E5 表里没有「币种」列 -> 整段跳过
      E6 ★ 折算先于取价：keep_lowest 下 USD 标准料因折算后变贵而落选
          并用 v2.9.1 跑同一份数据做反证（v2.9.1 会选中标准料）
      E7 ★ keep_all_prices 下折算不被「还原原始单价」冲掉
      E8 USD 行价税合计走「数量×单价」公式
      E9 ★ 跨线端到端对照：与 v1.1.8 clean_single_excel 的含税单价列逐行一致
      E10 三个辅助函数在 v1.1.8 / v2.9.2 上输出一致
  [H] ★ 参考库（价格参考库）USD 价：由「只 ×汇率」改为「×汇率 ×1.3」
      H-a parse_price_with_currency_and_format 单元（$ / USD / 数字格式 / CNY / 反证 v2.9.1）
      H-b load_multi_price_dicts 读真实参考库文件（6 条，覆盖纯数字 / CNY / $ / USD / 格式）
      H-c 端到端：BOM 里无价的标准料由参考库兜底填价
"""
import importlib.util
import io
import os
import re
import sys

import openpyxl
from openpyxl import Workbook

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = r"D:\calculator_python\pythonProject1"
OUT = os.path.join(HERE, "out_v292")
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


def read_src(path):
    return io.open(path, "r", encoding="utf-8", newline="").read().replace("\r\n", "\n")


# ============================================================ 样例构造
SRC_HEADER = ["行号", "展开级别", "料品编码", "子项类型", "料品名称", "规格", "单位名称",
              "实际用量", "采购时间", "币种", "含税单价", "价税合计",
              "生效日期", "标准用量", "子项项次", "类型", "未税单价", "平均含税单价"]

# (级别, 编码, 类型, 名称, 规格, 用量, 含税单价, 币种)
ROWS_A = [
    (0, "M1D-FINISHED-01", "",     "M1D成品模组",          "", 1,  None, "CNY"),
    (1, "2PCBA01-20196",   "标准", "PCBA",                "", 1,  100,  "CNY"),
    (2, "1ACSE01-00001",   "标准", "IC芯片",               "", 2,  10,   "CNY"),
    (1, "5STPT04-00001",   "标准", "结构件A",              "", 1,  5,    "CNY"),
    (1, "4CACL01-20013",   "标准", "磷酸铁锂电芯-PCWX314", "", 10, 5,    "CNY"),
    (1, "1PACA01-00001",   "标准", "辅材A标准件",          "", 2,  10,   "CNY"),
    (1, "1PACA01-00002",   "替代", "辅材A替代件",          "", 2,  8,    "CNY"),
    (1, "1PACA01-00011",   "标准", "辅材B标准件",          "", 3,  None, "CNY"),
    (1, "1PACA01-00012",   "替代", "辅材B替代件",          "", 1,  4,    "CNY"),
    (1, "4XXXX01-00001",   "标准", "无效料号",             "", 1,  7,    "CNY"),
    (1, "3EQPW01-00001",   "标准", "储能变流器",           "", 1,  1000, "CNY"),
]
EXP_TOTAL = 100 + 20 + 5 + 32 + 1000          # 1157
EXP_CAPACITY = 10048.0                        # 3.2V × 314Ah × 10
EXP_HEADER = ["行号", "展开级别", "料品编码", "子项类型", "料品名称", "规格", "单位名称",
              "实际用量", "采购时间", "币种", "含税单价", "价税合计", "品类"]

# USD 专项样例：CNY / USD / 别名 / 空 各一
ROWS_E = [
    (0, "M1D-FIN-01",    "",     "成品",          "", 1, None,      ""),
    (1, "1ACSE01-00001", "标准", "CNY件",         "", 2, 10,        "CNY"),
    (1, "1ACSE01-00002", "标准", "USD件5位小数",  "", 4, 17.65244,  "USD"),
    (1, "1ACSE01-00003", "标准", "美元别名",      "", 1, 5,         "美元"),
    (1, "1ACSE01-00004", "标准", "US$别名",       "", 1, 5,         "US$"),
    (1, "1ACSE01-00005", "标准", "空币种",        "", 1, 5,         ""),
    (1, "1ACSE01-00006", "标准", "小写usd",       "", 1, 10,        "usd"),
]
# 折算后的期望含税单价（round_like_price 按「原位数 + 1」修约）
EXP_E_PRICE = {
    "1ACSE01-00001": 10,                      # CNY 不动
    "1ACSE01-00002": 22.948172,               # 17.65244 × 1.3
    "1ACSE01-00003": 6.5,                     #  5 × 1.3
    "1ACSE01-00004": 6.5,
    "1ACSE01-00005": 5,                       # 空币种不折算
    "1ACSE01-00006": 13.0,                    # 小写 usd 也算
}

# 取价顺序样例：标准(USD 8) vs 替代(CNY 9)
ROWS_F = [
    (0, "M1D-FIN-02",     "",     "成品2",    "", 1, None, ""),
    (1, "1PACA01-00021",  "标准", "USD标准",  "", 2, 8,    "USD"),
    (1, "1PACA01-00022",  "替代", "CNY替代",  "", 2, 9,    "CNY"),
]

# 参考库专项样例：这两行自己都没价，靠参考库兜底填价
ROWS_H = [
    (0, "M1D-FIN-03",     "",     "成品3",        "", 1, None, ""),
    (1, "1ACSE01-00091",  "标准", "参考库USD件",  "", 1, None, "CNY"),
    (1, "1ACSE01-00093",  "标准", "参考库CNY件",  "", 1, None, "CNY"),
]


def make_sys_bom(path, rows, header=None, sheet="物料清单", prepend_header_rows=37):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    header = list(header if header is not None else SRC_HEADER)
    for _ in range(prepend_header_rows):
        ws.append([])
    ws.cell(row=1, column=1).value = "产品名称"
    ws.cell(row=1, column=2).value = "M1D电池模组"
    hrow = prepend_header_rows + 1
    for i, h in enumerate(header, 1):
        ws.cell(row=hrow, column=i).value = h
    cur_col = header.index("币种") + 1 if "币种" in header else None
    r = hrow + 1
    for lvl, code, typ, name, spec, qty, price, cur in rows:
        vals = [r - hrow, lvl, code, typ, name, spec, "PCS", qty,
                "2026-09-01", (cur if cur_col else None), price,
                (round(price * qty, 6) if price is not None else None),
                "2026-08-01", (qty if typ else None), 1, typ, None, None]
        for i, v in enumerate(vals[:len(header)], 1):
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


def sheet_rows(ws):
    return [r for r in range(2, ws.max_row + 1)
            if str(ws.cell(row=r, column=3).value or "").strip() not in ("", "合计")]


def row_of(ws, rows, code):
    for r in rows:
        if str(ws.cell(row=r, column=3).value or "").strip() == code:
            return r
    return None


# ============================================================ 加载
acc292 = load_mod(os.path.join(PROJ, "account_v2.9.2.py"), "acc292")
acc291 = load_mod(os.path.join(PROJ, "account_v2.9.1.py"), "acc291")
acc118 = load_mod(os.path.join(PROJ, "account_v1.1.8.py"), "acc118")

DICT = os.path.join(OUT, "品类映射-成本口径.xlsx")
make_catalog_dict(DICT)
for m in (acc292, acc291, acc118):
    if hasattr(m, "load_config"):
        m.load_config = lambda: {"category_dict_path": DICT}
    if hasattr(m, "_CATEGORY_MAP_CACHE"):
        m._CATEGORY_MAP_CACHE.clear()

print("=" * 70)
print("【0】基座一致性：v2.9.2 只应改动「系统 BOM 路径 + 常量 + 文案 + 版本号」")
src291 = read_src(os.path.join(PROJ, "account_v2.9.1.py"))
src292 = read_src(os.path.join(PROJ, "account_v2.9.2.py"))
for fname in ("clean_sheet_manual_bom", "flatten_if_indented", "flatten_worksheet_inplace",
              "looks_like_indented_manual_bom", "detect_flatten_groups", "_rewrite_sheet_flat",
              "select_retained_row", "has_value", "is_same_number", "compute_capacity",
              "build_overview_sheet", "lookup_category"):
    a = src291.split("def %s(" % fname)[1].split("\ndef ")[0]
    b = src292.split("def %s(" % fname)[1].split("\ndef ")[0]
    ck(a == b, "0.1 %s 与 v2.9.1 逐字节一致" % fname)
# 系统 BOM 路径确实变了
a = src291.split("def clean_sheet_system_bom(")[1].split("\ndef ")[0]
b = src292.split("def clean_sheet_system_bom(")[1].split("\ndef ")[0]
ck(a != b and "USD_TAX_FACTOR" in b, "0.2 clean_sheet_system_bom 已含 USD 折算", len(b) - len(a))
print("  0 组小计：%d 项通过" % N_OK[0])


# ============================================================ A
print("=" * 70)
print("【A】标准 BOM 端到端（全 CNY）—— 期望与 v2.9.1 一致")
SRC = os.path.join(OUT, "v292_测试标准BOM.xlsx")
DST = os.path.join(OUT, "v292_结果_标准BOM.xlsx")
make_sys_bom(SRC, ROWS_A)
acc292.load_config = lambda: {"category_dict_path": DICT}
acc292._CATEGORY_MAP_CACHE.clear()
acc292.process_excel_auto(SRC, DST, ["物料清单"], [], {}, False, False, make_summary=True)

wb = openpyxl.load_workbook(DST)
ws = wb["物料清单"]
header = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
ck(header == EXP_HEADER, "A1 输出列 = 12 列 + 品类", header)
ck("生效日期" not in header, "A2 生效日期已删除")
ck("采购时间" in header and "币种" in header, "A3 采购时间 / 币种 已保留")

rows = sheet_rows(ws)
ck(len(rows) == len(ROWS_A), "A4 数据行数", (len(rows), len(ROWS_A)))

code_r = row_of(ws, rows, "2PCBA01-20196")
ic_r = row_of(ws, rows, "1ACSE01-00001")
std_r = row_of(ws, rows, "5STPT04-00001")
cell_r = row_of(ws, rows, "4CACL01-20013")
alt_drop_r = row_of(ws, rows, "1PACA01-00002")
alt_std_b_r = row_of(ws, rows, "1PACA01-00011")
alt_used_r = row_of(ws, rows, "1PACA01-00012")
bad_r = row_of(ws, rows, "4XXXX01-00001")
unc_r = row_of(ws, rows, "3EQPW01-00001")

CAT_COL = 13
ck(ws.cell(row=code_r, column=CAT_COL).value == "PCBA", "A5 2PCBA01 -> PCBA")
ck(ws.cell(row=ic_r, column=CAT_COL).value == "电气", "A6 1ACSE01 -> 电气")
ck(ws.cell(row=std_r, column=CAT_COL).value == "结构", "A7 结构件别名归一为 结构")
ck(ws.cell(row=cell_r, column=CAT_COL).value == "电芯", "A8 4CACL -> 电芯")
ck(ws.cell(row=unc_r, column=CAT_COL).value is None, "A9 字典外料号不猜品类")

dvs = list(ws.data_validations.dataValidation)
ck(len(dvs) == 1 and dvs[0].type == "list", "A10 品类列挂了 list 下拉", len(dvs))
ck(dvs[0].formula1.count(",") == 10 if dvs else False, "A11 下拉是固定 11 类")

ck(fill_of(ws.cell(row=code_r, column=3)) == "BDD7EE", "A12 PCBA 本体编码列浅蓝")
ck(fill_of(ws.cell(row=ic_r, column=5)) == "BDD7EE", "A13 PCBA 下级名称列浅蓝")
ck(fill_of(ws.cell(row=std_r, column=3)) != "BDD7EE", "A14 非 PCBA 行不涂蓝")

ck(abs((ws.cell(row=alt_used_r, column=11).value or -1) - 4) < 1e-9,
   "A15 取用替代料含税单价 = 4", ws.cell(row=alt_used_r, column=11).value)
ck(fill_of(ws.cell(row=alt_used_r, column=11)) == "FFFF00", "A16 取用替代料含税单价标黄")
ck(fill_of(ws.cell(row=alt_used_r, column=12)) == "FFFF00", "A17 价税合计也标黄（v1.1.7 观感）")
ck(abs((ws.cell(row=alt_used_r, column=8).value or -1) - 3) < 1e-9,
   "A18 取用替代料数量对齐同组标准料(3)")
ck(str(ws.cell(row=alt_used_r, column=12).value).startswith("="), "A19 价税合计走公式")

ck(ws.cell(row=cell_r, column=11).value is None, "A20 电芯行价格已穿透清空")
ck(ws.cell(row=alt_drop_r, column=11).value is None
   and ws.cell(row=alt_drop_r, column=12).value is None, "A21 未取用替代料价格/金额已清空")
ck(ws.cell(row=bad_r, column=11).value is None, "A22 4 开头无效料号价格已清空")

sum_row = ws.max_row
ck(str(ws.cell(row=sum_row, column=4).value or "").strip() == "合计", "A23 尾行有合计")
ck(str(ws.cell(row=sum_row, column=12).value).startswith("=SUM("), "A24 合计是 SUM 公式")

ck("总览" in wb.sheetnames, "A25 生成了总览 sheet", wb.sheetnames)
ov = wb["总览"]
ov_rows = [[ov.cell(row=r, column=c).value for c in range(1, 4)] for r in range(1, ov.max_row + 1)]


def find_ov(label, col=1):
    for r, row in enumerate(ov_rows, 1):
        if str(row[col - 1] or "").strip() == label:
            return r
    return None


cap_row = find_ov("容量")
ck(cap_row is not None and abs((ov.cell(row=cap_row, column=2).value or 0) - EXP_CAPACITY) < 0.01,
   "A26 容量 = 10048Wh")
ck(find_ov("wh成本") is not None, "A27 总览底部有「wh成本」行")
pcba_ov = find_ov("PCBA")
ck(pcba_ov is not None and str(ov.cell(row=pcba_ov, column=2).value).startswith("=IF(SUMIF("),
   "A28 品类金额是 SUMIF 活公式")
tot_ov = find_ov("总计")
ck(tot_ov is not None and str(ov.cell(row=tot_ov, column=2).value).startswith("=SUM("),
   "A29 总计是 SUM 公式")
m = re.match(r"^=SUM\('?物料清单'?!\$[A-Z]+\$2:\$[A-Z]+\$(\d+)\)$",
             str(ov.cell(row=tot_ov, column=2).value))
ck(bool(m) and int(m.group(1)) == rows[-1], "A30 SUM 区间止于最后数据行（不含合计行）",
   (m.group(1) if m else None, rows[-1]))
head_row = None
for r, row in enumerate(ov_rows, 1):
    if str(row[0] or "").strip() == "品类":
        head_row = r
        break
order = [str(ov_rows[r - 1][0]) for r in range(head_row + 1, head_row + 12)]
ck(order == acc292.CATEGORY_FIXED_ORDER, "A31 品类按固定 11 类次序")
print("  A 组小计：%d 项通过" % N_OK[0])


# ============================================================ B
print("=" * 70)
print("【B】总览静态数值口径（use_formulas=False）")
wb2 = openpyxl.load_workbook(DST)
ws2 = wb2["物料清单"]
acc292._CATEGORY_MAP_CACHE.clear()
acc292.build_overview_sheet(wb2, ws2, acc292.load_category_dict(), use_formulas=False,
                            sheet_title="总览_静态")
ov2 = wb2["总览_静态"]


def ov2_get(label):
    for r in range(1, ov2.max_row + 1):
        if str(ov2.cell(row=r, column=1).value or "").strip() == label:
            return ov2.cell(row=r, column=2).value
    return None


ck(abs((ov2_get("PCBA") if isinstance(ov2_get("PCBA"), (int, float)) else -1) - 100) < 0.01,
   "B1 PCBA = 100", ov2_get("PCBA"))
ck(abs((ov2_get("辅材") if isinstance(ov2_get("辅材"), (int, float)) else -1) - 32) < 0.01,
   "B2 辅材 = 32（2×10 + 4×3）", ov2_get("辅材"))
ck(ov2_get("电芯") == "/", "B3 电芯被穿透清空 -> 显示 /")
ck(abs((ov2_get("总计") or -1) - EXP_TOTAL) < 0.01, "B4 总计 = 1157", ov2_get("总计"))
ck(abs((ov2_get("wh成本") or -1) - EXP_TOTAL / EXP_CAPACITY) < 1e-6, "B5 wh成本 = 总计/容量")
print("  B 组小计：%d 项通过" % N_OK[0])


# ============================================================ C
print("=" * 70)
print("【C】源表自带「分类」列 -> 沿用不新建、表内值优先")
SRC_C = os.path.join(OUT, "v292_测试_自带分类.xlsx")
DST_C = os.path.join(OUT, "v292_结果_自带分类.xlsx")
make_sys_bom(SRC_C, ROWS_A, header=SRC_HEADER + ["分类"])
wb_cat = openpyxl.load_workbook(SRC_C)
wc = wb_cat["物料清单"]
# 手工补表内分类值：结构件写「线束」与字典冲突，验证表内赢
for rr in range(39, 39 + len(ROWS_A)):
    code = str(wc.cell(row=rr, column=3).value or "")
    hint = {"2PCBA01-20196": "PCBA", "1ACSE01-00001": "电气",
            "5STPT04-00001": "线束"}.get(code)
    if hint:
        wc.cell(row=rr, column=19).value = hint
wb_cat.save(SRC_C)

acc292._CATEGORY_MAP_CACHE.clear()
acc292.process_excel_auto(SRC_C, DST_C, ["物料清单"], [], {}, False, False, make_summary=False)
wc2 = openpyxl.load_workbook(DST_C)["物料清单"]
hc = [str(wc2.cell(row=1, column=c).value or "").strip() for c in range(1, wc2.max_column + 1)]
ck(hc == EXP_HEADER[:-1] + ["分类"], "C1 沿用源表「分类」列，不追加品类", hc)
ck(len(list(wc2.data_validations.dataValidation)) == 1, "C2 源表列也挂上下拉")
rr_st = None
for rr in range(2, wc2.max_row + 1):
    if str(wc2.cell(row=rr, column=3).value or "").strip() == "5STPT04-00001":
        rr_st = rr
ck(rr_st is not None and wc2.cell(row=rr_st, column=13).value == "线束",
   "C3 表内值与字典冲突时表内赢（线束 vs 结构）",
   wc2.cell(row=rr_st, column=13).value if rr_st else None)
print("  C 组小计：%d 项通过" % N_OK[0])


# ============================================================ D
print("=" * 70)
print("【D】手工 BOM 路径：v2.9.2 与 v2.9.1 逐格等价")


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


SRC_M = os.path.join(OUT, "v292_测试_手工BOM.xlsx")
make_manual_bom(SRC_M)
for opts in ((False, False), (True, False), (False, True), (True, True)):
    o291 = os.path.join(OUT, "d291_%s.xlsx" % ("".join("1" if x else "0" for x in opts)))
    o292 = os.path.join(OUT, "d292_%s.xlsx" % ("".join("1" if x else "0" for x in opts)))
    acc291.process_excel_auto(SRC_M, o291, ["手工清单"], [], {}, opts[0], opts[1])
    acc292.process_excel_auto(SRC_M, o292, ["手工清单"], [], {}, opts[0], opts[1])
    wa = openpyxl.load_workbook(o291)["手工清单"]
    wb_ = openpyxl.load_workbook(o292)["手工清单"]
    tag = "保留单价=%s/最低价=%s" % opts
    if (wa.max_row, wa.max_column) != (wb_.max_row, wb_.max_column):
        ck(False, "D1 行列数一致 [%s]" % tag)
        continue
    dif_v = dif_f = 0
    for r in range(1, wa.max_row + 1):
        for c in range(1, wa.max_column + 1):
            if val_of(wa.cell(row=r, column=c)) != val_of(wb_.cell(row=r, column=c)):
                dif_v += 1
            if fill_of(wa.cell(row=r, column=c)) != fill_of(wb_.cell(row=r, column=c)):
                dif_f += 1
    ck(dif_v == 0 and dif_f == 0, "D1 逐格等价 [%s] 共 %d 格" % (tag, wa.max_row * wa.max_column),
       ("值差异=%d 底色差异=%d" % (dif_v, dif_f)))
print("  D 组小计：%d 项通过" % N_OK[0])


# ============================================================ E
print("=" * 70)
print("【E】★ USD 折算专项")
SRC_E = os.path.join(OUT, "v292_测试_USD.xlsx")
DST_E = os.path.join(OUT, "v292_结果_USD.xlsx")
make_sys_bom(SRC_E, ROWS_E)
acc292._CATEGORY_MAP_CACHE.clear()
acc292.process_excel_auto(SRC_E, DST_E, ["物料清单"], [], {}, False, False, make_summary=False)
we = openpyxl.load_workbook(DST_E)["物料清单"]
re_ = sheet_rows(we)
for code, want in EXP_E_PRICE.items():
    rr = row_of(we, re_, code)
    got = we.cell(row=rr, column=11).value if rr else None
    ck(rr is not None and got is not None and abs(got - want) < 1e-9,
       "E 含税单价 %s = %s" % (code, want), got)

# E1 折算倍数与「原位数 + 1」修约无损
usd_r = row_of(we, re_, "1ACSE01-00002")
ck(abs(we.cell(row=usd_r, column=11).value - round(17.65244 * 1.3, 6)) < 1e-12,
   "E1 USD 5 位小数行 ×1.3 无损（17.65244 -> 22.948172）",
   we.cell(row=usd_r, column=11).value)
# 未折算的反证：CNY 行恰好不变
cny_r = row_of(we, re_, "1ACSE01-00001")
ck(abs(we.cell(row=cny_r, column=11).value - 10) < 1e-12, "E2 CNY 行不受影响")
# E8 价税合计走「数量 × 单价」公式
ck(str(we.cell(row=usd_r, column=12).value).startswith("=H")
   and "*K" in str(we.cell(row=usd_r, column=12).value),
   "E3 USD 行价税合计 = 数量×单价 公式", we.cell(row=usd_r, column=12).value)
# E5 没有「币种」列的样例
hdr_nocur = [h for h in SRC_HEADER if h != "币种"]
SRC_E2 = os.path.join(OUT, "v292_测试_无币种列.xlsx")
DST_E2 = os.path.join(OUT, "v292_结果_无币种列.xlsx")
make_sys_bom(SRC_E2, ROWS_E, header=hdr_nocur)
acc292._CATEGORY_MAP_CACHE.clear()
acc292.process_excel_auto(SRC_E2, DST_E2, ["物料清单"], [], {}, False, False, make_summary=False)
we2 = openpyxl.load_workbook(DST_E2)["物料清单"]
re2 = sheet_rows(we2)
rr = row_of(we2, re2, "1ACSE01-00002")
ck(rr is not None and abs((we2.cell(row=rr, column=11).value or -1) - 17.65244) < 1e-9,
   "E4 表里没有「币种」列 -> 整段跳过（价格原样 17.65244）",
   we2.cell(row=rr, column=11).value if rr else None)
print("  E 组小计：%d 项通过" % N_OK[0])


# ============================================================ F
print("=" * 70)
print("【F】★ 顺序验证：折算必须先于取价 / 先于备份")
SRC_F = os.path.join(OUT, "v292_测试_顺序.xlsx")
make_sys_bom(SRC_F, ROWS_F)

# F-a：keep_lowest=True -> USD 标准料折算后 10.4 贵于 CNY 替代 9，应取替代
DST_F292 = os.path.join(OUT, "v292_结果_顺序_292.xlsx")
acc292._CATEGORY_MAP_CACHE.clear()
acc292.process_excel_auto(SRC_F, DST_F292, ["物料清单"], [], {}, False, True, make_summary=False)
wf = openpyxl.load_workbook(DST_F292)["物料清单"]
rf = sheet_rows(wf)
r_std = row_of(wf, rf, "1PACA01-00021")
r_alt = row_of(wf, rf, "1PACA01-00022")
ck(r_alt is not None and abs((wf.cell(row=r_alt, column=11).value or -1) - 9) < 1e-9,
   "F1 折算先于取价：取 CNY 替代(9)，未取 USD 标准(10.4)",
   wf.cell(row=r_alt, column=11).value)
ck(r_std is not None and wf.cell(row=r_std, column=11).value is None,
   "F2 落选的 USD 标准料价格被清空")
ck(fill_of(wf.cell(row=r_alt, column=11)) == "FFFF00",
   "F3 取用的替代料标黄")

# F-b：反证 —— v2.9.1 同一份数据会取标准料（因为 8 < 9），证明差异确实来自折算
DST_F291 = os.path.join(OUT, "v292_结果_顺序_291.xlsx")
acc291._CATEGORY_MAP_CACHE.clear()
acc291.process_excel_auto(SRC_F, DST_F291, ["物料清单"], [], {}, False, True, make_summary=False)
wg = openpyxl.load_workbook(DST_F291)["物料清单"]
rg = sheet_rows(wg)
g_std = row_of(wg, rg, "1PACA01-00021")
g_alt = row_of(wg, rg, "1PACA01-00022")
ck(g_std is not None and abs((wg.cell(row=g_std, column=11).value or -1) - 8) < 1e-9
   and g_alt is not None and wg.cell(row=g_alt, column=11).value is None,
   "F4 反证：v2.9.1 未折算 -> 取标准(8)（差异确实来自折算）",
   (wg.cell(row=g_std, column=11).value if g_std else None,
    wg.cell(row=g_alt, column=11).value if g_alt else None))

# F-c：keep_all_prices=True -> 折算结果不被「还原原始单价」冲掉
DST_F3 = os.path.join(OUT, "v292_结果_顺序_保留单价.xlsx")
acc292._CATEGORY_MAP_CACHE.clear()
acc292.process_excel_auto(SRC_F, DST_F3, ["物料清单"], [], {}, True, False, make_summary=False)
wh = openpyxl.load_workbook(DST_F3)["物料清单"]
rh = sheet_rows(wh)
h_std = row_of(wh, rh, "1PACA01-00021")
h_alt = row_of(wh, rh, "1PACA01-00022")
ck(h_std is not None and abs((wh.cell(row=h_std, column=11).value or -1) - 10.4) < 1e-9,
   "F5 keep_all_prices 下 USD 标准料仍是折算后的 10.4（未被还原冲掉）",
   wh.cell(row=h_std, column=11).value)
ck(h_alt is not None and abs((wh.cell(row=h_alt, column=11).value or -1) - 9) < 1e-9,
   "F6 keep_all_prices 下 CNY 替代保持 9", wh.cell(row=h_alt, column=11).value)
print("  F 组小计：%d 项通过" % N_OK[0])


# ============================================================ G
print("=" * 70)
print("【G】★ 跨线端到端对照：v2.9.2 与 v1.1.8 的含税单价列逐行一致")
for opts in ((False, False), (True, False), (False, True), (True, True)):
    tag = "保留单价=%s/最低价=%s" % opts
    d118 = os.path.join(OUT, "g118_%s.xlsx" % ("".join("1" if x else "0" for x in opts)))
    d292 = os.path.join(OUT, "g292_%s.xlsx" % ("".join("1" if x else "0" for x in opts)))
    try:
        acc118.clean_single_excel(SRC_E, d118, keep_all_prices=opts[0], keep_lowest=opts[1],
                                  make_summary=False, sheet_name="物料清单")
    except Exception as e:  # noqa: BLE001
        ck(False, "G1 v1.1.8 运行失败 [%s]" % tag, repr(e)[:160])
        continue
    acc292._CATEGORY_MAP_CACHE.clear()
    acc292.process_excel_auto(SRC_E, d292, ["物料清单"], [], {}, opts[0], opts[1], make_summary=False)

    w1 = openpyxl.load_workbook(d118)["物料清单"]
    w2 = openpyxl.load_workbook(d292)["物料清单"]
    # 按表头名定位「含税单价」列
    def col_of(ws_, name):
        for c in range(1, ws_.max_column + 1):
            if str(ws_.cell(row=1, column=c).value or "").strip() == name:
                return c
        return None

    n1, n2 = col_of(w1, "含税单价"), col_of(w2, "含税单价")
    if n1 is None or n2 is None:
        ck(False, "G1 两侧都能定位「含税单价」列 [%s]" % tag, (n1, n2))
        continue
    # 建 code -> 含税单价 映射
    def price_map(ws_, ccol):
        out = {}
        for r in range(2, ws_.max_row + 1):
            code = str(ws_.cell(row=r, column=3).value or "").strip()
            if code and code != "合计":
                out[code] = ws_.cell(row=r, column=ccol).value
        return out

    m1, m2 = price_map(w1, n1), price_map(w2, n2)
    bad = []
    for code in sorted(set(m1) | set(m2)):
        a, b = m1.get(code), m2.get(code)
        if isinstance(a, float) and isinstance(b, float):
            same = abs(a - b) < 1e-9
        else:
            same = (a is None and b is None) or (a == b)
        if not same:
            bad.append((code, a, b))
    ck(not bad, "G1 含税单价逐行一致 [%s]（%d 个料号）" % (tag, len(m1)), bad[:6])

# G2 辅助函数输出一致（抽样）
cases = [None, 0, 1, 1.0, 5, 6.5, 17.65244, 22.948172, "12.3450", "¥1,234.50", "abc", True, 353.04879999999997]
same_dec = all(acc118.decimals_of(x) == acc292.decimals_of(x) for x in cases)
same_pn = all(acc118.parse_number(x) == acc292.parse_number(x) for x in cases
              if not isinstance(x, str) or acc292.parse_number(x) is not None) 
ck(same_dec, "G2 decimals_of 输出一致（%d 组样例）" % len(cases))
ck(all((acc118.parse_number(x) is None) == (acc292.parse_number(x) is None) for x in cases),
   "G2b parse_number 空/非数值判定一致")
ck(all(acc118.round_like_price(1.3 * v, v) == acc292.round_like_price(1.3 * v, v)
       for v in (5, 6.5, 17.65244, 10, 0.05)),
   "G2c round_like_price 在 ×1.3 场景输出一致")
ck(acc292.USD_TAX_FACTOR == acc118.USD_TAX_FACTOR == 1.3, "G3 USD_TAX_FACTOR 两边都是 1.3")
ck(set(acc292.USD_CURRENCY_ALIASES) == set(acc118.USD_CURRENCY_ALIASES),
   "G4 USD_CURRENCY_ALIASES 两边一致", acc292.USD_CURRENCY_ALIASES)
print("  G 组小计：%d 项通过" % N_OK[0])

# ============================================================ H
print("=" * 70)
print("【H】★ 参考库（价格参考库）USD 价：由「只 ×汇率」改为「×汇率 ×1.3」")
RATE = 7.2

# H-a 单元：parse_price_with_currency_and_format
pp = acc292.parse_price_with_currency_and_format
ck(pp(5, "", RATE) == 5, "H1 参考库纯数字价不受影响", pp(5, "", RATE))
ck(pp(None) is None, "H2 None -> None")
ck(pp("abc") is None, "H3 非数值 -> None")
ck(abs(pp("$5", "", RATE) - 5 * RATE * 1.3) < 1e-9,
   "H4 值 $5 -> 5×7.2×1.3 = 46.8", pp("$5", "", RATE))
ck(abs(pp(5, '$#,##0.00', RATE) - 5 * RATE * 1.3) < 1e-9,
   "H5 值普通但数字格式带 $ -> 同样折算", pp(5, '$#,##0.00', RATE))
ck(abs(pp("USD 4", "", RATE) - 4 * RATE * 1.3) < 1e-9,
   "H6 值带 USD 前缀 -> 折算", pp("USD 4", "", RATE))
ck(pp("CNY 6.5", "", RATE) == 6.5, "H7 值带 CNY -> 不折算", pp("CNY 6.5", "", RATE))
# 反证：v2.9.1 同一输入只 ×汇率
ck(abs(acc291.parse_price_with_currency_and_format("$5", "", RATE) - 5 * RATE) < 1e-9,
   "H8 反证：v2.9.1 只 ×汇率 = 36.0",
   acc291.parse_price_with_currency_and_format("$5", "", RATE))

# H-b 集成：load_multi_price_dicts 读真实参考库文件
REF = os.path.join(OUT, "v292_参考库_USD.xlsx")
wb_ref = Workbook()
wr = wb_ref.active
wr.title = "参考库"
wr.append(["料品编码", "单价"])
REF_ROWS = [("1ACSE01-00091", "$5", None),
            ("1ACSE01-00093", "CNY 6.5", None),
            ("1ACSE01-00094", "USD 4", None),
            ("1ACSE01-00095", "$1.2345", None),
            ("1ACSE01-00096", 5, '"$"#,##0.00'),
            ("1ACSE01-00097", 5, None)]
for _i, (_code, _val, _nf) in enumerate(REF_ROWS, 2):
    wr.cell(row=_i, column=1).value = _code
    _c = wr.cell(row=_i, column=2)
    _c.value = _val
    if _nf:
        _c.number_format = _nf
wb_ref.save(REF)

_dbs = acc292.load_multi_price_dicts([{"path": REF, "code_col": "A", "price_col": "B"}],
                                     usd_rate=RATE)
PMAP = _dbs[0]["map"] if _dbs else {}
ck(len(PMAP) == len(REF_ROWS), "H9 参考库载入 %d 条" % len(REF_ROWS), len(PMAP))
ck(abs(PMAP.get("1ACSE01-00091", -1) - 5 * RATE * 1.3) < 1e-9,
   "H10 参考库 $5 -> 46.8", PMAP.get("1ACSE01-00091"))
ck(abs(PMAP.get("1ACSE01-00093", -1) - 6.5) < 1e-9,
   "H11 参考库 CNY 6.5 -> 不折算", PMAP.get("1ACSE01-00093"))
ck(abs(PMAP.get("1ACSE01-00094", -1) - 4 * RATE * 1.3) < 1e-9,
   "H12 参考库 USD 4 -> 37.44", PMAP.get("1ACSE01-00094"))
ck(abs(PMAP.get("1ACSE01-00095", -1) - round(1.2345 * RATE * 1.3, 4)) < 1e-9,
   "H13 参考库 $1.2345 -> 11.5549（4 位修约）", PMAP.get("1ACSE01-00095"))
ck(abs(PMAP.get("1ACSE01-00096", -1) - 5 * RATE * 1.3) < 1e-9,
   "H14 数字格式带 $ -> 46.8", PMAP.get("1ACSE01-00096"))
ck(abs(PMAP.get("1ACSE01-00097", -1) - 5) < 1e-9,
   "H15 纯数字 -> 不折算（保持 5）", PMAP.get("1ACSE01-00097"))
_dbs291 = acc291.load_multi_price_dicts([{"path": REF, "code_col": "A", "price_col": "B"}],
                                        usd_rate=RATE)
PM291 = _dbs291[0]["map"] if _dbs291 else {}
ck(abs(PM291.get("1ACSE01-00091", -1) - 5 * RATE) < 1e-9,
   "H16 反证：v2.9.1 参考库只 ×汇率 = 36.0", PM291.get("1ACSE01-00091"))

# H-c 端到端：BOM 里无价的标准料，由参考库兜底填价
SRC_H = os.path.join(OUT, "v292_测试_参考库.xlsx")
DST_H = os.path.join(OUT, "v292_结果_参考库.xlsx")
make_sys_bom(SRC_H, ROWS_H)
_dbs_e2e = acc292.load_multi_price_dicts([{"path": REF, "code_col": "A", "price_col": "B"}],
                                         usd_rate=RATE)
acc292._CATEGORY_MAP_CACHE.clear()
acc292.process_excel_auto(SRC_H, DST_H, ["物料清单"], _dbs_e2e, {}, False, False, make_summary=False)
wh2 = openpyxl.load_workbook(DST_H)["物料清单"]
rh2 = sheet_rows(wh2)
r_usd = row_of(wh2, rh2, "1ACSE01-00091")
r_cny = row_of(wh2, rh2, "1ACSE01-00093")
ck(r_usd is not None and abs((wh2.cell(row=r_usd, column=11).value or -1) - 46.8) < 1e-9,
   "H17 端到端：参考库 USD 价写入含税单价 = 46.8",
   wh2.cell(row=r_usd, column=11).value if r_usd else None)
ck(r_cny is not None and abs((wh2.cell(row=r_cny, column=11).value or -1) - 6.5) < 1e-9,
   "H18 端到端：参考库 CNY 价原样写入 6.5",
   wh2.cell(row=r_cny, column=11).value if r_cny else None)
print("  H 组小计：%d 项通过" % N_OK[0])

print("=" * 70)
print("总计通过 %d 项 / 失败 %d 项" % (N_OK[0], len(FAILS)))
for f in FAILS:
    print("   [FAIL] " + f)
sys.exit(1 if FAILS else 0)
