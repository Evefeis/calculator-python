# -*- coding: utf-8 -*-
"""边界用例测试：造一份形态刁钻的模拟手工 BOM，跑 flatten_bom 后断言结果。

覆盖两种价格模式（默认留空 / 搬运原表价格）+ 源表头写成「含税单价/价税合计」的兼容性。
"""
import importlib.util
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PROG = r'D:\calculator_python\pythonProject1\bom_flatten_v1.0.py'
spec = importlib.util.spec_from_file_location("bom_flat", PROG)
mod = importlib.util.module_from_spec(spec)
sys.modules["bom_flat"] = mod
spec.loader.exec_module(mod)

OK, NG = [], []


def chk(cond, msg):
    (OK if cond else NG).append(msg)
    print(("  [通过] " if cond else "  [不符] ") + msg)


# 列位（1 基）：表头里「品牌」「MPN」各出现两次，所以用列号而不是名字
C_SEQ, C_LVL0, C_CODE = 1, 2, 5
C_NAME, C_SPEC, C_BRAND, C_MPN, C_REF, C_QTY = 6, 7, 8, 9, 10, 11
C_ALTQ, C_ALTCODE, C_ALTNAME, C_ALTSPEC, C_ALTBRAND, C_ALTMPN = 12, 13, 14, 15, 16, 17
C_DRAW, C_NOTE, C_PRICE, C_AMOUNT = 19, 20, 21, 22

HDR = ["序号", "零件层次", "", "", "物料编码", "品名", "规格", "品牌", "MPN", "位号", "数量",
       "替代类型", "替代料物料编码", "替代料品名", "替代料规格", "品牌", "MPN",
       "数量\n替代料用量/主料用量", "图纸", "备注", "单价", "总价"]
H = 4          # 表头在第 4 行，前面 3 行是页头（验证不写死第 1 行）

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "物料清单"
wb.create_sheet("封面", 0)
for r in range(1, H):
    ws.cell(row=r, column=1, value="页头信息 %d" % r)
for c, t in enumerate(HDR, 1):
    ws.cell(row=H, column=c, value=t)


def put(r, **kw):
    for c, v in kw.items():
        ws.cell(row=r, column=int(c[1:]), value=v)


def fmt(r):
    return "=U%d*P%d" % (r, r)


# ---- 组A：块高 3（块首行自带 1 条替代 + 后续 2 条），价格落在**替代行** ----
a = H + 1
put(a, c2="L1", c5="STD-A", c6="贴片电容", c7="CAP,A", c8="YAGEO", c9="MPN-A",
    c10="C1-C3", c11=3, c12="全局", c13="ALT-A1", c14="贴片电容", c15="CAP,A1",
    c16="SAMSUNG", c17="MPN-A1", c19="×", c20="noteA", c21=0, c22=fmt(a))
put(a + 1, c12="全局", c13="ALT-A2", c14="贴片电容", c15="CAP,A2", c16="CCTC",
    c17="MPN-A2", c21=0.25, c22=fmt(a + 1))
put(a + 2, c12="全局", c13="ALT-A3", c14="贴片电容", c15="CAP,A3", c16="TDK",
    c17="MPN-A3", c21=0, c22=fmt(a + 2))
for c in (2, 3, 5, 6, 7, 8, 9, 10, 11, 19, 20):
    ws.merge_cells(start_row=a, start_column=c, end_row=a + 2, end_column=c)

# ---- 组B：单行组（无替代），位号是空字符串 ----
b = H + 4
put(b, c2="L1", c5="STD-B", c6="电解电容", c7="CAP,B", c8="AISHI", c9="MPN-B",
    c10="", c11=1, c19="×", c21=1.5, c22=fmt(b))

# ---- 组C：块高 3，但**块首行的替代编码为空**（只有 2 条真替代）；
#     第 2 条的「数量」列有个 1.0 干扰值；替代类型有个「局部」 ----
c0 = H + 5
put(c0, c2="L1", c5="STD-C", c6="电阻", c7="RES,C", c8="FH", c9="MPN-C",
    c10="", c11=7, c12="全局", c21=0.01, c22=fmt(c0))
put(c0 + 1, c12="全局", c13="ALT-C2", c14="电阻", c15="RES,C2", c16="UNIOHM",
    c17="MPN-C2", c18="1.0", c21=0, c22=fmt(c0 + 1))
put(c0 + 2, c12="局部", c13="ALT-C3", c14="电阻", c15="RES,C3", c16="RALEC",
    c17="MPN-C3", c21=0, c22=fmt(c0 + 2))
for c in (2, 3, 5, 6, 7, 8, 9, 10, 11, 19, 20):
    ws.merge_cells(start_row=c0, start_column=c, end_row=c0 + 2, end_column=c)

N_MERGE_SRC = len(ws.merged_cells.ranges)
ws.auto_filter.ref = "A%d:V%d" % (H, c0 + 2)

SRC = os.path.join(HERE, "synthetic_bom.xlsx")
SRC2 = os.path.join(HERE, "synthetic_bom_含税表头.xlsx")
DST = os.path.join(HERE, "synthetic_bom-展开.xlsx")
DST2 = os.path.join(HERE, "synthetic_bom-展开-带价格.xlsx")
DST3 = os.path.join(HERE, "synthetic_bom_含税表头-展开.xlsx")
for f in (SRC, SRC2, DST, DST2, DST3):
    if os.path.isfile(f):
        os.remove(f)
wb.save(SRC)
print("模拟源已建：表头在第 %d 行，3 个组，源合并 %d 处" % (H, N_MERGE_SRC))

# 同一份源，把末两列表头改成「含税单价 / 价税合计」，测源侧兼容
for c, t in ((C_PRICE, "含税单价"), (C_AMOUNT, "价税合计")):
    ws.cell(row=H, column=c, value=t)
wb.save(SRC2)

# ============ 跑核心①：默认（价格两列留空） ============
logs = []
rep = mod.flatten_bom(SRC, DST, log=lambda m: logs.append(m))
ws2 = openpyxl.load_workbook(DST)["物料清单-展开"]

print("\n--- 边界用例断言（① 默认：含税单价 / 价税合计留空） ---")
chk(rep['header_row'] == 4, "表头自动定位到第 4 行（没写死第 1 行）")
chk(rep['groups'] == 3 and rep['blocks'] == 2 and rep['singles'] == 1,
    "分组识别：3 组（2 个多行块 + 1 个单行组）")
chk(rep['rows_total'] == 8, "展开行数 = A(1+3) + B(1) + C(1+2) = 8（实测 %d）" % rep['rows_total'])
chk(rep['price_mode'] == 'none', "报告里 price_mode = none")
chk(len(ws2.merged_cells.ranges) == 0, "结果表零合并")
chk(ws2.cell(row=1, column=20).value == "含税单价", "第 20 列表头 = 含税单价")
chk(ws2.cell(row=1, column=21).value == "价税合计", "第 21 列表头 = 价税合计")

g = lambda r, c: ws2.cell(row=r, column=c).value
codes = [g(r, 10) for r in range(2, 10)]
marks = [g(r, 17) for r in range(2, 10)]
qty = [g(r, 16) for r in range(2, 10)]
ref = [g(r, 15) for r in range(2, 10)]
prc = [g(r, 20) for r in range(2, 10)]
amt = [g(r, 21) for r in range(2, 10)]
dwg = [g(r, 18) for r in range(2, 10)]
lvl = [g(r, 2) for r in range(2, 10)]   # 层次写在「零件层次」片区的第 1 列
seq = [g(r, 1) for r in range(2, 10)]
print("    料号:", codes)
print("    标记:", marks)
print("    数量:", qty)
print("    位号:", ref)
print("    含税单价:", prc, " 价税合计:", amt)
print("    图纸:", dwg)
print("    层次:", lvl)

chk(codes == ["STD-A", "ALT-A1", "ALT-A2", "ALT-A3", "STD-B", "STD-C", "ALT-C2", "ALT-C3"],
    "料号顺序正确（标准在前、替代紧随；块首行空替代被跳过）")
chk(marks == ["标准", "替代", "替代", "替代", "标准", "标准", "替代", "替代"], "标准/替代标记正确")
chk(qty == [3, 3, 3, 3, 1, 7, 7, 7], "替代行数量全部复制同组标准料数量（含组C 的 7）")
chk(ref == ["C1-C3", None, None, None, None, None, None, None],
    "标准行保留位号；替代行位号留空（源的 '' 也算空）")
chk(all(x is None for x in prc), "含税单价 8 行全空（默认不搬运价格）")
chk(all(x is None for x in amt), "价税合计 8 行全空，且不是公式")
chk(dwg == ["×", "×", "×", "×", "×", None, None, None], "图纸跟随组首行（组C 本来就没图纸）")
chk(lvl == ["L1"] * 8, "层次跟随组首行")
chk(seq == list(range(1, 9)), "序号重排 1..8")
chk(ws2.cell(row=1, column=17).value == mod.OUT_HEADERS[16],
    "标记列表头 = %r（取自程序常量，不硬编码 —— 用户会改名）" % mod.OUT_HEADERS[16])
chk(len(rep['warnings']) == 1 and "替代料物料编码" in rep['warnings'][0],
    "块首行空替代被跳过并给出 1 条提示：%s" % (rep['warnings'][0][:46] if rep['warnings'] else "无"))

# ============ 跑核心②：搬运原表价格（price_mode='formula'） ============
rep2 = mod.flatten_bom(SRC, DST2, price_mode='formula', log=lambda m: None)
ws3 = openpyxl.load_workbook(DST2)["物料清单-展开"]
print("\n--- 边界用例断言（② 勾选「搬运原表价格」） ---")
g2 = lambda r, c: ws3.cell(row=r, column=c).value
prc2 = [g2(r, 20) for r in range(2, 10)]
chk(prc2 == [0, None, 0.25, 0, 1.5, 0.01, 0, 0],
    "单价不搬家：价格落替代行时只有那条替代带价；从标准行拆出的替代不带价")
f_ok = all(str(g2(r, 21)).replace("$", "").count("T%d" % r) == 1
           and str(g2(r, 21)).replace("$", "").count("P%d" % r) == 1
           for r in range(2, 10))
chk(f_ok, "价税合计公式行号跟着新行走（=含税单价×数量）")

# ============ 跑核心③：源表头写成「含税单价 / 价税合计」 ============
rep3 = mod.flatten_bom(SRC2, DST3, log=lambda m: None)
ws4 = openpyxl.load_workbook(DST3)["物料清单-展开"]
print("\n--- 边界用例断言（③ 源表头写作 含税单价/价税合计） ---")
chk(rep3['rows_total'] == 8, "源侧表头兼容：仍输出 8 行")
chk([ws4.cell(row=r, column=10).value for r in range(2, 10)] == codes, "料号顺序与①一致")
chk(ws4.cell(row=1, column=21).value == "价税合计", "输出表头仍统一为 含税单价/价税合计")

ws_src = openpyxl.load_workbook(SRC)["物料清单"]
chk(len(ws_src.merged_cells.ranges) == N_MERGE_SRC,
    "源文件 %d 处合并原样未动" % N_MERGE_SRC)
chk(ws_src.max_row == c0 + 2, "源文件行数未变")

# ============ 路径规划（多选批量） ============
print("\n--- 路径规划（多选） ---")
d = os.path.dirname(SRC)
pairs = mod.plan_outputs([SRC, SRC2])
chk([os.path.basename(t) for _, t in pairs] ==
    ["synthetic_bom-展开.xlsx", "synthetic_bom_含税表头-展开.xlsx"],
    "多选：各自输出到源文件同目录，文件名加 -展开")
chk([os.path.dirname(t) for _, t in pairs] == [d, d], "多选：不指定输出文件夹时落在各自源目录")
# 同名文件被指到同一个输出文件夹时，必须自动加 (2)，不能互相覆盖
p3 = mod.plan_outputs([os.path.join(HERE, "d1", "同名.xlsx"),
                       os.path.join(HERE, "d2", "同名.xlsx")], "D:\\tmp")
chk([os.path.basename(t) for _, t in p3] == ["同名-展开.xlsx", "同名-展开(2).xlsx"],
    "多个同名源文件进同一输出文件夹时自动加 (2) 不互相覆盖")
chk(mod.plan_outputs([DST])[0][1].endswith("synthetic_bom-展开.xlsx"),
    "拿结果文件再处理时不会出现「-展开-展开」")
chk(mod.plan_outputs([SRC], "D:\\tmp")[0][1] == os.path.join("D:\\tmp", "synthetic_bom-展开.xlsx"),
    "指定输出文件夹时全部落到该文件夹")

print("\n通过 %d 项，不符 %d 项" % (len(OK), len(NG)))
if NG:
    for m in NG:
        print("  -", m)
sys.exit(1 if NG else 0)
