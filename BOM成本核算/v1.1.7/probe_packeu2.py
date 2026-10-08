# -*- coding: utf-8 -*-
"""细看 PACK-EU-非加热20007-带消防：逐行品类 + 找出线束/辅材超出的行 + 检查是否有第二块"""
import openpyxl
from collections import OrderedDict
import importlib.util
_spec = importlib.util.spec_from_file_location(
    "acc117", r"D:/calculator_python/pythonProject1/account_v1.1.7.py")
m = importlib.util.module_from_spec(_spec); _spec.loader.exec_module(m)
entries = m.load_category_dict()

SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
wb = openpyxl.load_workbook(SRC, data_only=True)
ws = wb["PACK-EU-非加热20007-带消防"]

def num(v):
    if v is None: return None
    if isinstance(v, (int, float)): return float(v)
    try: return float(str(v).replace(",", "").strip())
    except Exception: return None

print("行 | 层次 | 物料编码 | 品名 | 数量 | 单价 | 总价 | 品类")
for r in range(3, 90):
    code = ws.cell(row=r, column=6).value
    lv = "".join([str(ws.cell(row=r, column=c).value or "").strip() for c in (2,3,4,5)])
    nm = str(ws.cell(row=r, column=7).value or "").strip()[:32]
    qty = ws.cell(row=r, column=11).value
    pri = ws.cell(row=r, column=13).value
    tot = ws.cell(row=r, column=14).value
    if code is None and not lv and not nm:
        continue
    cat = m.lookup_category(entries, code) if code else None
    print(f"{r:<3}| {lv:<6}| {str(code or ''):<18}| {nm:<34}| {str(qty or ''):<5}| "
          f"{str(pri or ''):<9}| {str(tot or ''):<9}| {cat or '-'}")

# 重复编码统计
print("\n--- 同一编码出现多次的行 ---")
seen = OrderedDict()
for r in range(3, 90):
    code = ws.cell(row=r, column=6).value
    if code is None: continue
    code = str(code).strip()
    t = num(ws.cell(row=r, column=14).value)
    if t:
        seen.setdefault(code, []).append((r, t))
for k, v in seen.items():
    if len(v) > 1:
        print(f"  {k}: {v}")
wb.close()
