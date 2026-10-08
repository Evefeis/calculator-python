# -*- coding: utf-8 -*-
"""US5000：表里「分类」列 vs 我们的字典，两种口径下的品类汇总差异"""
import openpyxl
from collections import OrderedDict
import importlib.util
_spec = importlib.util.spec_from_file_location(
    "acc117", r"D:/calculator_python/pythonProject1/account_v1.1.7.py")
m = importlib.util.module_from_spec(_spec); _spec.loader.exec_module(m)
entries = m.load_category_dict()

SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
wb = openpyxl.load_workbook(SRC, data_only=True)
ws = wb["US5000"]

def num(v):
    if v is None: return 0.0
    if isinstance(v, (int, float)): return float(v)
    try: return float(str(v).replace(",", "").strip())
    except Exception: return 0.0

agg_col, agg_dic = OrderedDict(), OrderedDict()
un_dic = []
total = 0.0
for r in range(2, 675):
    code = str(ws.cell(row=r, column=3).value or "").strip()
    a = num(ws.cell(row=r, column=13).value)
    total += a
    cls = ws.cell(row=r, column=5).value
    if cls:
        k = m.CATEGORY_NAME_ALIAS.get(str(cls).strip(), str(cls).strip())
        agg_col[k] = agg_col.get(k, 0.0) + a
    k2 = m.lookup_category(entries, code)
    if k2:
        agg_dic[k2] = agg_dic.get(k2, 0.0) + a
    elif a:
        un_dic.append((code, str(ws.cell(row=r, column=6).value or "")[:26], a))

BASE = {"PCBA":357.31249,"包材":31.03,"辅材":44.49722,"结构":176.12,
        "连接器":96.7812,"铜铝排":26.64,"线束":106.12}
print(f"总计 = {round(total, 8)}   (基准 838.50091)")
print(f"\n{'品类':<8}{'基准':>13}{'表内分类列':>15}{'字典':>15}")
for k, v in BASE.items():
    print(f"{k:<8}{v:>13}{round(agg_col.get(k,0.0),6):>15}{round(agg_dic.get(k,0.0),6):>15}")
print(f"{'合计':<8}{'':>13}{round(sum(agg_col.values()),6):>15}{round(sum(agg_dic.values()),6):>15}")
extra = {k: round(v,4) for k, v in agg_dic.items() if k not in BASE}
print("\n字典多出来的类:", extra)
print(f"字典未匹配 {len(un_dic)} 行，金额合计 {round(sum(x[2] for x in un_dic),6)}")
for x in un_dic[:15]:
    print("   ", x)
wb.close()
