# -*- coding: utf-8 -*-
"""核对 US5000 sheet：按「分类」列汇总价税合计，与成本分析基准列比对"""
import openpyxl
from collections import OrderedDict

SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
wb = openpyxl.load_workbook(SRC, data_only=True)
ws = wb["US5000"]

# 表头
hdr = {}
for c in range(1, ws.max_column + 1):
    v = ws.cell(row=1, column=c).value
    if v is not None:
        hdr[str(v).strip()] = c
print("表头:", hdr)

# 真实最后一行
last = 0
for r in range(1, 3000):
    if any(ws.cell(row=r, column=c).value is not None for c in range(1, ws.max_column + 1)):
        last = r
print("真实最后一行:", last)

c_code = hdr.get("料品编码")
c_name = hdr.get("料品名称")
c_type = hdr.get("子项类型")
c_cls  = hdr.get("分类")
c_amt  = hdr.get("价税合计")
c_qty  = hdr.get("实际用量")
c_std  = hdr.get("标准用量")
c_pri  = hdr.get("含税单价")

def num(v):
    if v is None: return None
    if isinstance(v, (int, float)): return float(v)
    s = str(v).replace(",", "").strip()
    try: return float(s)
    except Exception: return None

agg = OrderedDict()
types = OrderedDict()
cls_of_code = {}
total = 0.0
nrow = 0
for r in range(2, last + 1):
    code = ws.cell(row=r, column=c_code).value
    amt = num(ws.cell(row=r, column=c_amt).value)
    typ = ws.cell(row=r, column=c_type).value
    cls = ws.cell(row=r, column=c_cls).value
    if amt is None:
        amt = 0.0
    if code is None and cls is None:
        continue
    nrow += 1
    total += amt
    key = str(cls).strip() if cls is not None else "(空)"
    agg[key] = agg.get(key, 0.0) + amt
    t = str(typ).strip() if typ is not None else "(空)"
    types[t] = types.get(t, 0) + 1
    if code is not None:
        cls_of_code[str(code).strip()] = key

print(f"\n数据行数: {nrow}   总价税合计: {round(total, 8)}")
print("子项类型分布:", dict(types))
print("\n按「分类」列汇总：")
for k, v in sorted(agg.items(), key=lambda x: -x[1]):
    print(f"  {k:<8} {round(v, 6):>14}")

print("\n基准（成本分析 sheet 的 US5000 列）：")
BASE = {"PCBA":357.31249,"包材":31.03,"辅材":44.49722,"结构件":176.12,
        "连接器":96.7812,"铜铝排":26.64,"线束":106.12,"总计":838.50091}
for k, v in BASE.items():
    got = total if k == "总计" else agg.get(k, 0.0)
    ok = "OK " if abs(got - v) < 1e-6 else "差异"
    print(f"  {k:<8} 基准={v:<14} 脚本={round(got,6):<14} {ok} 差={round(got-v,6)}")

print("\n容量核对: 基准 4800 ; 电芯行:")
for r in range(2, last + 1):
    nm = ws.cell(row=r, column=c_name).value
    if nm and ("电芯" in str(nm) or "LFP" in str(nm).upper()):
        print(f"  r{r}: {ws.cell(row=r,column=c_code).value} | {nm} | "
              f"标准={ws.cell(row=r,column=c_std).value} 实际={ws.cell(row=r,column=c_qty).value} | "
              f"分类={ws.cell(row=r,column=c_cls).value}")
wb.close()
