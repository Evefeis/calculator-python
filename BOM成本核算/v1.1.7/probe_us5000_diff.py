# -*- coding: utf-8 -*-
"""定位 US5000 清洗前后「价税合计」发生变化的行"""
import openpyxl, importlib.util
from collections import OrderedDict

SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
OUTX = r"D:/calculator_python/BOM成本核算/v1.1.7/_run_us5000/out.xlsx"

def num(v):
    if v is None: return None
    if isinstance(v, (int, float)): return float(v)
    s = str(v).replace(",", "").strip()
    try: return float(s)
    except Exception: return None

wb0 = openpyxl.load_workbook(SRC, data_only=True)
ws0 = wb0["US5000"]
h0 = {str(ws0.cell(row=1, column=c).value or "").strip(): c for c in range(1, ws0.max_column + 1)}
print("原始表头:", h0)

raw = OrderedDict()
rowcnt = 0
for r in range(2, 676):
    code = ws0.cell(row=r, column=h0["料品编码"]).value
    if code is None: continue
    code = str(code).strip()
    key = (r, code)
    raw[r] = dict(code=code,
                  name=str(ws0.cell(row=r, column=h0["料品名称"]).value or "")[:26],
                  typ=str(ws0.cell(row=r, column=h0["子项类型"]).value or ""),
                  qty=num(ws0.cell(row=r, column=h0["实际用量"]).value) if "实际用量" in h0 else None,
                  pri=num(ws0.cell(row=r, column=h0["含税单价"]).value),
                  amt=num(ws0.cell(row=r, column=h0["价税合计"]).value),
                  cls=str(ws0.cell(row=r, column=h0["分类"]).value or ""))
    rowcnt += 1
wb0.close()

wb1 = openpyxl.load_workbook(OUTX, data_only=True)
ws1 = wb1["US5000"]
h1 = {str(ws1.cell(row=1, column=c).value or "").strip(): c for c in range(1, ws1.max_column + 1)}
print("清洗后表头:", h1)
last1 = 0
for r in range(1, ws1.max_row + 1):
    if ws1.cell(row=r, column=h1["料品编码"]).value is not None:
        last1 = r
print("清洗后数据行 2..%d" % last1)
out = OrderedDict()
for r in range(2, last1 + 1):
    code = ws1.cell(row=r, column=h1["料品编码"]).value
    if code is None: continue
    out[r] = dict(code=str(code).strip(),
                  name=str(ws1.cell(row=r, column=h1["料品名称"]).value or "")[:26],
                  typ=str(ws1.cell(row=r, column=h1["子项类型"]).value or ""),
                  qty=num(ws1.cell(row=r, column=h1["实际用量"]).value),
                  pri=num(ws1.cell(row=r, column=h1["含税单价"]).value),
                  amt=num(ws1.cell(row=r, column=h1["价税合计"]).value),
                  cls=str(ws1.cell(row=r, column=h1["分类"]).value or ""))
wb1.close()

print(f"\n原始数据行 {len(raw)}  清洗后 {len(out)}")
print("\n--- 金额发生变化的行（按出现顺序配对） ---")
rw = list(raw.values()); ow = list(out.values())
diff_tot = 0.0
for i in range(max(len(rw), len(ow))):
    a = rw[i] if i < len(rw) else None
    b = ow[i] if i < len(ow) else None
    if a is None or b is None:
        print(f"  [{i}] 行数不齐: 原始={a} 清洗={b}")
        continue
    if a["code"] != b["code"]:
        print(f"  [{i}] 料号错位: 原始={a['code']} 清洗={b['code']}")
        continue
    av = a["amt"] or 0.0
    bv = b["amt"] or 0.0
    if abs(av - bv) > 1e-9:
        diff_tot += bv - av
        print(f"  [{i}] {a['code']:<18} {a['name'][:24]:<26} 类型={a['typ']:<4} 分类={a['cls'] or b['cls']:<5} "
              f"单价格式={a['pri']} 数量={a['qty']}  原={av} -> 新={bv} (差 {round(bv-av,6)})")
print("\n金额净差:", round(diff_tot, 6))
