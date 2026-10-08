# -*- coding: utf-8 -*-
"""量化：按手填改字典后，260831 基准表的品类汇总会偏多少"""
import collections, openpyxl

SRC831 = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-08/260831-11FB20000ZA-20001.xlsx"

# 260831 源表自身「品类」列（第 12 列）算出来的 11 类（= 基准）
wb = openpyxl.load_workbook(SRC831, data_only=True)
ws = wb[wb.sheetnames[0]]
ALIAS = {"结构件": "结构", "铜排": "铜铝排", "电池": "电芯"}
by_cat = collections.OrderedDict()
detail = collections.defaultdict(list)
tot = 0.0
for r in range(2, ws.max_row + 1):
    code = ws.cell(row=r, column=3).value
    cat = ws.cell(row=r, column=12).value
    amt = ws.cell(row=r, column=11).value      # K 列 = 价税合计
    if code is None:
        continue
    code = str(code).strip()
    if code == "合计":
        continue
    cat = "" if cat is None else str(cat).strip()
    try:
        a = float(amt) if amt is not None else 0.0
    except Exception:
        a = 0.0
    tot += a
    key = ALIAS.get(cat, cat) if cat else "(成品/空)"
    by_cat[key] = by_cat.get(key, 0.0) + a

print("260831 源表自身品类汇总（= 复现基准，合计 %.6f）：" % tot)
for k, v in by_cat.items():
    print(f"   {k:<10} {round(v, 6):>14}")

# 受影响的 22 行金额
CHG = {"5STAS05": ("辅材", "结构"), "5STPT02": ("辅材", "结构"), "5STPT01": ("结构件", "辅材"),
       "5STPT03": ("辅材", "PCBA"), "5PMPA06": ("辅材", "包材"), "5PMPA07": ("辅材", "包材"),
       "5PMPA08": ("辅材", "包材"), "5PMAS02": ("辅材", "包材")}
print("\n受影响的明细行：")
delta = collections.defaultdict(float)
for r in range(2, ws.max_row + 1):
    code = ws.cell(row=r, column=3).value
    if code is None:
        continue
    code = str(code).strip()
    pre = code.split("-")[0].upper()
    if pre not in CHG:
        continue
    amt = ws.cell(row=r, column=11).value
    try:
        a = float(amt) if amt is not None else 0.0
    except Exception:
        a = 0.0
    old, new = CHG[pre]
    nm = str(ws.cell(row=r, column=5).value or "")[:22]
    print(f"   r{r:<4} {code:<20} {nm:<24} {old:<6}->{new:<6} 金额={round(a,6)}")
    delta[old] -= a
    delta[new] += a
print("\n各品类增减：")
for k, v in delta.items():
    if abs(v) > 1e-12:
        print(f"   {k:<10} {round(v, 6):>+14}")
wb.close()
