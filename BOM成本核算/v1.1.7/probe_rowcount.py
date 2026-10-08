# -*- coding: utf-8 -*-
"""只读探针：为什么新跑出来的行数(829) 和 已有核算后数据(787) 不一致。"""
import os
from collections import Counter
from openpyxl import load_workbook

RAW = r"D:\工作\成本核算-脚本版\原始数据\260825-11FB20000ZA-20001.xlsx"
OUT = r"D:\工作\成本核算-脚本版\核算后数据\260825-11FB20000ZA-20001.xlsx"
REF = r"D:\软件\微信文件\xwechat_files\wxid_pclkqxjt42g322_33ee\msg\file\2026-08\260831-11FB20000ZA-20001.xlsx"

# ---- 原始数据 ----
wb = load_workbook(RAW, data_only=True)
print("原始数据 sheets:", wb.sheetnames)
for sn in wb.sheetnames:
    print(f"   [{sn}] max_row={wb[sn].max_row} max_col={wb[sn].max_column}")
ws = wb[wb.sheetnames[0]]
print("   active =", wb.active.title)
hd = {str(ws.cell(row=38, column=c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
print("   表头行=38 列数:", len(hd))
n_data = 0
rows_raw = []
for r in range(39, ws.max_row + 1):
    code = ws.cell(row=r, column=hd["料品编码"]).value
    if code is None:
        continue
    code = str(code).strip()
    if not code:
        continue
    n_data += 1
    rows_raw.append((r, code, str(ws.cell(row=r, column=hd["子项类型"]).value or "").strip()))
print(f"   数据行 = {n_data}，末行号 = {ws.max_row}")
print("   子项类型分布:", Counter(t for _, _, t in rows_raw))
wb.close()


def read_out(p):
    w = load_workbook(p, data_only=True)
    s = w[w.sheetnames[0]]
    h = {str(s.cell(row=1, column=c).value or "").strip(): c for c in range(1, s.max_column + 1)}
    seq = []
    for r in range(2, s.max_row + 1):
        code = s.cell(row=r, column=h["料品编码"]).value
        if code is None:
            continue
        code = str(code).strip()
        if not code or code == "合计":
            continue
        seq.append((code, str(s.cell(row=r, column=h["子项类型"]).value or "").strip(),
                    s.cell(row=r, column=h["价税合计"]).value))
    w.close()
    return seq


a = read_out(OUT)
b = read_out(REF)
print(f"\n已有核算后数据 260825: {len(a)} 行 | 用户参照 260831: {len(b)} 行")
print("子项类型分布  260825:", Counter(t for _, t, _ in a))
print("子项类型分布  260831:", Counter(t for _, t, _ in b))

print(f"\n原始数据(去掉37行表头) {len(rows_raw)} 行 | 子项类型分布:", Counter(t for _, _, t in rows_raw))

# 逐行比对 原始数据 vs 已有核算后数据
seq_raw = [(c, t) for _, c, t in rows_raw]
print("\n=== 原始数据 vs 已有核算后数据：首个分歧位置 ===")
for i, (x, y) in enumerate(zip(seq_raw, [(c, t) for c, t, _ in a])):
    if x != y:
        print(f"   第{i + 1}行分歧: 原始={x}  已有={y}")
        break
else:
    print("   前 %d 行完全一致" % min(len(seq_raw), len(a)))

print("\n=== 编码出现次数差（原始 - 已有）===")
ca = Counter(c for c, _ in seq_raw)
cb = Counter(c for c, _, _ in a)
d = {k: ca.get(k, 0) - cb.get(k, 0) for k in set(ca) | set(cb) if ca.get(k, 0) != cb.get(k, 0)}
print("   有差异的编码数:", len(d))
for k, v in sorted(d.items(), key=lambda kv: -abs(kv[1]))[:15]:
    nm = ""
    for _, c, n in [(r, c, n) for r, c, t in rows_raw for n in [""]]:
        pass
    print(f"     {k:<20} 原始 {ca.get(k, 0)} / 已有 {cb.get(k, 0)}  差 {v:+d}")

print("\n=== 已有核算后数据里 有金额的行数 vs 新跑结果 ===")
n_price_out = sum(1 for _, _, amt in a if isinstance(amt, (int, float)) and amt)
print(f"   已有 260825 有金额行 = {n_price_out}")
print(f"   参照 260831 有金额行 = {sum(1 for _, _, amt in b if isinstance(amt, (int, float)) and amt)}")
