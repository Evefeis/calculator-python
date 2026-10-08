# -*- coding: utf-8 -*-
"""改字典前的影响面探查：
   (a) 要改的前缀在 260831 字典源表里是否存在、是什么品类
   (b) 现有字典里这些前缀下都有哪些条目
"""
import collections, openpyxl, importlib.util

SRC831 = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-08/260831-11FB20000ZA-20001.xlsx"

CHANGE = {  # 前缀 -> 新品类（手填/表内分类列为准）
    "5STPT03": "PCBA", "5STPT02": "结构", "5STPT01": "辅材", "5STAS05": "结构",
    "5PMPA06": "包材", "5PMPA07": "包材", "5PMPA08": "包材", "5PMAS02": "包材",
    "5STTM01": "结构", "5STTM02": "辅材", "AESTP03": "辅材", "5STFA04": "辅材",
    "4CACL01": "电芯", "3SYEE02": "电气", "5STPA01": "结构",
}
EXTRA_CODE = {"5STPT03-20081": "结构"}

# ---- (a) 260831 源表里这些前缀的行 ----
wb = openpyxl.load_workbook(SRC831, data_only=True)
ws = wb[wb.sheetnames[0]]
hit = collections.OrderedDict()
for r in range(2, ws.max_row + 1):
    code = ws.cell(row=r, column=3).value
    cat = ws.cell(row=r, column=12).value
    if code is None:
        continue
    code = str(code).strip()
    cat = "" if cat is None else str(cat).strip()
    pre = code.split("-")[0].upper()
    pre5 = code[:5].upper()
    for p in CHANGE:
        if pre == p or pre5 == p or code.upper() == p or code.upper().startswith(p):
            hit.setdefault(p, []).append((r, code, cat))
print("=== (a) 260831 源表里要改的前缀 ===")
for p, rows in hit.items():
    print(f"  {p:<9} 新品类={CHANGE[p]:<5} 源表命中 {len(rows)} 行:")
    for r, code, cat in rows[:12]:
        print(f"       r{r:<4} {code:<20} 源表品类={cat or '(空)'}")
if not hit:
    print("  （无任何命中 —— 改这些前缀不影响 260831 复现）")
for p in CHANGE:
    if p not in hit:
        print(f"  {p:<9} 源表无此前缀 -> 纯新增，零影响")
wb.close()

# ---- (b) 现有字典条目 ----
_spec = importlib.util.spec_from_file_location(
    "acc117", r"D:/calculator_python/pythonProject1/account_v1.1.7.py")
m = importlib.util.module_from_spec(_spec); _spec.loader.exec_module(m)
entries = m.load_category_dict()
print(f"\n=== (b) 现有字典 {len(entries)} 条 ===")
print("  完整编码条目:", [(p, c) for p, c in entries if len(p) > 12])
for p, c in entries:
    if p in CHANGE or p.startswith(tuple(CHANGE)) or p in EXTRA_CODE:
        print(f"    命中前缀 {p:<20} -> {c}")
