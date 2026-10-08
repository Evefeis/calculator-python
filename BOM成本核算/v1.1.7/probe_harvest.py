# -*- coding: utf-8 -*-
"""从 US5000 的「分类」列收获（前缀 -> 品类），列出字典里还没有的"""
import openpyxl
from collections import OrderedDict
import importlib.util
_spec = importlib.util.spec_from_file_location(
    "acc117", r"D:/calculator_python/pythonProject1/account_v1.1.7.py")
m = importlib.util.module_from_spec(_spec); _spec.loader.exec_module(m)
entries = m.load_category_dict()
have = {p for p, _ in entries}

SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
wb = openpyxl.load_workbook(SRC, data_only=True)
ws = wb["US5000"]

pairs = OrderedDict()   # 前缀 -> set(品类)
conflict = OrderedDict()
for r in range(2, 675):
    code = str(ws.cell(row=r, column=3).value or "").strip()
    cls = ws.cell(row=r, column=5).value
    if not code or not cls: continue
    cat = m.CATEGORY_NAME_ALIAS.get(str(cls).strip(), str(cls).strip())
    pre = code.split("-")[0].upper() if "-" in code else code.upper()
    if len(pre) > 7: continue
    pairs.setdefault(pre, set()).add(cat)

new = {p: list(v)[0] for p, v in pairs.items()
       if p not in have and len(v) == 1 and list(v)[0] in m.CATEGORY_FIXED_ORDER}
multi = {p: sorted(v) for p, v in pairs.items() if len(v) > 1}
print(f"US5000 分类列覆盖前缀 {len(pairs)} 个，其中字典已有 {sum(1 for p in pairs if p in have)} 个")
print(f"\n可以新增的（字典没有、且该前缀下品类唯一）共 {len(new)} 个：")
for p, c in sorted(new.items()):
    print(f"  {p:<10} -> {c}")
print(f"\n同一前缀出现多个品类的（不动）：{len(multi)}")
for p, v in list(multi.items())[:12]:
    print(f"  {p:<10} -> {v}")
wb.close()
