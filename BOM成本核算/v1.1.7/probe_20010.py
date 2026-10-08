# -*- coding: utf-8 -*-
import openpyxl
from collections import OrderedDict
import importlib.util
_spec = importlib.util.spec_from_file_location(
    "acc117", r"D:/calculator_python/pythonProject1/account_v1.1.7.py")
m = importlib.util.module_from_spec(_spec); _spec.loader.exec_module(m)
entries = m.load_category_dict()

SRC = r"D:/软件/微信文件/xwechat_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
wb = openpyxl.load_workbook(SRC, data_only=True)

for name, ccode, ctot, cname in [('PACK-EU-EVE-非加热20010-带消防(12g)', 6, 15, 7)]:
    ws = wb[name]
    hdr = {}
    for c in range(1, 46):
        v = ws.cell(row=2, column=c).value
        if v: hdr.setdefault(str(v).strip(), c)
    print(f"### {name}\n表头: {hdr}")
    agg = OrderedDict(); un = []; tot = 0.0
    for r in range(3, 93):
        code = ws.cell(row=r, column=ccode).value
        nm = str(ws.cell(row=r, column=cname).value or "").strip()
        t = ws.cell(row=r, column=ctot).value
        try: a = float(t) if t is not None and not str(t).startswith("#") else None
        except Exception: a = None
        cat = m.lookup_category(entries, code) if code else None
        if a:
            tot += a
            if cat: agg[cat] = agg.get(cat,0.0)+a
            else: un.append((str(code or ''), nm[:24], a))
        print(f"  {r:<3}| {str(code or ''):<18}| {nm[:30]:<32}| {str(t or ''):<9}| {cat or '-'}")
    print("合计:", round(tot,6), " 分类:", {k: round(v,4) for k,v in agg.items()})
    print("未匹配:", un)
wb.close()
