# -*- coding: utf-8 -*-
"""全 sheet 扫描：每张表能否用「物料编码->品类字典」分类求和，并跟成本分析 3 列基准比"""
import openpyxl
from collections import OrderedDict
import importlib.util
_spec = importlib.util.spec_from_file_location(
    "acc117", r"D:/calculator_python/pythonProject1/account_v1.1.7.py")
m = importlib.util.module_from_spec(_spec); _spec.loader.exec_module(m)
entries = m.load_category_dict()

SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
wb = openpyxl.load_workbook(SRC, data_only=True)

BENCH = {
 "FH-PLUS-EU": {"PCBA":112.3045,"包材":67.9396,"电气":14.5,"辅材":52.3415,"结构":522.82,
                "连接器":39.404,"铜铝排":11.8,"线束":70.32,"消防":25,"总计":916.4296},
 "FH3":        {"PCBA":149.40608,"包材":26.5,"电气":14.5,"辅材":87.28636,"结构件":384.37,
                "连接器":46.778,"铜铝排":11.05,"线束":36.62,"总计":756.51044},
 "US5000":     {"PCBA":357.31249,"包材":31.03,"辅材":44.49722,"结构件":176.12,
                "连接器":96.7812,"铜铝排":26.64,"线束":106.12,"总计":838.50091},
}

def num(v):
    if v is None: return None
    if isinstance(v, (int, float)): return float(v)
    s = str(v).replace(",", "").strip()
    if not s or s.startswith("#"): return None
    try: return float(s)
    except Exception: return None

report = {}
for name in wb.sheetnames:
    ws = wb[name]
    # 找表头行：含「物料编码」或「料品编码」
    hrow = hdr = None
    c_code = c_tot = c_cls = None
    for r in range(1, 6):
        h = {}
        for c in range(1, min(ws.max_column, 45) + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None:
                h.setdefault(str(v).strip().replace("\n", ""), c)
        for k in h:
            if "物料编码" in k or "料品编码" in k:
                hrow, hdr = r, h
                break
        if hrow: break
    if hrow is None:
        report[name] = ("无表头", None, None, None, None)
        continue
    for k, c in hdr.items():
        if c_code is None and ("物料编码" in k or "料品编码" in k): c_code = c
        if c_tot is None and k in ("价税合计", "总价", "更新后总价"): c_tot = c
        if c_cls is None and k == "分类": c_cls = c
    if c_tot is None: c_tot = hdr.get("更新后总价")
    if c_code is None or c_tot is None:
        report[name] = ("无金额列", None, None, None, None)
        continue
    last = 0
    for r in range(hrow + 1, min(ws.max_row, 3600) + 1):
        if any(ws.cell(row=r, column=c).value is not None
               for c in range(1, min(ws.max_column, 45) + 1)):
            last = r
    agg, unmatched, total, n = OrderedDict(), [], 0.0, 0
    for r in range(hrow + 1, last + 1):
        code = ws.cell(row=r, column=c_code).value
        a = num(ws.cell(row=r, column=c_tot).value)
        if a is None: continue
        n += 1; total += a
        src_cls = None
        if c_cls:
            v = ws.cell(row=r, column=c_cls).value
            src_cls = str(v).strip() if v is not None else None
        cat = src_cls or (m.lookup_category(entries, code) if code else None)
        if cat:
            cat = m.CATEGORY_NAME_ALIAS.get(cat, cat)
            agg[cat] = agg.get(cat, 0.0) + a
        else:
            unmatched.append((str(code or "").strip(), a))
    report[name] = ("OK", (hrow, c_code, c_tot, c_cls), (agg, unmatched, total, n), last)

print("sheet | 表头行 | 编码列 | 金额列 | 分类列 | 行数 | 合计")
for k, v in report.items():
    if v[0] != "OK":
        print(f"  {k:<34}| {v[0]}")
    else:
        (hr, cc, ct, cl), (agg, un, tot, n), last = v[1], v[2], v[3]
        print(f"  {k:<34}| h{hr} | c{cc} | c{ct} | c{cl} | {n} | {round(tot,6)}")

print("\n\n===== 与三列基准比对（只看有金额的 sheet）=====")
for name, v in report.items():
    if v[0] != "OK": continue
    agg, un, tot, n = v[2]
    if tot <= 0: continue
    best = None
    for bn, bmap in BENCH.items():
        hits = 0; tot_ok = False
        for k, bv in bmap.items():
            g = tot if k == "总计" else agg.get(k)
            if g is not None and abs(g - bv) < 1e-6: hits += 1
        if abs(tot - bmap["总计"]) < 1e-6: tot_ok = True
        best = max(best, (hits, bn, tot_ok), key=lambda x: (x[0], x[2])) if best else (hits, bn, tot_ok)
    hits, bn, tok = best
    flag = " ★总计一致" if tok else ""
    print(f"  {name:<34} 最像 {bn:<12} 品类命中 {hits}/{len(BENCH[bn])-1}{flag}")
    if tok:
        print("     明细:", {k: round(agg.get(k, 0.0), 6) for k in BENCH[bn] if k != "总计"})
        print("     基准:", {k: BENCH[bn][k] for k in BENCH[bn] if k != "总计"})
wb.close()
