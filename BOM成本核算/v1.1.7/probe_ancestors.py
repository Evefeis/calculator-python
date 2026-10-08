# -*- coding: utf-8 -*-
"""调试：把 M1D / M7 电芯行的祖先链、各级用量、连乘结果打出来。"""
import sys
import importlib.util
import openpyxl

SRC = r"D:\calculator_python\pythonProject1\account_v1.1.7.py"
spec = importlib.util.spec_from_file_location("acct117", SRC)
mod = importlib.util.module_from_spec(spec)
sys.modules["acct117"] = mod
spec.loader.exec_module(mod)

for fn in ("cap_260914-22M1DAFICAA-20001.xlsx", "cap_260907-22M7AEUICAA-20013.xlsx"):
    p = r"D:\calculator_python\BOM成本核算\v1.1.7\out_summary_check" + "\\" + fn
    wb = openpyxl.load_workbook(p, data_only=True)
    ws = wb[wb.sheetnames[0]]
    header = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
    print("=" * 96)
    print(fn, "列 =", header)
    code_col = mod._find_col(header, ["料品编码", "子项编码", "物料编码", "物料号"], 3)
    name_col = mod._find_col(header, ["料品名称", "子项名称", "物料名称", "品名"], 5)
    spec_col = mod._find_col(header, ["规格"])
    type_col = mod._find_col(header, ["子项类型", "类型"])
    level_col = mod._find_col(header, ["展开级别", "层级", "级别"], 2)
    qty_col = mod._find_col(header, ["实际用量", "实际耗用", "用量", "数量", "标准用量"])
    print(f"code_col={code_col} name_col={name_col} type_col={type_col} level_col={level_col} qty_col={qty_col}")
    max_row = ws.max_row
    level_map = {}
    for r in range(2, max_row + 1):
        raw = ws.cell(row=r, column=level_col).value
        digits = "".join(filter(str.isdigit, str(raw))) if raw is not None else ""
        level_map[r] = int(digits) if digits else 999
    from collections import Counter
    print("level_map 取值分布:", dict(Counter(level_map.values())))
    print("qty 列取值样例:", [ws.cell(row=r, column=qty_col).value for r in range(2, 12)])

    def lv(r):
        v = level_map.get(r)
        return v if isinstance(v, int) and v < 999 else None

    def ancestors(r):
        out = []
        cur = lv(r)
        if cur is None:
            return out
        for j in range(r - 1, 1, -1):
            lj = lv(j)
            if lj is None or lj >= cur:
                continue
            if not out or lv(out[-1]) > lj:
                out.append(j)
        out.reverse()
        return out

    n = 0
    for r in range(2, max_row + 1):
        code = str(ws.cell(row=r, column=code_col).value or "").strip()
        name = str(ws.cell(row=r, column=name_col).value or "").strip()
        if not mod.is_battery_cell_body(code, name):
            continue
        n += 1
        anc = ancestors(r)
        qs = [mod.parse_number(ws.cell(row=j, column=qty_col).value) for j in anc]
        mult = 1.0
        for q in qs:
            if q:
                mult *= q
        own = mod.parse_number(ws.cell(row=r, column=qty_col).value)
        print(f"\n  电芯 行{r} L{lv(r)} {code} 自身用量={own}  → 祖先 {len(anc)} 个，连乘={mult}，颗数={mult * (own or 0)}")
        for j, q in zip(anc, qs):
            print(f"      ↑ 行{j:<4} L{lv(j):<4} {str(ws.cell(row=j, column=code_col).value):<20} "
                  f"{str(ws.cell(row=j, column=name_col).value or '')[:26]:<28} 用量={q}")
        if n >= 3:
            break
    print(f"  （该表电芯行共 {sum(1 for r in range(2, max_row + 1) if mod.is_battery_cell_body(str(ws.cell(row=r, column=code_col).value or ''), str(ws.cell(row=r, column=name_col).value or '')))} 条）")
    wb.close()
