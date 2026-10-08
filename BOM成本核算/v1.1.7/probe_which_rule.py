# -*- coding: utf-8 -*-
"""只读探针：复刻清洗流程，定位是哪条规则清掉了这些 标准行 的价格；并检查展开级别的类型。"""
import sys
import importlib.util
import openpyxl

SRC = r"D:\calculator_python\pythonProject1\account_v1.1.7.py"
RAW = r"D:\工作\成本核算-脚本版\原始数据\260825-11FB20000ZA-20001.xlsx"

spec = importlib.util.spec_from_file_location("acct117", SRC)
mod = importlib.util.module_from_spec(spec)
sys.modules["acct117"] = mod
spec.loader.exec_module(mod)

TARGETS = {"5PMPA04-20128", "5STAS08-20742", "1PAQT01-00053", "5PMPA10-20050",
           "5PMPA05-20088", "5PMPA05-20089", "5PMPA09-20049"}

wb = openpyxl.load_workbook(RAW)
ws = wb.active
if hasattr(ws, '_images'):
    ws._images.clear()
for mc in list(ws.merged_cells.ranges):
    if mc.min_row <= 37:
        ws.unmerge_cells(str(mc))
ws.delete_rows(1, 37)
for mc in list(ws.merged_cells.ranges):
    if mc.min_row == 1:
        ws.unmerge_cells(str(mc))

target_delete_headers = ["标准用量", "基本用量", "子项项次", "类型", "成品编码", "替代类型",
                         "是否生效", "生效日期", "失效日期", "未税单价", "平均含税单价",
                         "平均未税单价", "平均未税合计", "平均单价选取时间"]
cur = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
kill = [i for i, n in enumerate(cur, 1) if "实际用量" not in n and "实际耗用" not in n and n in target_delete_headers]
for i in sorted(kill, reverse=True):
    ws.delete_cols(i, 1)

header = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
type_col = header.index("子项类型") + 1
price_col = header.index("含税单价") + 1
amount_col = header.index("价税合计") + 1
code_col = header.index("料品编码") + 1
name_col = header.index("料品名称") + 1
level_col = header.index("展开级别") + 1
max_row = ws.max_row
print(f"max_row={max_row} 列={header}")

# ---- 展开级别 类型统计 ----
from collections import Counter
types = Counter()
vals = Counter()
for r in range(2, max_row + 1):
    v = ws.cell(row=r, column=level_col).value
    types[type(v).__name__] += 1
    vals[repr(v)] += 1
print("展开级别 值类型分布:", dict(types))
print("展开级别 取值分布:", dict(vals))

level_map = {}
for r in range(2, max_row + 1):
    lvl_val = ws.cell(row=r, column=level_col).value
    parsed = None
    if lvl_val is not None:
        digits = "".join(filter(str.isdigit, str(lvl_val).strip()))
        if digits:
            parsed = int(digits)
    level_map[r] = parsed if parsed is not None else 999
print("解析后 level_map 取值分布:", dict(Counter(level_map.values())))

# ---- 分组 ----
groups, cur_g = [], []
for r in range(2, max_row + 1):
    t = str(ws.cell(row=r, column=type_col).value or "").strip()
    if t == "标准":
        if cur_g: groups.append(cur_g)
        cur_g = [r]
    elif t == "替代":
        if cur_g: cur_g.append(r)
        else: cur_g = [r]
    else:
        if cur_g: groups.append(cur_g); cur_g = []
if cur_g: groups.append(cur_g)

discarded = []
for g in groups:
    retained = mod.select_retained_row(g, ws, price_col, amount_col, False)
    for r in g:
        t = str(ws.cell(row=r, column=type_col).value or "").strip()
        if t == "替代" and r != retained:
            discarded.append(r)
print(f"\n分组数={len(groups)} 未取用替代行={len(discarded)}")

rule1, rule2, rule3, rule4 = set(), set(), set(), set()
for dis_r in discarded:
    rule1.add(dis_r); rule1.update(mod.get_subordinate_rows(dis_r, max_row, level_map))
for r in range(2, max_row + 1):
    if mod.is_battery_cell(ws.cell(row=r, column=code_col).value, ws.cell(row=r, column=name_col).value):
        rule2.add(r); rule2.update(mod.get_subordinate_rows(r, max_row, level_map))
for r in range(2, max_row + 1):
    code_str = str(ws.cell(row=r, column=code_col).value or "").strip()
    if code_str.startswith('4'):
        sub = mod.get_subordinate_rows(r, max_row, level_map)
        if sub:
            p_lvl = level_map.get(r, 0)
            direct = [sr for sr in sub if level_map.get(sr) == p_lvl + 1] or [sub[0]]
            if any((str(ws.cell(row=cr, column=code_col).value or "").strip() or " ")[0].isdigit() is False
                   and str(ws.cell(row=cr, column=code_col).value or "").strip() for cr in direct):
                rule3.add(r); rule3.update(sub)
for r in range(2, max_row + 1):
    if mod.is_invalid_part_code(ws.cell(row=r, column=code_col).value):
        rule4.add(r)

rows_to_clear = rule1 | rule2 | rule3 | rule4
print(f"各规则命中行数: 9.1={len(rule1)} 9.2={len(rule2)} 9.3={len(rule3)} 9.4={len(rule4)} 合计={len(rows_to_clear)}")

print("\n=== 目标行被哪条规则命中 ===")
for r in range(2, max_row + 1):
    code = str(ws.cell(row=r, column=code_col).value or "").strip()
    if code not in TARGETS:
        continue
    tags = [n for n, s in (("9.1", rule1), ("9.2", rule2), ("9.3", rule3), ("9.4", rule4)) if r in s]
    print(f"   行{r} {code:<18} L{level_map[r]:<4} 单价={ws.cell(row=r, column=price_col).value!s:<8} "
          f"命中规则={tags or '无（在 step10 被同组清空）'}")

print("\n=== 行 203 附近的 level_map（原始数据里的电解电容那一段）===")
for r in range(198, 256, 3):
    code = str(ws.cell(row=r, column=code_col).value or "").strip()
    print(f"   行{r} level={level_map[r]:<5} [{str(ws.cell(row=r, column=type_col).value or '').strip():<4}] "
          f"{code:<18} {str(ws.cell(row=r, column=name_col).value or '')[:22]}")
