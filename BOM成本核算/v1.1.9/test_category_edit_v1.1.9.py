# -*- coding: utf-8 -*-
"""「改品类 -> 总览自动更新」回归测试（v1.1.9 新特性）。

被测行为
  1. 数据表里有程序自动写出的「品类」列，且带下拉（Excel 数据验证）；
  2. 总览主表金额是 SUMIF 活公式，引用数据表的品类列 / 价税合计列；
  3. 因此在数据表里改一个料件的品类，总览的各类金额、WH成本、总计、
     「未分类合计」都会跟着变，**不用重新跑一遍脚本**。

怎么测
  用 overview_eval.OverviewReader 代替 Excel 求值：
  读一次 -> 改数据表某个品类单元格 -> 再读一次，比对增减。
"""
import os
import shutil
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from overview_eval import OverviewReader, cell          # noqa: E402

RAW = r"D:\工作\成本核算-脚本版\原始数据"
TMP = os.path.join(HERE, "_tmp_cat_edit")
os.makedirs(TMP, exist_ok=True)

import importlib.util                                    # noqa: E402
_spec = importlib.util.spec_from_file_location(
    "acc117", r"D:\calculator_python\pythonProject1\account_v1.1.9.py")
m7 = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(m7)

passed, failed = 0, []


def check(cond, msg):
    global passed
    if cond:
        passed += 1
        print(f"    ✅ {msg}")
    else:
        failed.append(msg)
        print(f"    ❌ {msg}")


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


print("=" * 84)
print("A. 数据表「品类」列：自动写出 + 下拉可选")

src = os.path.join(RAW, "260825-11FB20000ZA-20001.xlsx")
out = os.path.join(TMP, "260825_总览.xlsx")
m7.clean_single_excel(src, out, False, False, True)

wb = openpyxl.load_workbook(out, data_only=False)
ws = wb[wb.sheetnames[0]]
hdr = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
check("品类" in hdr, f"数据表里出现了「品类」列（第 {hdr.index('品类') + 1 if '品类' in hdr else '-'} 列）")
cat_col = hdr.index("品类") + 1 if "品类" in hdr else None
vals = [ws.cell(row=r, column=cat_col).value for r in range(2, ws.max_row)]
filled = [v for v in vals if v]
check(len(filled) > 0, f"品类列已自动填值：{len(filled)}/{len(vals)} 行有品类")
bad = [v for v in filled if str(v).strip() not in m7.CATEGORY_FIXED_ORDER]
check(not bad, f"填进去的都是固定 11 类之一（异常值 {bad[:3]}）")

dvs = list(ws.data_validations.dataValidation)
check(len(dvs) >= 1, f"至少有 1 个数据验证规则（实得 {len(dvs)}）")
if dvs:
    dv = dvs[0]
    check(dv.type == "list", f"类型是下拉列表（type={dv.type}）")
    f1 = str(dv.formula1 or "")
    ok_items = all(c in f1 for c in ("PCBA", "包材", "电芯", "集成母排"))
    check(ok_items, "下拉清单覆盖固定品类")
    rng = str(dv.sqref)
    check(rng.startswith(f"{openpyxl.utils.get_column_letter(cat_col)}2"), f"作用范围从第 2 行开始（{rng}）")

# A2：新建的「品类」列必须跟前面的表格长得一样。
#   新建列在源表里不存在，不带任何样式，不处理就是「没框线、字体也对不上」。
#   产品做法是照抄左邻列（源表最后一列）的字体 / 边框 / 对齐 / 表头底纹；
#   唯一例外是价格列上的黄（取用替代料）/ 橙（整组无值）成本高亮 ——
#   品类是文本，不该被涂成价格的高亮色，所以那几行允许没有填充。
def _style_sig(c):
    f, fo, b, a = c.fill, c.font, c.border, c.alignment
    sc = f.start_color
    fg = ((sc.type, sc.rgb if sc.type == "rgb" else None,
           sc.indexed if sc.type == "indexed" else None)
          if (f and f.fill_type) else None)
    return (fg, fo.name, fo.size, fo.bold,
            b.left.style if b.left else None, b.right.style if b.right else None,
            b.top.style if b.top else None, b.bottom.style if b.bottom else None,
            a.horizontal, a.vertical, a.wrap_text)


_last = m7.sheet_real_last_row(ws)
check(_style_sig(ws.cell(row=1, column=cat_col - 1)) == _style_sig(ws.cell(row=1, column=cat_col)),
      "表头「品类」的底纹 / 字体 / 框线 / 对齐与前面各列完全相同")
_hl = {"00FFFF00", "FFFF00", "00FFA500", "FFA500"}
_diff, _unexpected = [], []
for r in range(2, _last + 1):
    _left = ws.cell(row=r, column=cat_col - 1)
    if _style_sig(_left) == _style_sig(ws.cell(row=r, column=cat_col)):
        continue
    _diff.append(r)
    _f2 = _left.fill
    if not (_f2 and _f2.fill_type and _f2.start_color.rgb in _hl):
        _unexpected.append(r)
check(not _unexpected,
      f"数据行 / 合计行样式也与前面各列一致（{len(_diff)} 行按设计不抄价格高亮；"
      f"未预期差异 {_unexpected[:3]}）")
wb.close()

print()
print("=" * 84)
print("B. 总览金额是活公式（改品类即时联动）")

rd = OverviewReader(out)
g0 = rd.grid()
before = {c: num(cell(g0, c, 1)) for c in m7.CATEGORY_FIXED_ORDER}
before["总计"] = num(cell(g0, "总计", 1))
before["未分类合计"] = num(cell(g0, "未分类合计（随数据表品类调整实时变化）", 1))
before_wh = {c: num(cell(g0, c, 2)) for c in m7.CATEGORY_FIXED_ORDER}   # 改之前的 WH成本
rd.close()
check(any(v is not None for v in before.values()), "能读出总览主表金额")

# 找一行有金额的物料，把它的品类改到另一个类别
wb = openpyxl.load_workbook(out, data_only=False)
ws = wb[wb.sheetnames[0]]
hdr = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
cat_col = hdr.index("品类") + 1
amt_col = hdr.index("价税合计") + 1
code_col = hdr.index("料品编码") + 1
target_r = target_amt = old_cat = None
for r in range(2, ws.max_row):
    c_val = str(ws.cell(row=r, column=cat_col).value or "").strip()
    a_val = num(ws.cell(row=r, column=amt_col).value)
    if c_val and a_val and a_val > 1:
        target_r, target_amt, old_cat = r, a_val, c_val
        break
check(target_r is not None, f"找到一行可改的料件（第 {target_r} 行，{old_cat}，{target_amt} 元）")
new_cat = "消防" if old_cat != "消防" else "包材"
code_val = str(ws.cell(row=target_r, column=code_col).value)
ws.cell(row=target_r, column=cat_col).value = new_cat
wb.save(out)
wb.close()

rd = OverviewReader(out)
after = {c: num(cell(rd.grid(), c, 1)) for c in m7.CATEGORY_FIXED_ORDER}
after["总计"] = num(cell(rd.grid(), "总计", 1))
rd.close()

print(f"    把 {code_val}（{target_amt} 元）从 {old_cat} 改成 {new_cat}")
for c in m7.CATEGORY_FIXED_ORDER:
    a, b = before.get(c), after.get(c)
    av, bv = (a if isinstance(a, (int, float)) else 0.0), (b if isinstance(b, (int, float)) else 0.0)
    if abs(av - bv) > 1e-9:
        print(f"      {c:<8} {round(av, 4):>12} -> {round(bv, 4):>12}  ({round(bv - av, 4):+})")
check(abs((after.get(old_cat) or 0) - (before.get(old_cat) or 0) + target_amt) < 1e-6,
      f"{old_cat} 减少 {target_amt}（{before.get(old_cat)} -> {after.get(old_cat)}）")
check(abs((after.get(new_cat) or 0) - (before.get(new_cat) or 0) - target_amt) < 1e-6,
      f"{new_cat} 增加 {target_amt}（{before.get(new_cat)} -> {after.get(new_cat)}）")
check(abs((after.get("总计") or 0) - (before.get("总计") or 0)) < 1e-6,
      f"总计不变（{before.get('总计')} -> {after.get('总计')}）")

# WH成本也应跟着变：品类换了之后该品类的金额变了，WH成本 = 金额 ÷ 容量 必须同步重算
# （注意：一定要拿「改之前」那一次读到的 WH成本来比，不能改完再读两遍 —— 那样永远相等）
rd = OverviewReader(out)
g1 = rd.grid()
wh_after = num(cell(g1, old_cat, 2))
cap_after = num(cell(g1, "容量", 1))       # 9/24 起总览只剩底部「容量」行（B 列）
rd.close()
amt_after = after.get(old_cat) or 0.0
want_wh = (amt_after / cap_after) if (cap_after and cap_after > 0) else None
check(before_wh.get(old_cat) is not None and wh_after is not None
      and abs(wh_after - before_wh[old_cat]) > 1e-12
      and want_wh is not None and abs(wh_after - want_wh) < 1e-9,
      f"{old_cat} 的 WH成本跟着重算（{before_wh.get(old_cat)} -> {wh_after}；"
      f"应 = {round(amt_after, 4)} ÷ {cap_after} = {want_wh}）")

print()
print("=" * 84)
print("C. 未分类的料件：在数据表里选一个类别就能计入")

src2 = os.path.join(RAW, "260907-22M7AEUICAA-20013.xlsx")     # 有 85 行未分类
out2 = os.path.join(TMP, "M7_总览.xlsx")
m7.clean_single_excel(src2, out2, False, False, True)

rd = OverviewReader(out2)
g = rd.grid()
unc_before = num(cell(g, "未分类合计（随数据表品类调整实时变化）", 1))
tot_before = num(cell(g, "总计", 1))
rd.close()
check(unc_before is not None and unc_before > 0, f"未分类合计 = {round(unc_before, 4)} 元（应大于 0）")
check(tot_before is not None, f"总计 = {round(tot_before, 4)} 元")

wb = openpyxl.load_workbook(out2, data_only=False)
ws = wb[wb.sheetnames[0]]
hdr = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
cat_col = hdr.index("品类") + 1
amt_col = hdr.index("价税合计") + 1
n_fill, fill_amt = 0, 0.0
for r in range(2, ws.max_row):
    if not str(ws.cell(row=r, column=cat_col).value or "").strip():
        a = num(ws.cell(row=r, column=amt_col).value)
        if a:
            ws.cell(row=r, column=cat_col).value = "辅材"
            n_fill += 1
            fill_amt += a
wb.save(out2)
wb.close()

rd = OverviewReader(out2)
g = rd.grid()
unc_after = num(cell(g, "未分类合计（随数据表品类调整实时变化）", 1))
fu_after = num(cell(g, "辅材", 1))
tot_after = num(cell(g, "总计", 1))
rd.close()
print(f"    给 {n_fill} 行未分类料件选了「辅材」（合计 {round(fill_amt, 4)} 元）")
check(abs((unc_after or 0) - (unc_before or 0) + fill_amt) < 1e-6,
      f"未分类合计减少 {round(fill_amt, 4)}（{round(unc_before, 4)} -> {round(unc_after, 4)}）")
check(abs((tot_after or 0) - (tot_before or 0)) < 1e-6,
      f"总计不受影响（{round(tot_before, 4)} -> {round(tot_after, 4)}）")

print()
print("=" * 84)
print(f"通过 {passed} 项，失败 {len(failed)} 项")
for f in failed:
    print("   ❌ ", f)
print("结果:", "全部通过 ✅" if not failed else "存在失败 ❌")
