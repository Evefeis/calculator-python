# -*- coding: utf-8 -*-
"""v1.1.9 专项：USD 折算（币种 = USD 的行，含税单价与价税合计 ×1.13）。

用**合成小表**把口径钉死，不依赖真实数据：

  A. 精确性：USD 行两列恰好 = 原值 ×1.13（含小数位），非 USD 行一格不动
  B. 币种写法容错：USD / usd / " USD " / US$ / $ / 美元 都折算；
      CNY / 空 / 缺省 都不折算；输出里「币种」列原样保留（不改写成 CNY）
  C. ★ 折算时点在取价之前：勾「按最低价核算」时，选行结果与 v1.1.7 不同
     （USD 1.10 折算前低于 CNY 1.20、折算后 1.243 高于 1.20）
  D. 不勾「按最低价核算」时选行结果与 v1.1.7 一致（折算不改「有没有值」）
  E. ★ 勾「保留所有含税单价」时，未被取用的 USD 替代料单价也必须已折算
     （防回归：折算若插在第 9.5 步备份之后，第 10.5 步的还原会把它冲掉）
  F. 数量缺失的行：走金额兜底，仍是 ×1.13
  G. 表里没有「币种」列：整段跳过，与 v1.1.7 逐格一致

运行：D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe test_currency_v1.1.9.py
"""
import importlib.util
import os
import shutil
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
V119 = r"D:\calculator_python\pythonProject1\account_v1.1.9.py"
V117 = r"D:\calculator_python\pythonProject1\account_v1.1.7.py"
TMP = os.path.join(HERE, "_tmp_currency")
FACTOR = 1.13

sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def load_mod(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    m = importlib.util.module_from_spec(spec)
    sys.modules[name] = m
    spec.loader.exec_module(m)
    return m


m9 = load_mod("acct119", V119)
m7 = load_mod("acct117", V117)

fail = []
passed = [0]


def check(cond, msg):
    if cond:
        passed[0] += 1
        print(f"    ✅ {msg}")
    else:
        fail.append(msg)
        print(f"    ❌ {msg}")


HDR = ["行号", "展开级别", "料品编码", "子项类型", "料品名称", "规格", "单位名称",
       "实际用量", "采购时间", "币种", "含税单价", "价税合计"]


def make_book(path, rows, with_currency=True):
    """rows = [(编码, 类型, 名称, 用量, 币种, 单价, 价税合计)]，全部写成第 1 层级。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    hdr = HDR if with_currency else [h for h in HDR if h != "币种"]
    ws.append(hdr)
    for i, (code, typ, name, qty, cur, price, amount) in enumerate(rows, 1):
        rec = [i, 1, code, typ, name, "", "PCS", qty, "2026-09-09", cur, price, amount]
        if not with_currency:
            rec = [v for h, v in zip(HDR, rec) if h != "币种"]
        ws.append(rec)
    wb.save(path)
    wb.close()
    return path


def grid(path):
    wb = openpyxl.load_workbook(path)
    ws = wb[wb.sheetnames[0]]
    last = m9.sheet_real_last_row(ws)
    rows = [[ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
            for r in range(1, last + 1)]
    wb.close()
    return rows


def hdr_idx(rows, name):
    for i, v in enumerate(rows[0], 1):
        if str(v or "").strip() == name:
            return i
    return None


def run(rows, keep_all=False, keep_lowest=False, with_currency=True, tag="t", both=False):
    src = make_book(os.path.join(TMP, f"in_{tag}.xlsx"), rows, with_currency)
    out8 = os.path.join(TMP, f"out118_{tag}.xlsx")
    m9.clean_single_excel(src, out8, keep_all, keep_lowest)
    g8 = grid(out8)
    g7 = None
    if both:
        out7 = os.path.join(TMP, f"out117_{tag}.xlsx")
        m7.clean_single_excel(src, out7, keep_all, keep_lowest)
        g7 = grid(out7)
    return g8, g7


def cell_same(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 1e-9
    if (a is None or str(a).strip() == "") and (b is None or str(b).strip() == ""):
        return True
    return str(a).strip() == str(b).strip()


def find_row(rows, code):
    ci = hdr_idx(rows, "料品编码")
    for r in rows[1:]:
        if str(r[ci - 1] or "").strip() == code:
            return r
    return None


def num(v):
    return float(v) if isinstance(v, (int, float)) else None


if os.path.isdir(TMP):
    shutil.rmtree(TMP, ignore_errors=True)
os.makedirs(TMP, exist_ok=True)

# 让程序用包内那份字典，避免受本机字典位置影响
m9._CATEGORY_DICT_USED_PATH = os.path.join(HERE, "品类映射-成本口径.xlsx")

# ---------------------------------------------------------------- A
print()
print("=" * 84)
print("A. 精确性：USD 行恰好 ×1.13，非 USD 行一格不动")
CASES = [
    #  编码              类型   名称     用量  币种     单价         价税合计
    ("1ACPM02-00003", "标准", "IC", 20, "USD", 17.65244, 353.0488),
    ("1ACGE02-00028", "标准", "IC", 7, "CNY", 9.52938, 66.70566),
    ("1ACME01-00012", "标准", "IC", 2, "usd", 0.21101, 0.42202),
    ("1ACDE04-00010", "标准", "二极管", 1, " USD ", 1.97394, 1.97394),
    ("1ACCR02-00004", "标准", "IC", 1, "US$", 1.42577, 1.42577),
    ("1ACSP01-00007", "标准", "IC", 2, "$", 8.01149, 16.02298),
    ("1ACDG01-00010", "标准", "IC", 1, "美元", 5.97467, 5.97467),
    ("1ACPM03-00042", "标准", "IC", 1, "CNY", 1.2184, 1.2184),
    ("1ACPM05-00001", "标准", "IC", 1, "", 0.93252, 0.93252),
    ("1ACMC01-20008", "标准", "IC", 1, None, 31.16335, 31.16335),
]
g8, g7 = run(CASES, tag="A", both=True)
pc, ac, cc = hdr_idx(g8, "含税单价"), hdr_idx(g8, "价税合计"), hdr_idx(g8, "币种")
for code, typ, name, qty, cur, price, amount in CASES:
    r8 = find_row(g8, code)
    r7 = find_row(g7, code)
    usd = str(cur or "").strip().upper() in m9.USD_CURRENCY_ALIASES
    exp_p = m9.round_like_price(price * FACTOR, price, m9.decimals_of(price) + 2) if usd else price
    exp_a = m9.round_like_price(exp_p * qty, exp_p) if usd else amount
    got_p, got_a = num(r8[pc - 1]), num(r8[ac - 1])
    ok = (got_p is not None and abs(got_p - exp_p) < 1e-9
          and got_a is not None and abs(got_a - exp_a) < 1e-9)
    if usd:
        ok = ok and abs(got_p - price * FACTOR) < 1e-9
    check(ok, f"{code}  币种={cur!r:>7}  单价 {price} -> {got_p}（期望 {exp_p}）"
              f"  金额 {amount} -> {got_a}（期望 {exp_a}）")
    # 与 v1.1.7 对照：非 USD 行必须一模一样
    if not usd:
        check(num(r7[pc - 1]) == got_p and num(r7[ac - 1]) == got_a,
              f"    {code} 非 USD：与 v1.1.7 同值")
    else:
        check(num(r7[pc - 1]) is not None and abs(num(r7[pc - 1]) - price) < 1e-9,
              f"    {code} USD：v1.1.7 仍是原值 {num(r7[pc - 1])}")
check(str(find_row(g8, "1ACPM02-00003")[cc - 1]).strip() == "USD",
      "输出的「币种」列仍写 USD（没有被改写成 CNY）")

# ---------------------------------------------------------------- B
print()
print("=" * 84)
print("B. 币种写法容错（只有 USD 一族会折算）")
aliases = ["USD", "usd", "UsD", " USD ", "US$", "$", "美元"]
gB, _ = run([(f"1ACPM0{i}-0000{i}", "标准", "IC", 1, a, 10, 10)
             for i, a in enumerate(aliases, 1)], tag="B")
for i, a in enumerate(aliases, 1):
    r = find_row(gB, f"1ACPM0{i}-0000{i}")
    check(num(r[pc - 1]) is not None and abs(num(r[pc - 1]) - 11.3) < 1e-9,
          f"币种 {a!r} -> 10 × 1.13 = {num(r[pc - 1])}")
others = ["CNY", "RMB", "", "人民币", "EUR"]
gB2, _ = run([(f"1ACGE0{i}-0000{i}", "标准", "IC", 1, o, 10, 10)
              for i, o in enumerate(others, 1)], tag="B2")
for i, o in enumerate(others, 1):
    r = find_row(gB2, f"1ACGE0{i}-0000{i}")
    check(num(r[pc - 1]) is not None and abs(num(r[pc - 1]) - 10.0) < 1e-9,
          f"币种 {o!r} -> 不折算，保持 {num(r[pc - 1])}")

# ---------------------------------------------------------------- C
print()
print("=" * 84)
print("C. ★ 折算时点在比价之前（勾「按最低价核算」）")
# 标准 CNY 1.20 / 替代 USD 1.10：折算前 1.10 < 1.20 选替代；折算后 1.243 > 1.20 应选标准
pair = [("1ACBM01-00001", "标准", "IC", 1, "CNY", 1.20, 1.20),
        ("1ACPM02-00003", "替代", "IC", 1, "USD", 1.10, 1.10)]
gC, gC7 = run(pair, keep_lowest=True, tag="C", both=True)
std, alt = find_row(gC, "1ACBM01-00001"), find_row(gC, "1ACPM02-00003")
std7, alt7 = find_row(gC7, "1ACBM01-00001"), find_row(gC7, "1ACPM02-00003")
check(num(std[pc - 1]) is not None and num(alt[pc - 1]) is None,
      f"v1.1.9：取标准行（标准单价 {num(std[pc - 1])} 保留、替代被清空 {num(alt[pc - 1])}）")
check(num(std7[pc - 1]) is None and num(alt7[pc - 1]) is not None,
      f"v1.1.7：取的是 USD 替代行（标准 {num(std7[pc - 1])} 被清空、替代 {num(alt7[pc - 1])} 保留）"
      f" —— 折算前美元数字偏小会假性胜出")
check(num(std[pc - 1]) == 1.2, f"取到的是人民币行，价格未被折算（{num(std[pc - 1])}）")

# 反向：USD 折算后仍然最低 -> 仍选 USD，且价格是折算后的值
pair2 = [("1ACBM01-00001", "标准", "IC", 1, "CNY", 2.00, 2.00),
         ("1ACPM02-00003", "替代", "IC", 1, "USD", 1.00, 1.00)]
gC2, _ = run(pair2, keep_lowest=True, tag="C2")
std2, alt2 = find_row(gC2, "1ACBM01-00001"), find_row(gC2, "1ACPM02-00003")
check(num(alt2[pc - 1]) is not None and abs(num(alt2[pc - 1]) - 1.13) < 1e-9
      and num(std2[pc - 1]) is None,
      f"v1.1.9：折算后 USD 仍最低（1.13 < 2.00）-> 取替代行，价格为折算后的 {num(alt2[pc - 1])}")
# USD 折算后反而更贵 -> 改选标准
pair3 = [("1ACBM01-00001", "标准", "IC", 1, "CNY", 1.13, 1.13),
         ("1ACPM02-00003", "替代", "IC", 1, "USD", 1.00, 1.00)]
gC3, gC37 = run(pair3, keep_lowest=True, tag="C3", both=True)
check(num(find_row(gC3, "1ACBM01-00001")[pc - 1]) is not None
      and num(find_row(gC37, "1ACBM01-00001")[pc - 1]) is None,
      "v1.1.9：USD 折算后 1.13 = CNY 1.13（价格相同取靠前）-> 取标准行；"
      "v1.1.7 取 USD 行")

# ---------------------------------------------------------------- D
print()
print("=" * 84)
print("D. 不勾「按最低价核算」时，选行结果与 v1.1.7 一致")
gD, gD7 = run(pair, tag="D", both=True)
stdD, altD = find_row(gD, "1ACBM01-00001"), find_row(gD, "1ACPM02-00003")
stdD7, altD7 = find_row(gD7, "1ACBM01-00001"), find_row(gD7, "1ACPM02-00003")
check(num(stdD[pc - 1]) == num(stdD7[pc - 1]) and num(altD[pc - 1]) == num(altD7[pc - 1]),
      f"两版都取标准行（标准 {num(stdD[pc - 1])}、替代 {num(altD[pc - 1])}）")

# ---------------------------------------------------------------- E
print()
print("=" * 84)
print("E. ★ 勾「保留所有含税单价」时，未被取用的 USD 替代料单价也要已折算")
gE, gE7 = run([("1ACBM01-00001", "标准", "IC", 1, "CNY", 1.20, 1.20),
               ("1ACPM02-00003", "替代", "IC", 1, "USD", 1.10, 1.10)],
              keep_all=True, keep_lowest=True, tag="E", both=True)
altE = find_row(gE, "1ACPM02-00003")
altE7 = find_row(gE7, "1ACPM02-00003")
check(num(altE[pc - 1]) is not None and abs(num(altE[pc - 1]) - 1.243) < 1e-9,
      f"v1.1.9 未被取用的 USD 替代料单价 = {num(altE[pc - 1])}（期望 1.243，"
      f"说明第 10.5 步的「还原原始单价」没把它冲掉）")
check(abs(num(altE7[pc - 1]) - 1.10) < 1e-9,
      f"v1.1.7 同一格 = {num(altE7[pc - 1])}（未折算）")

# ---------------------------------------------------------------- F
print()
print("=" * 84)
print("F. 数量缺失：金额走兜底，仍是 ×1.13")
gF, _ = run([("1ACDE04-00010", "标准", "二极管", None, "USD", 1.97394, 3.94788)], tag="F")
rF = find_row(gF, "1ACDE04-00010")
check(num(rF[pc - 1]) is not None and abs(num(rF[pc - 1]) - 2.2305522) < 1e-9,
      f"单价 = {num(rF[pc - 1])}（期望 2.2305522 = 1.97394×1.13）")
check(num(rF[ac - 1]) is not None and abs(num(rF[ac - 1]) - 3.94788 * FACTOR) < 1e-6,
      f"金额 = {num(rF[ac - 1])}（期望 {round(3.94788 * FACTOR, 6)}，数量缺失仍要折算）")

# ---------------------------------------------------------------- G
print()
print("=" * 84)
print("G. 表里没有「币种」列：整段跳过，与 v1.1.7 逐格一致")
gG, gG7 = run([("1ACBM01-00001", "标准", "IC", 2, "CNY", 17.65244, 35.30488)], tag="G",
              with_currency=False, both=True)
check(hdr_idx(gG, "币种") is None, "输出里没有「币种」列")
check(len(gG[0]) == len(gG7[0]) - 1 and "品类" not in [str(v or "").strip() for v in gG[0]],
      f"不勾总览 -> 比 v1.1.7 少末尾那列「品类」（{len(gG[0])} vs {len(gG7[0])} 列）")
n = min(len(gG[0]), len(gG7[0]))     # v1.1.7 会多写末尾一列「品类」，只比两边都有的前 12 列
same = (len(gG) == len(gG7)
        and all(cell_same(a, b) for ra, rb in zip(gG, gG7) for a, b in zip(ra[:n], rb[:n])))
check(same, "前 12 列与 v1.1.7 逐格一致（没有币种列就不折算）")

print()
print("=" * 84)
print(f"通过 {passed[0]} 项，失败 {len(fail)} 项")
for m in fail:
    print("   ❌", m)
print("结果:", "全部通过 ✅" if not fail else "存在失败 ❌")
sys.exit(0 if not fail else 1)
