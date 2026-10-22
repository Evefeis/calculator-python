# -*- coding: utf-8 -*-
"""只读探针：v1.1.7 vs v1.1.8 逐格对照 —— USD 折算到底动了哪些行。

做法：对「原始数据」里每个文件，分别用 v1.1.7 与 v1.1.8 跑一遍 clean_single_excel
（输出写到本目录 _usd_delta/ 下），再逐格比对数据表：
  · 币种 ≠ USD 的行：**必须完全一致**（不一致就是改坏了）
  · 币种 = USD 的行：含税单价 / 价税合计 必须是 v1.1.7 值的 1.13 倍

不碰用户的任何文件。
"""
import importlib.util
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
RAW = r"D:\工作\成本核算-脚本版\原始数据"
OUT = os.path.join(HERE, "_tmp_usd_delta")
V117 = r"D:\calculator_python\pythonProject1\account_v1.1.7.py"
V118 = r"D:\calculator_python\pythonProject1\account_v1.1.8.py"

FACTOR = 1.13
# 列位置一律按表头名找（不同模板列数不同：25/26 列模板输出 13 列，
# 13 列模板自带「分类」列会输出 14 列，写死列号会串列）
sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def load_mod(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    m = importlib.util.module_from_spec(spec)
    sys.modules[name] = m
    spec.loader.exec_module(m)
    return m


m7 = load_mod("acct117", V117)
m8 = load_mod("acct118", V118)


def grid(path):
    wb = openpyxl.load_workbook(path)
    ws = wb[wb.sheetnames[0]]
    rows = [[ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
            for r in range(1, m8.sheet_real_last_row(ws) + 1)]
    wb.close()
    return rows


def norm(v):
    if v is None:
        return ""
    if isinstance(v, float):
        return round(v, 10)
    return str(v).strip()


def same(a, b):
    if isinstance(a, float) or isinstance(b, float):
        try:
            return abs(float(a) - float(b)) < 1e-9
        except (TypeError, ValueError):
            return norm(a) == norm(b)
    return norm(a) == norm(b)


def main():
    os.makedirs(OUT, exist_ok=True)
    files = [f for f in sorted(os.listdir(RAW))
             if f.lower().endswith(".xlsx") and not f.startswith("~$")]
    print(f"v1.1.7 ↔ v1.1.8 逐格对照：{len(files)} 个文件")
    print("=" * 100)

    n_ok = 0
    n_skip = 0
    n_usd_files = 0
    total_usd_rows = 0
    delta_amount = 0.0
    bad = []

    for f in files:
        src = os.path.join(RAW, f)
        a = os.path.join(OUT, "v117_" + f)
        b = os.path.join(OUT, "v118_" + f)
        try:
            m7.clean_single_excel(src, a, False, False)
            m8.clean_single_excel(src, b, False, False)
        except Exception as e:                                   # noqa: BLE001
            print(f"\n[跳过] {f}: {type(e).__name__}: {str(e)[:90]}")
            n_skip += 1
            continue

        ga = grid(a)
        gb = grid(b)
        if len(ga) != len(gb):
            bad.append((f, "行数不同", len(ga), len(gb)))
            print(f"\n❌ {f}: 行数不同 {len(ga)} vs {len(gb)}")
            continue

        hdr = [norm(v) for v in gb[0]]
        nc = min(len(ga[0]), len(gb[0]))     # v1.1.7 多写末尾一列「品类」，只比共有的前 N 列
        if "币种" not in hdr:
            print(f"\n{f}")
            print("    （输出里没有「币种」列 → 不折算，逐格比对）")
            diff = [(i + 1, [c + 1 for c in range(nc) if not same(ra[c], rb[c])])
                    for i, (ra, rb) in enumerate(zip(ga, gb))
                    if i > 0 and any(not same(ra[c], rb[c]) for c in range(nc))]
            if diff:
                bad.append((f, "无币种列却出现差异", diff[:3], None))
                print(f"    ❌ 有 {len(diff)} 行差异（本应完全一致）：{diff[:3]}")
            else:
                print(f"    ✅ 前 {nc} 列与 v1.1.7 逐格一致")
                n_ok += 1
            continue

        price_c = hdr.index("含税单价") + 1
        amount_c = hdr.index("价税合计") + 1
        cur_c = hdr.index("币种") + 1
        qty_c = next((hdr.index(h) + 1 for h in ("实际用量", "实际耗用", "用量", "数量", "标准用量")
                      if h in hdr), None)

        usd_rows, other_rows = [], []
        for i, (ra, rb) in enumerate(zip(ga, gb), 1):
            if i == 1:
                continue                   # 表头
            diff_cells = [c + 1 for c in range(nc) if not same(ra[c], rb[c])]
            if not diff_cells:
                continue
            cur = norm(rb[cur_c - 1]).upper()
            if cur == "USD":
                usd_rows.append((i, ra, rb, diff_cells))
            else:
                other_rows.append((i, ra, rb, diff_cells))

        print(f"\n{f}")
        print(f"    行数 {len(ga) - 1}；USD 行差异 {len(usd_rows)} 行；"
              f"非 USD 行差异 {len(other_rows)} 行")

        # --- 非 USD 行：一处都不该有差异 ---
        if other_rows:
            bad.append((f, "非USD行被改动", len(other_rows), None))
            for i, ra, rb, cs in other_rows[:5]:
                print(f"    ❌ 非USD行第{i}行 {norm(ra[2])}: "
                      f"'列{cs}' {[ra[c - 1] for c in cs]} -> {[rb[c - 1] for c in cs]}")

        # --- USD 行：必须是 1.13 倍 ---
        for i, ra, rb, cs in usd_rows:
            total_usd_rows += 1
            p_old, p_new = ra[price_c - 1], rb[price_c - 1]
            a_old, a_new = ra[amount_c - 1], rb[amount_c - 1]
            exp_p = (m8.round_like_price(p_old * FACTOR, p_old, m8.decimals_of(p_old) + 2)
                     if isinstance(p_old, (int, float)) else p_old)
            ok_p = same(p_new, exp_p)
            # 硬要求：单价必须**精确**等于原值 ×1.13（修约是无损的，见 account_v1.1.8.py 第 7.5 步）
            if isinstance(p_old, (int, float)) and isinstance(p_new, (int, float)):
                ok_p = ok_p and abs(p_new - p_old * FACTOR) < 1e-9
            # 金额：第 10.8 步按「折算后单价 × 数量」重算；数量取输出表里的实际值
            #（取替代料时它已被改写成同组标准料的数量），所以这里直接照着重算一遍。
            qty_out = (rb[qty_c - 1] if qty_c else None)
            if a_new is None or a_old is None:
                ok_a = same(a_new, a_old)
            elif isinstance(p_new, (int, float)) and isinstance(qty_out, (int, float)):
                exp_a = m8.round_like_price(p_new * qty_out, p_new)
                ok_a = same(a_new, exp_a) and abs(a_new - a_old * FACTOR) <= 1e-6
            else:
                ok_a = abs(a_new - a_old * FACTOR) <= 1e-6
            flag = "✅" if (ok_p and ok_a) else "❌"
            if not (ok_p and ok_a):
                bad.append((f, f"第{i}行倍数不对", (p_old, p_new), (a_old, a_new)))
            if isinstance(a_old, (int, float)) and isinstance(a_new, (int, float)):
                delta_amount += a_new - a_old
            print(f"    {flag} 第{i}行 {norm(ra[2]):<18} 单价 {p_old} -> {p_new}"
                  f"（×1.13 期望 {exp_p}）  金额 {a_old} -> {a_new}")
            extra = [c for c in cs if c not in (price_c, amount_c)]
            if extra:
                print(f"        ⚠ 该行还有别的列被改动：{extra}")

        if usd_rows:
            n_usd_files += 1
        n_ok += 1

    print()
    print("=" * 100)
    print(f"处理成功 {n_ok} 份 / 跳过 {n_skip} 份；含 USD 行差异的 {n_usd_files} 份；"
          f"USD 行差异合计 {total_usd_rows} 行")
    print(f"这些行的价税合计增量合计：{round(delta_amount, 6)} 元")
    if bad:
        print(f"\n❌ 有 {len(bad)} 处异常：")
        for item in bad:
            print("   ", item)
    else:
        print("✅ 非 USD 行零差异；USD 行全部为 1.13 倍")
    return 0 if not bad else 1


if __name__ == "__main__":
    sys.exit(main())
