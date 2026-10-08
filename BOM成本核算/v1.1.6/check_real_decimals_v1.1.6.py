# -*- coding: utf-8 -*-
r"""
真实数据端到端校验：把真实的 BOM 跑一遍新版 clean_single_excel，
核对「保留下来的价税合计」的小数位是否与含税单价一致，并统计金额变化量。

输入：D:\工作\成本核算-脚本版\原始数据\*.xlsx（只读，不改动）
输出：本目录下 out_real_check\*.xlsx（过程产物）

运行：D:\calculator_python\pythonProject1\.venv\Scripts\python.exe check_real_decimals_v1.1.6.py
"""
import os
import sys
import importlib.util
from collections import Counter
from decimal import Decimal

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = r"D:\calculator_python\pythonProject1\account_v1.1.6.py"
REAL_DIR = r"D:\工作\成本核算-脚本版\原始数据"
OUT_DIR = os.path.join(HERE, "out_real_check")

spec = importlib.util.spec_from_file_location("account_v116", SRC)
mod = importlib.util.module_from_spec(spec)
sys.modules["account_v116"] = mod
spec.loader.exec_module(mod)


def dec_of(v):
    """数值有几位小数（浮点按最短表示）"""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, int):
        return 0
    if isinstance(v, float):
        s = repr(v)
        if "e" in s or "E" in s:
            return -Decimal(s).as_tuple().exponent
        return len(s.split(".")[1]) if "." in s else 0
    return None


def pick_source():
    """挑一个真实文件：数据行最多的那个。

    注意要跳过 Excel 打开文件时生成的 ~$ 临时锁文件 —— 它不是合法 xlsx，
    直接 load 会抛 PermissionError（原 v1.1.5 版本漏了这个判断）。
    """
    best, best_n = None, -1
    for fn in sorted(os.listdir(REAL_DIR)):
        if not fn.endswith(".xlsx") or fn.startswith("~$") or fn.startswith("USB_RJ45"):
            continue
        p = os.path.join(REAL_DIR, fn)
        try:
            wb = openpyxl.load_workbook(p, data_only=True)
        except Exception:
            continue                    # 被占用 / 损坏的文件直接跳过
        ws = wb.active
        hdr = [str(ws.cell(row=38, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
        if "含税单价" not in hdr or "价税合计" not in hdr:
            continue
        if ws.max_row > best_n:
            best, best_n = p, ws.max_row
    return best


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    src = pick_source()
    print("真实输入:", src)
    out = os.path.join(OUT_DIR, "real_" + os.path.basename(src))

    # 原文件里各行的价税合计，用于对比变化量
    wb_in = openpyxl.load_workbook(src, data_only=True)
    ws_in = wb_in.active
    hdr_in = [str(ws_in.cell(row=38, column=c).value or "").strip() for c in range(1, ws_in.max_column + 1)]
    a_in = hdr_in.index("价税合计") + 1
    orig_amounts = {r - 37: ws_in.cell(row=r, column=a_in).value for r in range(39, ws_in.max_row + 1)}

    mod.clean_single_excel(src, out, keep_all_prices=False, keep_lowest=False)

    wb = openpyxl.load_workbook(out)
    ws = wb.active
    hdr = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
    pi = hdr.index("含税单价") + 1
    ai = hdr.index("价税合计") + 1
    qi = hdr.index("实际用量") + 1

    stat = Counter()
    bad = []
    for r in range(2, ws.max_row):     # ws.max_row 是尾行 SUM 合计，不参与
        p = ws.cell(row=r, column=pi).value
        a = ws.cell(row=r, column=ai).value
        if a is None or str(a).strip() == "":
            stat["金额为空"] += 1
            continue
        dp, da = dec_of(p), dec_of(a)
        if dp is None or da is None:
            stat["无法判定（单价非数值）"] += 1
            if len(bad) < 5:
                bad.append((r, p, ws.cell(row=r, column=qi).value, a, da, dp))
            continue
        # 允许的精度上限 = max(单价位数, 2)；金额的实际小数位不得超过它
        # （比它少是正常的：55.50 以浮点存为 55.5，末尾零存不住）
        if da <= max(dp, 2):
            stat["精度不超过单价位数"] += 1
        else:
            stat["精度超出单价位数"] += 1
            if len(bad) < 5:
                bad.append((r, p, ws.cell(row=r, column=qi).value, a, da, dp))
        if da > 6:
            stat["金额仍有浮点噪声(>6位)"] += 1
        o = orig_amounts.get(r)
        if isinstance(o, (int, float)):
            if abs(float(a) - float(o)) <= 1e-6:
                stat["与原值相同(含清理噪声)"] += 1
            else:
                stat["与原值有实质差异"] += 1

    print("输出文件:", out)
    print()
    print("=== 校验结果 ===")
    for k in ["精度不超过单价位数", "精度超出单价位数", "金额为空", "无法判定（单价非数值）",
              "金额仍有浮点噪声(>6位)", "与原值相同(含清理噪声)", "与原值有实质差异"]:
        print("   %-24s %d" % (k, stat[k]))
    if bad:
        print()
        print("   异常样例 (行, 单价, 数量, 金额, 金额位, 单价位):")
        for b in bad:
            print("     ", b)
    print()
    total_cells = stat["精度不超过单价位数"] + stat["精度超出单价位数"] + stat["金额为空"] + stat["无法判定（单价非数值）"]
    ok = stat["精度超出单价位数"] == 0 and stat["金额仍有浮点噪声(>6位)"] == 0 and total_cells == (ws.max_row - 2)
    print("=== 结论:", "金额精度全部不超过含税单价位数、且无浮点噪声 ✅" if ok else "存在不一致 ❌", "===")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
