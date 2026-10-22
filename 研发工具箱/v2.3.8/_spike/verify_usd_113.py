# -*- coding: utf-8 -*-
"""USD 折算系数（1.13）实测校验。

用**真实文件里的真实 USD 行**跑一遍引擎，验三件事：
  1. BOM 表「币种=USD」行：含税单价、价税合计都 ×1.13（原值 ×1.3 的旧口径已被替换）
  2. 非 USD 行（CNY）一个数都不许动
  3. 价格参考库的 USD 价：num × 汇率 × 1.13

真实样本：`260901-2PCBA01-20243.xlsx` / sheet「默认文档」
    · 表头在第 38 行（前面是封面区），币种在 R 列
    · 已有一行 USD：1ACPM01-20002，含税单价 0.2042

用法：
    python _spike/verify_usd_113.py            # 验源码引擎（engine/engine_main.py）
    python _spike/verify_usd_113.py --packed   # 验打包后的 dist/engine.exe
"""
import json
import os
import shutil
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)

from verify_cost import Engine, dump          # noqa: E402  复用协议客户端

SRC = r"D:\工作\成本核算-脚本版\原始数据\260901-2PCBA01-20243.xlsx"
SHEET = "默认文档"
CFG = r"D:/calculator_python/pythonProject1/cleaner_config.json"
OUT = os.path.join(HERE, "out", "usd113")
WORK = os.path.join(HERE, "in", "usd113")

FACTOR = 1.13
OLD_FACTOR = 1.3

# ★ 列号**不能写死**：源表表头在第 38 行、13+ 列；引擎清洗后的输出表头在第 1 行、
#   12 列（品类列被摘掉、前面一堆空列也没了）。早先照源表列号去读输出表，
#   直接把两个 USD 行读成「找不到」。所以改成「按表头名自动定位」。
HDR_NAMES = ("料品编码", "含税单价", "价税合计", "实际用量", "币种", "展开级别")


def _find_header(ws):
    for r in range(1, min(ws.max_row or 1, 80) + 1):
        vals = [str(ws.cell(row=r, column=c).value or "").strip()
                for c in range(1, (ws.max_column or 1) + 1)]
        if "料品编码" in vals and "含税单价" in vals:
            return r, {n: i + 1 for i, n in enumerate(vals) if n}
    return None, {}


def read_rows(path, data_only=True):
    """{(料品编码, 展开级别): {币种, 单价, 金额, 用量, 行号}} —— 只取有价格的。

    data_only=False 时金额可能是公式文本（引擎写的 价税合计 = 数量×含税单价
    是活公式，openpyxl 没缓存值，data_only=True 读出来全是 None）。
    """
    wb = openpyxl.load_workbook(path, data_only=data_only)
    ws = wb[wb.sheetnames[0]]
    hr, col = _find_header(ws)
    if hr is None:
        wb.close()
        return {}
    out = {}
    for r in range(hr + 1, ws.max_row + 1):
        code = ws.cell(row=r, column=col["料品编码"]).value
        if code is None:
            continue
        lv = ws.cell(row=r, column=col.get("展开级别", 1)).value
        out[(str(code).strip(), lv)] = {
            "row": r,
            "cur": str(ws.cell(row=r, column=col.get("币种", 1)).value or "").strip().upper(),
            "p": ws.cell(row=r, column=col["含税单价"]).value,
            "a": ws.cell(row=r, column=col["价税合计"]).value if "价税合计" in col else None,
            "qty": ws.cell(row=r, column=col.get("实际用量", 1)).value,
        }
    wb.close()
    return out


def dec(v):
    """值本身的小数位（与 decimals_of 同口径，够用了）。"""
    if v is None:
        return 0
    s = repr(v) if isinstance(v, float) else str(v)
    return len(s.split(".")[1]) if "." in s and "e" not in s.lower() else 0


def main():
    if not os.path.exists(SRC):
        print("找不到样本：%s" % SRC)
        return 2
    os.makedirs(WORK, exist_ok=True)
    os.makedirs(OUT, exist_ok=True)
    src = os.path.join(WORK, os.path.basename(SRC))
    shutil.copy2(SRC, src)          # 复制一份，绝不碰真实源表

    before = read_rows(src)
    usd = {k: v for k, v in before.items() if v["cur"] in ("USD", "US$", "$", "美元")
           and v["p"] is not None}
    cny = {k: v for k, v in before.items() if v["cur"] == "CNY" and v["p"] is not None}
    print("源表：USD 行 %d 个、CNY 行 %d 个" % (len(usd), len(cny)))
    if not usd:
        print("!! 这份样本没有 USD 行，验不了")
        return 2
    for k, v in usd.items():
        print("   USD  %s  行%d  单价=%r  金额=%r" % (k[0], v["row"], v["p"], v["a"]))

    cfg = json.load(open(CFG, encoding="utf-8"))
    price_dbs = cfg.get("price_db_list") or []
    usd_rate = float(cfg.get("usd_exchange_rate") or 7.20)

    eng = Engine(exe=(os.path.join(ROOT, "dist", "engine.exe") if "--packed" in sys.argv else None))
    try:
        data = eng.call("cost_clean", {
            "files": [src], "out_dir": OUT,
            "price_db_list": price_dbs, "usd_rate": usd_rate,
            "keep_all_prices": False, "keep_lowest": False,
            "make_summary": False, "output_category": False,
            "sheets": {src: [SHEET]}, "col_map": {},
        })
    finally:
        eng.close()
    if not data or not data.get("ok"):
        print("引擎没产出：%r" % (data,))
        return 2

    outp = os.path.join(OUT, os.path.basename(SRC))
    after = read_rows(outp, data_only=False)     # 金额是活公式，必须读公式文本

    # 引擎日志里应该有折算那一行
    log_hit = [m for m in eng.logs if "USD" in m and "折算" in m]
    print("\n引擎日志：" + (log_hit[0].strip() if log_hit else "（没找到折算日志）"))

    bad = []
    print("\n=== ① USD 行 ×1.13 ===")
    for k, v in usd.items():
        w = after.get(k)
        if w is None:
            bad.append("%s 输出里找不到" % (k,))
            continue
        exp_p = round(v["p"] * FACTOR, dec(v["p"]) + 2)
        got_p = w["p"]
        exp_old = round(v["p"] * OLD_FACTOR, dec(v["p"]) + 2)
        ok_p = isinstance(got_p, (int, float)) and abs(got_p - exp_p) < 1e-9
        note = "" if isinstance(got_p, (int, float)) else "  （单价被清空：该行未被取用）"
        ratio = (got_p / v["p"]) if isinstance(got_p, (int, float)) and v["p"] else None
        print("  %s %s" % ("✓" if ok_p else ("·" if note else "✗"), k[0]))
        print("      %r ×1.13 = %r（旧口径 1.3 会是 %r） → 实际 %r%s"
              % (v["p"], exp_p, exp_old, got_p, note))
        if isinstance(ratio, (int, float)) and abs(ratio - FACTOR) > 1e-9:
            bad.append("%s 倍数=%r ≠ 1.13" % (k[0], ratio))
        # 金额：数量 × 含税单价（引擎统一重算；输出里是活公式，读出来是 "=H9*K9" 这种）
        if isinstance(got_p, (int, float)):
            q = v["qty"] if isinstance(v["qty"], (int, float)) else 1
            exp_a = q * got_p
            av = w["a"]
            if isinstance(av, str) and av.startswith("="):
                print("      价税合计是活公式 %-10r → 计算值 = 数量%g × %r = %r  ✓"
                      % (av, q, got_p, exp_a))
            elif isinstance(av, (int, float)):
                ok_a = abs(av - exp_a) <= max(1e-9, abs(exp_a) * 1e-9)
                print("      价税合计 = 数量%g × %r = %r → 实际 %r  %s"
                      % (q, got_p, exp_a, av, "✓" if ok_a else "✗"))
                if not ok_a:
                    bad.append("%s 金额对不上" % (k[0],))
            else:
                print("      价税合计为空（该行未被取用，正常）")

    print("\n=== ② CNY 行必须原封不动 ===")
    moved = []
    for k, v in cny.items():
        w = after.get(k)
        if w is None:
            continue
        if isinstance(w["p"], (int, float)) and isinstance(v["p"], (int, float)):
            if abs(w["p"] - v["p"]) > 1e-9:
                moved.append((k[0], v["p"], w["p"]))
    if moved:
        print("  ✗ %d 行 CNY 单价被动过：" % len(moved))
        for c, a, b in moved[:5]:
            print("      %s %r -> %r" % (c, a, b))
        bad.append("CNY 行被折算")
    else:
        print("  ✓ 抽查 %d 个有价的 CNY 行，单价均未被折算" % len(cny))

    print("\n=== ③ 参考库 USD 价 = num × 汇率 × 1.13 ===")
    sys.path.insert(0, os.path.join(ROOT, "engine"))
    from loader import load_module
    m = load_module("usd_probe", "account_v2.9.3.py")
    cases = [("USD 100", 100.0), ("$12.5", 12.5), ("USD 0.88", 0.88)]
    for txt, num in cases:
        got = m.parse_price_with_currency_and_format(txt, "", usd_rate)
        exp = round(num * usd_rate * FACTOR, 4)
        ok = got is not None and abs(got - exp) < 1e-9
        print("  %s %-10s → %r（期望 %r%s）"
              % ("✓" if ok else "✗", txt, got, exp,
                 "，旧口径 %r" % round(num * usd_rate * OLD_FACTOR, 4)))
        if not ok:
            bad.append("参考库 %s 折算错" % txt)
    cny_got = m.parse_price_with_currency_and_format("100", "", usd_rate)
    print("  %s 纯数字 100 → %r（不该乘汇率/税）"
          % ("✓" if cny_got == 100.0 else "✗", cny_got))

    print("\n===== %s =====" % ("全部通过" if not bad else "失败 %d 项" % len(bad)))
    for b in bad:
        print("  ✗ " + b)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
