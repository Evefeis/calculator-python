# -*- coding: utf-8 -*-
"""定位「引擎产物 vs 历史成品」的差异到底出在谁身上。

三方对照（同一份源表、同一套参考库/选项）：
    E = 引擎产物      （Tauri 线：engine → handlers_cost → 业务源码）
    P = 源码直调产物  （直接用 工具源码/account_v2.9.3.py 的 process_excel_auto）
    R = 历史成品      （D:\\工作\\成本核算-脚本版\\核算后数据\\<同名文件>）

判读：
    E == P   → 引擎忠实复现了业务源码（这才是 Tauri 线的核心主张）
    P != R   → 历史成品不是这份源码跑出来的，**基准本身过期**，不能拿来当标准
    E != P   → 引擎侧有问题，必须修

顺便把三者的第 1 行表头打出来 —— 列布局差异一眼可见。

用法：
    python diag_cost_baseline.py
    python diag_cost_baseline.py --file 260826-1ACPM04-20008.xlsx
"""

import argparse
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
ENGINE_DIR = os.path.join(ROOT, "engine")
sys.path.insert(0, HERE)
sys.path.insert(0, ENGINE_DIR)

import openpyxl

CFG = r"D:/calculator_python/pythonProject1/cleaner_config.json"
SRC_DIR = r"D:\工作\成本核算-脚本版\原始数据"
REF_DIR = r"D:\工作\成本核算-脚本版\核算后数据"
OUT = os.path.join(HERE, "out", "diag")

SYS_BOM = "260901-2PCBA01-20243.xlsx"


def header_of(path, sheet=None, row=1):
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        sn = sheet or wb.sheetnames[0]
        ws = wb[sn]
        vals = [ws.cell(row=row, column=c).value for c in range(1, (ws.max_column or 0) + 1)]
        return sn, ["" if v is None else str(v).strip() for v in vals]
    finally:
        wb.close()


def rowcount(path):
    wb = openpyxl.load_workbook(path, read_only=False)
    try:
        ws = wb[wb.sheetnames[0]]
        n = 0
        for r in range(1, (ws.max_row or 0) + 1):
            if any(ws.cell(row=r, column=c).value is not None
                   for c in range(1, (ws.max_column or 0) + 1)):
                n = r
        return ws.max_row, n
    finally:
        wb.close()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--file", default=SYS_BOM)
    args = ap.parse_args()

    import verify_cost as VC
    if not VC.selfcheck():
        return 2

    cfg = json.load(open(CFG, encoding="utf-8"))
    price_dbs = cfg.get("price_db_list") or []
    usd = float(cfg.get("usd_exchange_rate") or 7.20)
    src = os.path.join(SRC_DIR, args.file)
    ref = os.path.join(REF_DIR, args.file)
    os.makedirs(OUT, exist_ok=True)

    # 源表里「真表头」在第 38 行（系统 BOM），顺手打出来
    sn, hdr_src_r1 = header_of(src, row=1)
    _, hdr_src_r38 = header_of(src, row=38)
    print(f"源表 {args.file} / sheet {sn}")
    print(f"  第 1 行：{hdr_src_r1[:14]}")
    print(f"  第38 行：{hdr_src_r38[:14]}")
    print(f"  行数(raw_max_row, 有效最后行)：{rowcount(src)}")

    # ---- E 引擎产物 ----
    from verify_cost import Engine
    eng = Engine()
    try:
        sheets = [sn]
        out_e = os.path.join(OUT, "E")
        os.makedirs(out_e, exist_ok=True)
        eng.call("cost_clean", {
            "files": [src], "out_dir": out_e, "price_db_list": price_dbs,
            "usd_rate": usd, "sheets": {src: sheets}, "col_map": {},
            "keep_all_prices": bool(cfg.get("keep_all_prices")),
            "keep_lowest": bool(cfg.get("keep_lowest_price")),
            "make_summary": bool(cfg.get("make_summary")),
        })
    finally:
        eng.close()
    p_e = os.path.join(out_e, args.file)

    # ---- P 源码直调 ----
    from loader import load_module
    m = load_module("wb_cost_diag", "account_v2.9.3.py")
    multi = m.load_multi_price_dicts(price_dbs, usd_rate=usd) if price_dbs else []
    out_p = os.path.join(OUT, "P")
    os.makedirs(out_p, exist_ok=True)
    p_p = os.path.join(out_p, args.file)
    m._LOG_CALLBACK["fn"] = None
    m.process_excel_auto(src, p_p, [sn], multi, {},
                         bool(cfg.get("keep_all_prices")),
                         bool(cfg.get("keep_lowest_price")),
                         bool(cfg.get("make_summary")))

    print(f"\n产物：E={p_e}\n      P={p_p}\n      R={ref}")

    for tag, path in (("E 引擎", p_e), ("P 源码直调", p_p), ("R 历史成品", ref)):
        if not os.path.exists(path):
            print(f"{tag}: 不存在")
            continue
        _, h1 = header_of(path)
        print(f"\n{tag} 表头(前14列)：{h1[:14]}")
        print(f"{tag} 行数(raw_max_row, 有效最后行)：{rowcount(path)}")

    print("\n===== 逐格比对 =====")
    de, dp, dr = VC.dump(p_e), VC.dump(p_p), VC.dump(ref)
    for tag, a, b in (("E vs P（引擎是否忠实复现源码）", de, dp),
                      ("P vs R（历史成品是否是这份源码跑的）", dp, dr),
                      ("E vs R", de, dr)):
        has_diff, diffs = VC.diff_sheets(a, b)
        print(f"\n[{tag}] {'一致 ✓' if not has_diff else '不一致 ✗'}")
        for d in diffs[:6]:
            print("   " + d)
    return 0


if __name__ == "__main__":
    sys.exit(main())
