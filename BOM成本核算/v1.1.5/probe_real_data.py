# -*- coding: utf-8 -*-
"""
只读探查脚本（不修改任何文件）：
统计真实原始数据里是否存在下面几种"异常形态"，以及它们的占比：
  A. 含税单价空/0，但价税合计有值        -> 决定"单价为空时金额要不要重算"
  B. 实际用量空，但有含税单价/价税合计   -> 决定"数量为空时金额要不要重算"
  C. 含税单价与价税合计都为空
  D. 单价 × 实际用量 与 价税合计 不一致  -> 验证"金额 = 单价 × 数量"这个口径和原表是否吻合

运行：D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe probe_real_data.py
"""
import os
import sys

import openpyxl

SRC_DIR = r"D:\工作\成本核算-脚本版\原始数据"
HEADER_ROW = 38          # 前 37 行是页头，第 38 行是表头


def num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("¥", "").replace("￥", "")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def has(v):
    n = num(v)
    if n is not None:
        return n != 0
    return str(v if v is not None else "").strip() != ""


def find_col(header, keys):
    for k in keys:
        if k in header:
            return header.index(k) + 1
    return None


def main():
    if not os.path.isdir(SRC_DIR):
        print("目录不存在:", SRC_DIR)
        return 1

    files = sorted(f for f in os.listdir(SRC_DIR) if f.lower().endswith(".xlsx"))
    print(f"原始数据目录: {SRC_DIR}")
    print(f"共 {len(files)} 个 xlsx，只读扫描（不修改文件）")
    print()

    tot = {"rows": 0, "A": 0, "B": 0, "C": 0, "D": 0, "Dchk": 0,
           "no_qty_col": 0, "no_price_col": 0}
    samples = {"A": [], "B": [], "D": []}

    for fn in files:
        p = os.path.join(SRC_DIR, fn)
        try:
            wb = openpyxl.load_workbook(p, data_only=True)
        except Exception as e:
            print(f"  打开失败 {fn}: {e}")
            continue
        ws = wb.active
        hdr = [str(ws.cell(row=HEADER_ROW, column=c).value or "").strip()
               for c in range(1, (ws.max_column or 1) + 1)]
        pc = find_col(hdr, ["含税单价"])
        ac = find_col(hdr, ["价税合计"])
        qc = find_col(hdr, ["实际用量", "实际耗用", "用量", "数量"])
        cc = find_col(hdr, ["料品编码"])

        if pc is None or ac is None:
            tot["no_price_col"] += 1
            print(f"  {fn}: 表头里没有 含税单价/价税合计 -> 跳过")
            continue
        if qc is None:
            tot["no_qty_col"] += 1

        stat = {"rows": 0, "A": 0, "B": 0, "C": 0, "D": 0, "Dchk": 0}
        for r in range(HEADER_ROW + 1, ws.max_row + 1):
            code = ws.cell(row=r, column=cc).value if cc else None
            if not has(code) and not has(ws.cell(row=r, column=2).value):
                continue                        # 空行
            stat["rows"] += 1
            pv = ws.cell(row=r, column=pc).value
            av = ws.cell(row=r, column=ac).value
            qv = ws.cell(row=r, column=qc).value if qc else None
            pn, an, qn = num(pv), num(av), num(qv)

            if not has(pv) and has(av):
                stat["A"] += 1
                if len(samples["A"]) < 6:
                    samples["A"].append((fn, r, code, pv, av, qv))
            if not has(qv) and (has(pv) or has(av)):
                stat["B"] += 1
                if len(samples["B"]) < 6:
                    samples["B"].append((fn, r, code, pv, av, qv))
            if not has(pv) and not has(av):
                stat["C"] += 1
            if pn and qn and an:
                stat["Dchk"] += 1
                if abs(pn * qn - an) > 0.01:
                    stat["D"] += 1
                    if len(samples["D"]) < 6:
                        samples["D"].append((fn, r, code, pv, qv, av, pn * qn))

        for k in tot:
            if k in stat:
                tot[k] += stat[k]
        wb.close()
        print(f"  {fn:<40} 行{stat['rows']:>5} | 单价空有金额 {stat['A']:>3} | "
              f"数量空 {stat['B']:>3} | 两列都空 {stat['C']:>4} | "
              f"可校验金额 {stat['Dchk']:>4} 其中对不上 {stat['D']:>3}")

    print()
    print("=" * 90)
    print("汇总（全部文件）")
    print("=" * 90)
    print(f"  数据行总数            : {tot['rows']}")
    print(f"  A 含税单价空、金额有值: {tot['A']}")
    print(f"  B 实际用量空          : {tot['B']}")
    print(f"  C 单价与金额都空      : {tot['C']}")
    print(f"  D 金额≠单价×实际用量  : {tot['D']} / 可校验 {tot['Dchk']}")
    print(f"  表头缺数量列的文件    : {tot['no_qty_col']}")
    print()
    for key, title in (("A", "A 样例：单价空但有价税合计"),
                       ("B", "B 样例：数量为空"),
                       ("D", "D 样例：金额与 单价×数量 对不上")):
        print(f"--- {title} ---")
        if not samples[key]:
            print("    （无）")
        for s in samples[key]:
            print("   ", s)
        print()
    return 0


if __name__ == "__main__":
    sys.exit(main())
