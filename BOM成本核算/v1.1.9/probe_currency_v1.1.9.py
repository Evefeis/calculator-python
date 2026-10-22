# -*- coding: utf-8 -*-
"""
只读探针：统计「原始数据」目录里各份报表的「币种」列取值分布，
估算「USD 行含税单价 ×1.3」这个改动会动到多少行、金额变化多大。

不修改任何原始文件，不依赖主程序（表头行位置自己扫）。
"""
import os
import sys
from collections import Counter, OrderedDict

import openpyxl

RAW_DIR = r"D:\工作\成本核算-脚本版\原始数据"

CURRENCY_HEADERS = ["币种", "货币", "币别", "结算币种"]
LEVEL_HEADERS = ["展开级别", "层级", "级别"]
TYPE_HEADERS = ["子项类型", "类型"]
PRICE_HEADERS = ["含税单价"]
AMOUNT_HEADERS = ["价税合计", "金额"]
CODE_HEADERS = ["料品编码", "子项编码", "物料编码", "料号"]
NAME_HEADERS = ["料品名称", "子项名称", "物料名称", "品名"]


def norm(v):
    return str(v if v is not None else "").strip()


def find_header_row(ws):
    """扫前 120 行，找同一行同时含「子项类型 + 含税单价 + 价税合计」的行。"""
    limit = min(120, ws.max_row or 0)
    for r in range(1, limit + 1):
        vals = [norm(ws.cell(row=r, column=c).value)
                for c in range(1, min(ws.max_column or 0, 60) + 1)]
        joined = "|".join(vals)
        if any(h in joined for h in TYPE_HEADERS) and "含税单价" in joined and "价税合计" in joined:
            return r, vals
    return None, None


def col_of(header, names):
    for n in names:
        if n in header:
            return header.index(n) + 1
    return None


def real_last_row(ws):
    """从底部往上找第一行有值的行（跳过只有格式的空行）。"""
    for r in range(ws.max_row or 0, 0, -1):
        for c in range(1, min(ws.max_column or 0, 60) + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None and str(v).strip() != "":
                return r
    return 0


def scan_file(path):
    out = []
    wb = openpyxl.load_workbook(path, data_only=True)
    for sn in wb.sheetnames:
        ws = wb[sn]
        hr, header = find_header_row(ws)
        if hr is None:
            continue
        last = real_last_row(ws)
        if last <= hr:
            continue
        cur_c = col_of(header, CURRENCY_HEADERS)
        p_c = col_of(header, PRICE_HEADERS)
        a_c = col_of(header, AMOUNT_HEADERS)
        c_c = col_of(header, CODE_HEADERS)
        n_c = col_of(header, NAME_HEADERS)
        t_c = col_of(header, TYPE_HEADERS)
        out.append(dict(sheet=sn, ws=ws, header_row=hr, last_row=last,
                        n_rows=last - hr,
                        cur_col=cur_c, cur_name=header[cur_c - 1] if cur_c else None,
                        price_col=p_c, amount_col=a_c,
                        code_col=c_c, name_col=n_c, type_col=t_c))
    return out


def to_num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("¥", "").replace("￥", "")
    try:
        return float(s)
    except ValueError:
        return None


def main():
    files = [f for f in sorted(os.listdir(RAW_DIR))
             if f.lower().endswith((".xlsx", ".xlsm")) and not f.startswith("~$")]
    print(f"扫描目录：{RAW_DIR}")
    print(f"共 {len(files)} 个文件\n")

    cur_counter = Counter()
    usd_rows = []          # (file, sheet, row, code, name, type, price, amount)
    no_cur_col = []        # 没有币种列的文件
    summary = []           # (file, sheet, 行数, 币种取值)
    n_sheets = 0

    for f in files:
        path = os.path.join(RAW_DIR, f)
        try:
            sheets = scan_file(path)
        except Exception as e:                                  # noqa: BLE001
            print(f"[跳过] {f}: {type(e).__name__}: {e}")
            continue
        for info in sheets:
            n_sheets += 1
            ws = info["ws"]
            if info["cur_col"] is None:
                no_cur_col.append(f"{f} :: {info['sheet']}")
                summary.append((f, info["sheet"], info["n_rows"], "【无币种列】"))
                continue
            vals = Counter()
            c = info["cur_col"]
            for r in range(info["header_row"] + 1, info["last_row"] + 1):
                v = norm(ws.cell(row=r, column=c).value)
                if v:
                    vals[v] += 1
                    cur_counter[v] += 1
                    if v.upper().replace(" ", "") in ("USD", "US$", "$", "美元", "USD(美元)"):
                        usd_rows.append((
                            f, info["sheet"], r,
                            norm(ws.cell(row=r, column=info["code_col"]).value) if info["code_col"] else "",
                            norm(ws.cell(row=r, column=info["name_col"]).value) if info["name_col"] else "",
                            norm(ws.cell(row=r, column=info["type_col"]).value) if info["type_col"] else "",
                            to_num(ws.cell(row=r, column=info["price_col"]).value) if info["price_col"] else None,
                            to_num(ws.cell(row=r, column=info["amount_col"]).value) if info["amount_col"] else None,
                        ))
            summary.append((f, info["sheet"], info["n_rows"],
                            " ".join(f"{k}={v}" for k, v in vals.most_common())))

    print("=" * 100)
    print("一、各数据表的「币种」列分布")
    print("=" * 100)
    for f, sn, n, desc in summary:
        print(f"{f} :: {sn}  行数={n}")
        print(f"      币种: {desc or '（全空）'}")

    print()
    print("=" * 100)
    print("二、币种取值总分布（仅非空单元格）")
    print("=" * 100)
    if cur_counter:
        for k, v in cur_counter.most_common():
            print(f"  {k!r}: {v} 行")
    else:
        print("  （没有任何非空币种值）")

    print()
    print("=" * 100)
    print(f"三、USD 行明细（共 {len(usd_rows)} 行）")
    print("=" * 100)
    total_price = 0.0
    total_amt = 0.0
    real_amt = 0.0
    for f, sn, r, code, name, typ, price, amt in usd_rows:
        d_price = round(price * 1.3, 6) if price is not None else None
        d_amt = round(amt * 1.3, 6) if amt is not None else None
        total_price += price or 0
        total_amt += amt or 0
        real_amt += amt or 0
        print(f"  {f} :: {sn} 第{r}行  {code}  {name}  [{typ}]  "
              f"含税单价 {price} -> {d_price}   价税合计 {amt} -> {d_amt}")
    if usd_rows:
        print(f"\n  USD 行含税单价合计 {round(total_price, 6)}，价税合计合计 {round(real_amt, 6)}，"
              f"折算后价税合计增加 {round(real_amt * 0.3, 6)}")

    print()
    print("=" * 100)
    print(f"四、没有「币种」列的数据表（共 {len(no_cur_col)} 张）")
    print("=" * 100)
    for s in no_cur_col:
        print(f"  {s}")

    print(f"\n合计：{len(files)} 个文件 / {n_sheets} 张数据表")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    main()
