# -*- coding: utf-8 -*-
"""spike 输入准备：把真实数据整理成 ERP 导出格式。

原版 `everyweek_RD_PO.py` 读表用 `pd.read_excel(..., skiprows=1)`，对应 ERP 导出
的版式：**第 1 行标题 + 第 2 行列名 + 第 3 行起数据**。仓库里的样例表把列名放在
了第 1 行（是被裁过的中间态），直接喂进去会整体错位一行，导致 clean_table 里
所有按列名判断的分支全部落空 —— 表面上照样出文件、自检也过，实则清洗没生效。
所以这里把版式补齐，数据内容一个单元格都不动。

产出两份，覆盖两类路径：
    A `spike_A_区域总表.xlsx`  —— 5 个 sheet（上海/仪征/仪征委外/合肥/合肥委外），
       验证「按 sheet 名匹配 + 多表合并导出」。
    B `spike_B_上海原始表.xlsx` —— 未清洗的 ERP 原始表（列名齐全），
       sheet 名挂成「上海」，验证 clean_table 的状态过滤 / 需求部门过滤 /
       删列 / 列位移等分支**真正执行**。

⚠️ to_excel 必须带 header=False，否则 pandas 会把列名再写一行，
   于是表里出现「列名 / 标题 / 列名」三层，skiprows=1 取到的将是标题行。
"""

import os
import sys

import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(HERE, "in")

SRC_A = r"D:/calculator_python/研发工具箱/v2.3.7/out_rd_test/合并总表_研发订单.xlsx"
SRC_B = r"D:/calculator_python/研发工具箱/v2.3.7/out_rd_test/市亚鹰研发订单10.12.xlsx"

TITLE = "研发订单导出"


def _wrap(df: pd.DataFrame, title: str) -> pd.DataFrame:
    """在列名行之上补一行标题，得到 ERP 导出版式。"""
    cols = [str(c) for c in df.columns]
    body = pd.DataFrame(df.values, columns=cols)
    row_title = pd.DataFrame([[title] + [""] * (len(cols) - 1)], columns=cols)
    row_header = pd.DataFrame([cols], columns=cols)
    return pd.concat([row_title, row_header, body], ignore_index=True)


def build_a():
    out = os.path.join(OUT_DIR, "spike_A_区域总表.xlsx")
    xl = pd.ExcelFile(SRC_A)
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        for s in xl.sheet_names:
            df = pd.read_excel(SRC_A, sheet_name=s)
            wrapped = _wrap(df, TITLE)
            wrapped.to_excel(w, sheet_name=s, index=False, header=False)
            print(f"  A · {s:<10} 数据 {len(df):>3} 行 → 写 {len(wrapped):>3} 行")
    return out


def build_b():
    out = os.path.join(OUT_DIR, "spike_B_上海原始表.xlsx")
    df = pd.read_excel(SRC_B)
    cols = [str(c) for c in df.columns]
    print(f"  B · 原始表列名（{len(cols)} 个）：{cols}")
    for need in ("采购订单行.状态", "需求部门", "料品名称", "采购业务员.名称",
                 "业务日期", "要求交货日期"):
        print(f"      {'有' if need in cols else '★ 缺'} {need}")
    wrapped = _wrap(df, TITLE)
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        wrapped.to_excel(w, sheet_name="上海", index=False, header=False)
    print(f"  B · sheet「上海」数据 {len(df)} 行 → 写 {len(wrapped)} 行")
    return out


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    print("[A] 区域总表")
    a = build_a()
    print("[B] 上海原始表")
    b = build_b()
    print("\n生成：\n  " + a + "\n  " + b)
    return 0


if __name__ == "__main__":
    sys.exit(main())
