# -*- coding: utf-8 -*-
"""
v1.1.6 真实数据端到端核验（过程文件，只读原始数据）

拿 D:\\工作\\成本核算-脚本版\\原始数据 下的全部正式报表真跑一遍 wash，
逐份核对：
  1. 输出列 = 期望的 12 列（含「采购时间」「币种」，不含「生效日期」）
  2. PCBA 浅蓝标注的行，与「PCBA 本体 + 其全部下级」的推算结果完全一致
     （既不多标，也不少标）
  3. 「采购时间」「币种」的值与原始数据逐行一致
结果写到同目录 out_real_check\\

运行：D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe check_real_v1.1.6.py
"""
import os
import sys
import importlib.util

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = r"D:\calculator_python\pythonProject1\account_v1.1.6.py"
RAW_DIR = r"D:\工作\成本核算-脚本版\原始数据"
OUT_DIR = os.path.join(HERE, "out_real_check")

spec = importlib.util.spec_from_file_location("account_v116", SRC)
mod = importlib.util.module_from_spec(spec)
sys.modules["account_v116"] = mod
spec.loader.exec_module(mod)
clean_single_excel = mod.clean_single_excel
is_pcba_part = mod.is_pcba_part

EXPECT_HEADER = ["行号", "展开级别", "料品编码", "子项类型", "料品名称", "规格", "单位名称",
                 "实际用量", "采购时间", "币种", "含税单价", "价税合计"]
BLUE = "BDD7EE"


def norm_color(v):
    if not isinstance(v, str):
        return None
    s = v[-6:]
    if s in ("000000", "FFFFFF", "ffffff"):
        return None
    return s.upper()


def expect_pcba_rows(ws_src, idx_src):
    """按源码规则推算：PCBA 本体行 + 其全部下级行（都在删列后的行号坐标上）。"""
    code_col, name_col, lvl_col = idx_src["料品编码"], idx_src["料品名称"], idx_src["展开级别"]
    max_row = ws_src.max_row - 37          # 删掉 37 行页头后的数据行数
    level_map = {}
    for r in range(2, max_row + 1):
        v = ws_src.cell(row=r + 37, column=lvl_col).value
        digits = "".join(filter(str.isdigit, str(v))) if v is not None else ""
        level_map[r] = int(digits) if digits else 999

    rows = set()
    pcba_all = []                       # 所有 PCBA 行的行号（含顶层）            # noqa: E501
    for r in range(2, max_row + 1):
        code = ws_src.cell(row=r + 37, column=code_col).value
        name = ws_src.cell(row=r + 37, column=name_col).value
        if not is_pcba_part(code, name):
            continue
        pcba_all.append(r)
        if r == 2:                      # 顶层成品就是 PCBA -> 整表都是它的下级，不涂
            continue
        rows.add(r)
        p_lvl = level_map[r]
        for rr in range(r + 1, max_row + 1):
            if level_map[rr] > p_lvl:
                rows.add(rr)
            else:
                break
    return rows, pcba_all


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    files = [f for f in sorted(os.listdir(RAW_DIR))
             if f.endswith(".xlsx") and not f.startswith("~$")]
    all_ok = True
    stat = []
    total_blue = 0

    print("=" * 108)
    print("真实数据端到端核验：22 份正式报表（只读原始数据，结果写 out_real_check\\）")
    print("=" * 108)
    print("%-36s %6s %6s %7s %7s %6s %s"
          % ("文件", "数据行", "标蓝行", "列一致", "标注一致", "内容一致", "备注"))
    print("-" * 108)

    for fn in files:
        src = os.path.join(RAW_DIR, fn)
        try:
            wb_src = openpyxl.load_workbook(src, data_only=True)
        except Exception as e:
            print("%-36s  打不开: %s" % (fn, e))
            continue
        ws_src = wb_src.active
        hdr_src = [str(ws_src.cell(row=38, column=c).value or "").strip()
                   for c in range(1, ws_src.max_column + 1)]
        if "含税单价" not in hdr_src:
            print("%-36s  [非本模板，跳过]" % fn)
            continue
        idx_src = {h: i + 1 for i, h in enumerate(hdr_src)}

        out = os.path.join(OUT_DIR, "wash_" + fn)
        clean_single_excel(src, out, False, False)

        ws = openpyxl.load_workbook(out).active
        header = [str(ws.cell(row=1, column=c).value or "").strip()
                  for c in range(1, ws.max_column + 1)]
        idx = {h: i + 1 for i, h in enumerate(header)}
        code_col, name_col = idx["料品编码"], idx["料品名称"]

        # ---- 1. 列一致 ----
        col_ok = (header == EXPECT_HEADER)
        all_ok &= col_ok

        # ---- 2. 标注一致 ----
        want_rows, pcba_all = expect_pcba_rows(ws_src, idx_src)
        got_rows = {r for r in range(2, ws.max_row)      # 末行是合计行，不含
                    if norm_color(ws.cell(row=r, column=code_col).fill.start_color.rgb) == BLUE
                    and norm_color(ws.cell(row=r, column=name_col).fill.start_color.rgb) == BLUE}
        # 只涂一列 = 没涂全，也算不一致
        half = {r for r in range(2, ws.max_row)
                if (norm_color(ws.cell(row=r, column=code_col).fill.start_color.rgb) == BLUE)
                != (norm_color(ws.cell(row=r, column=name_col).fill.start_color.rgb) == BLUE)}
        mark_ok = (got_rows == want_rows) and not half
        all_ok &= mark_ok

        # ---- 3. 采购时间 / 币种 内容一致 ----
        content_ok = True
        t_src, c_src = idx_src["采购时间"], idx_src["币种"]
        t_out, c_out = idx["采购时间"], idx["币种"]
        n = ws.max_row - 1
        for r in range(2, n + 1):
            if (ws.cell(row=r, column=t_out).value != ws_src.cell(row=r + 37, column=t_src).value
                    or ws.cell(row=r, column=c_out).value != ws_src.cell(row=r + 37, column=c_src).value):
                content_ok = False
                break
        all_ok &= content_ok

        total_blue += len(got_rows)
        root_is_pcba = (2 in pcba_all)
        if root_is_pcba:
            nested = [r for r in pcba_all if r != 2]
            note = "顶层成品即PCBA -> 按规则不涂；本表共 %d 个PCBA%s" % (
                len(pcba_all), "，其中嵌套 %d 个已标" % len(nested) if nested else "")
        elif not pcba_all:
            note = "本表无 PCBA"
        else:
            note = "PCBA %d 个" % len(pcba_all)
        stat.append((fn, n, len(got_rows), col_ok, mark_ok, content_ok, note))
        print("%-36s %6d %6d %7s %7s %6s %s"
              % (fn, n, len(got_rows), "OK" if col_ok else "❌",
                 "OK" if mark_ok else "❌", "OK" if content_ok else "❌", note))

    print("-" * 108)
    bad = [s for s in stat if not (s[3] and s[4] and s[5])]
    if bad:
        print("不符的文件:")
        for s in bad:
            print("   ", s)
    print("核验文件数: %d | 标蓝总行数: %d | 输出列: %s"
          % (len(stat), total_blue, "、".join(EXPECT_HEADER)))
    print()
    print("=" * 108)
    print("总结果:", "全部通过 ✅" if all_ok else "存在不符 ❌")
    print("=" * 108)
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
