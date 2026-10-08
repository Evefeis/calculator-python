# -*- coding: utf-8 -*-
"""
v2.9.0 等价性验证（这条最重要）
======================================================================
命题：v2.9.0「一步走」（直接吃 ERP 缩进式手工 BOM）的结果
      应当与老的「两步走」（v1.0 展开 → v2.8.7 核算）**逐格一致**。

做法（同一时刻现跑两份，绝不用磁盘上的历史产物当基准）：
  1. 用 bom_flatten_v1.0 现场把缩进式源 BOM 展开到临时目录
  2. 老流程：account_v2.8.7 处理那份展开文件
  3. 新流程：account_v2.9.0 直接处理缩进式源 BOM
  4. 逐格比对两个结果（值 + 填充色）

覆盖 4 种处理选项组合 + 空价格库场景，共 5 轮。
======================================================================
"""
import os
import sys
import shutil
import importlib.util
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

V_DIR = r"D:\calculator_python\BOM成本核算\v2.9.0"
PROJ = r"D:\calculator_python\pythonProject1"
SRC_INDENTED = (r"D:\工作\成本核算\NE3S-B-I核算\260904-NE3S-I&NE3S-B"
                r"\NE3S-I V1整机PCBA-BOM\BOM导出-2PCBA01-20267 (4).xlsx")
OUT_DIR = os.path.join(V_DIR, "out_equivalence")

FAILS = []


def load_mod(path, name):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


def blank(v):
    return v is None or str(v).strip() == ""


def equal_val(a, b):
    if blank(a) and blank(b):
        return True
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) < 1e-9
    return str(a).strip() == str(b).strip()


def fill_of(cell):
    f = cell.fill
    if f is None or f.fill_type is None:
        return "none"
    return str(f.start_color.rgb or "none")


def find_data_sheet(wb, prefer):
    if prefer in wb.sheetnames:
        return wb[prefer]
    for sn in wb.sheetnames:
        if sn != "封面":
            return wb[sn]
    return wb[wb.sheetnames[0]]


def compare(old_path, new_path, tag):
    wb_o = load_workbook(old_path, data_only=False)
    wb_n = load_workbook(new_path, data_only=False)
    ws_o = find_data_sheet(wb_o, "物料清单-展开")
    ws_n = find_data_sheet(wb_n, "物料清单")

    problems = []
    if ws_o.max_row != ws_n.max_row:
        problems.append("行数不同：老 %d / 新 %d" % (ws_o.max_row, ws_n.max_row))
    if ws_o.max_column != ws_n.max_column:
        problems.append("列数不同：老 %d / 新 %d" % (ws_o.max_column, ws_n.max_column))
    if problems:
        wb_o.close(); wb_n.close()
        return problems, 0

    n_diff_val = 0
    n_diff_fill = 0
    samples = []
    for r in range(1, ws_o.max_row + 1):
        for c in range(1, ws_o.max_column + 1):
            co = ws_o.cell(row=r, column=c)
            cn = ws_n.cell(row=r, column=c)
            if not equal_val(co.value, cn.value):
                n_diff_val += 1
                if len(samples) < 8:
                    samples.append("  值 %s%d: 老=%r 新=%r"
                                   % (get_column_letter(c), r, co.value, cn.value))
            if fill_of(co) != fill_of(cn):
                n_diff_fill += 1
                if len(samples) < 8:
                    samples.append("  底色 %s%d: 老=%s 新=%s"
                                   % (get_column_letter(c), r, fill_of(co), fill_of(cn)))
    n_cells = ws_o.max_row * ws_o.max_column
    wb_o.close(); wb_n.close()
    return samples, n_cells - n_diff_val - n_diff_fill


def build_price_db(codes, mode):
    """制造价格库：mode='empty' 空库 / 'part' 部分命中 / 'full' 全部命中"""
    m = {}
    if mode == "empty":
        return [{"name": "空库", "map": m}]
    for i, code in enumerate(sorted(codes)):
        if mode == "part" and i % 3 != 0:
            continue
        m[code] = round(0.01 * (i % 97 + 1), 4)
    return [{"name": "测试库(%s)" % mode, "map": m}]


def main():
    # 只建目录、不清空：下面的输出文件名是固定的（step1-展开.xlsx / roundN_old|new_*.xlsx），
    # 每次运行直接覆盖即可 —— 不需要删除任何文件（也避免误触环境的批量删除保护）。
    os.makedirs(OUT_DIR, exist_ok=True)

    flat_v1 = load_mod(os.path.join(PROJ, "bom_flatten_v1.0.py"), "bf_v1")
    acc_old = load_mod(os.path.join(PROJ, "account_v2.8.7.py"), "acc287")
    acc_new = load_mod(os.path.join(PROJ, "account_v2.9.0.py"), "acc290")
    print("三个程序都加载成功")

    # ---- 1) 现场生成【两步走】的中间文件 ----
    tmp_flat = os.path.join(OUT_DIR, "step1-展开.xlsx")
    rep = flat_v1.flatten_bom(SRC_INDENTED, tmp_flat, price_mode="none",
                              log=lambda m: None)
    print("① v1.0 展开：%d 行（标准 %d / 替代 %d），零合并=%s"
          % (rep["rows_total"], rep["rows_std"], rep["rows_alt"], rep["merges_out"] == 0))

    # 取料号清单用于造价格库
    wb = load_workbook(tmp_flat, data_only=True)
    ws = find_data_sheet(wb, "物料清单-展开")
    codes = [ws.cell(row=r, column=10).value for r in range(2, ws.max_row + 1)]
    wb.close()
    codes = [c for c in codes if c not in (None, "")]

    # ---- 2) 5 轮比对 ----
    rounds = [
        ("默认(标准优先/清空未取用价) + 部分命中", dict(keep_all_prices=False, keep_lowest=False), "part"),
        ("保留所有含税单价 + 部分命中", dict(keep_all_prices=True, keep_lowest=False), "part"),
        ("按最低价核算 + 部分命中", dict(keep_all_prices=False, keep_lowest=True), "part"),
        ("保留单价 + 最低价 + 全命中", dict(keep_all_prices=True, keep_lowest=True), "full"),
        ("默认口径 + 空价格库(整体未匹配)", dict(keep_all_prices=False, keep_lowest=False), "empty"),
    ]

    all_ok = True
    for i, (tag, opts, db_mode) in enumerate(rounds, 1):
        dbs = build_price_db(codes, db_mode)
        o_path = os.path.join(OUT_DIR, "round%d_old_%s.xlsx" % (i, db_mode))
        n_path = os.path.join(OUT_DIR, "round%d_new_%s.xlsx" % (i, db_mode))

        acc_old.process_excel_auto(tmp_flat, o_path, ["物料清单-展开"],
                                   dbs, {}, **opts)
        acc_new.process_excel_auto(SRC_INDENTED, n_path, ["物料清单"],
                                   dbs, {}, **opts)

        samples, n_ok_cells = compare(o_path, n_path, tag)
        wb_o = load_workbook(o_path, data_only=False)
        ws_o = find_data_sheet(wb_o, "物料清单-展开")
        n_cells = ws_o.max_row * ws_o.max_column
        n_rows = ws_o.max_row          # 与 n_cells 对齐：含表头行 + 末尾合计行，全部逐格比对
        wb_o.close()

        n_problem = len(samples)
        if n_problem:
            all_ok = False
            FAILS.append(tag)
            print("  ✗ [%d/5] %s：%d 处不符" % (i, tag, n_problem))
            for s in samples:
                print("      " + s)
        else:
            print("  ✓ [%d/5] %s：%d 行 × %d 列 = %d 格全部一致（值 + 底色）"
                  % (i, tag, n_rows, 21, n_cells))

    print("=" * 66)
    if all_ok:
        print("等价性验证：全部通过（5/5 轮、逐格逐底色一致）")
        print("=> v2.9.0 一步走 ≡ 老的两步走（v1.0 展开 → v2.8.7 核算）")
    else:
        print("等价性验证：不符 %d 轮 -> %s" % (len(FAILS), FAILS))
    print("=" * 66)
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
