# -*- coding: utf-8 -*-
"""
v1.1.5 增补验证脚本（过程文件）
验证本次两个改动：

  A. 新增「按最低价核算」：同一组的标准料与替代料放在一起比价，取含税单价最低的一行作为取用行
  B. 修正：取到替代料的价格时，该替代料的「实际用量」必须与同组标准料一致（不一致则改写为标准料数量）

三种组合都跑：
  1) 默认（两个都不勾）—— 必须与 v1.1.x 原行为完全一致（标准优先）
  2) 勾选「按最低价核算」
  3) 勾选「按最低价核算」+「保留所有含税单价」
每行断言 (实际用量, 含税单价, 价税合计) 三元组 + 高亮色。

运行：D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe test_lowest_v1.1.5.py
"""
import os
import sys
import importlib.util

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = r"D:\calculator_python\pythonProject1\account_v1.1.5.py"

spec = importlib.util.spec_from_file_location("account_v115", SRC)
mod = importlib.util.module_from_spec(spec)
sys.modules["account_v115"] = mod
spec.loader.exec_module(mod)
clean_single_excel = mod.clean_single_excel

# ---------------------------- 构造原始数据 ----------------------------
HEADER = ["展开级别", "料品编码", "料品名称", "子项类型", "实际用量", "标准用量",
          "含税单价", "价税合计", "未税单价", "币种"]

# (展开级别, 料品编码, 名称, 子项类型, 实际用量, 含税单价, 价税合计)
DATA = [
    # ---- 组A：标准10 / 替代8  ->  最低价模式应取替代8，替代数量12要改成标准的10 ----
    (1, "31000001", "模组A",        "标准", 10, 10,   100),    # 行2
    (2, "31000002", "A替代件1",     "替代", 12, 8,    96),     # 行3  最低价 -> 取它
    # ---- 组B：标准20 / 替代25  ->  取标准20 ----------------
    (1, "31000010", "模组B",        "标准", 5,  20,   100),    # 行4
    (2, "31000011", "B替代件1",     "替代", 5,  25,   125),    # 行5
    # ---- 组C：标准无价 / 替代30 / 替代15  ->  取替代15，数量9要改成标准的7 ----
    (1, "31000020", "模组C",        "标准", 7,  None, None),   # 行6
    (2, "31000021", "C替代件1",     "替代", 9,  30,   270),    # 行7  价高，落选
    (2, "31000022", "C替代件2",     "替代", 9,  15,   135),    # 行8  最低价 -> 取它
    # ---- 组D：标准5 / 替代8  ->  取标准5 -------------------
    (1, "31000030", "模组D",        "标准", 4,  5,    20),     # 行9
    (2, "31000031", "D替代件1",     "替代", 6,  8,    48),     # 行10
    # ---- 组E：标准22 / 替代22 同价  ->  取靠前的标准 ----------
    (1, "31000040", "模组E",        "标准", 3,  22,   66),     # 行11
    (2, "31000041", "E替代件1",     "替代", 8,  22,   176),    # 行12
    # ---- 组F：标准40 / 替代是电芯10  ->  电芯被清空后应退回标准40 ----------
    (1, "31000050", "模组F",        "标准", 2,  40,   80),     # 行13
    (2, "4CACL001", "电芯F1",       "替代", 2,  10,   20),     # 行14 电芯物料 -> 被清空
    # ---- 组G：标准9 / 替代只有价税合计（单价空） -> 取标准9 ----------------
    (1, "31000060", "模组G",        "标准", 6,  9,    54),     # 行15
    (2, "31000061", "G替代件1",     "替代", 6,  None, 70),     # 行16 有取值但无正数单价 -> 不选它
    # ---- 组H：整组无值  ->  标橙 ----------------
    (1, "31000070", "模组H",        "标准", 11, None, None),   # 行17
    (2, "31000071", "H替代件1",     "替代", 11, None, None),   # 行18
    # ---- 组I：标准100 / 替代是4开头无效料号2 -> 无效料被清空后应退回标准100 ----------
    (1, "31000080", "模组I",        "标准", 10, 100,  1000),   # 行19
    (2, "4ZZZZ",    "I无效替代",    "替代", 10, 2,    20),     # 行20 4开头 -> 被清空
    # ---- 组J：单价带小数，验证「金额小数位 = 含税单价小数位」+ 数量对齐 ----
    (1, "31000090", "模组J",        "标准", 7,  26.169,  183.183),  # 行21 单价3位
    (2, "31000091", "J替代件1",     "替代", 9,  12.3456, 111.1104), # 行22 单价4位，最低价 -> 取它
]

# 期望：(实际用量, 含税单价, 价税合计)；None 表示空
EXPECT_STD = {   # 1) 默认：两个都不勾（必须等于 v1.1.x 原行为）
    2:  (10, 10,   100),
    3:  (12, None, None),      # 未取用替代：数量保持原样 12（不触发对齐）
    4:  (5,  20,   100),
    5:  (5,  None, None),
    6:  (7,  None, None),
    7:  (7,  30,   210),       # 取替代：数量 9 -> 对齐为标准料的 7；金额按公式 30×7=210
    8:  (9,  None, None),
    9:  (4,  5,    20),
    10: (6,  None, None),
    11: (3,  22,   66),
    12: (8,  None, None),
    13: (2,  40,   80),
    14: (2,  None, None),
    15: (6,  9,    54),
    16: (6,  None, None),
    17: (11, None, None),
    18: (11, None, None),
    19: (10, 100,  1000),
    20: (10, None, None),
    21: (7,  26.169, 183.183),  # 取标准：26.169×7 = 183.183（3位价 -> 3位金额）
    22: (9,  None,   None),     # 未取用替代，数量保持 9
}

EXPECT_LOW = {   # 2) 勾选「按最低价核算」
    2:  (10, None, None),      # 8 < 10，标准落选
    3:  (10, 8,    80),        # 取替代：数量 12 -> 10；金额按公式 8×10=80
    4:  (5,  20,   100),
    5:  (5,  None, None),
    6:  (7,  None, None),
    7:  (9,  None, None),      # 未取用，数量保持 9
    8:  (7,  15,   105),       # 取替代：数量 9 -> 7；金额按公式 15×7=105
    9:  (4,  5,    20),
    10: (6,  None, None),
    11: (3,  22,   66),        # 同价取靠前的标准
    12: (8,  None, None),
    13: (2,  40,   80),        # 电芯替代被清空，退回标准
    14: (2,  None, None),
    15: (6,  9,    54),        # 替代单价为空，不参与比价
    16: (6,  None, None),
    17: (11, None, None),
    18: (11, None, None),
    19: (10, 100,  1000),      # 无效替代被清空，退回标准
    20: (10, None, None),
    21: (7,  None, None),      # 被替代件压价，标准落选
    22: (7,  12.3456, 86.4192),  # 取替代：数量 9 -> 7；金额 12.3456×7 保留 4 位 = 86.4192
}

EXPECT_COMBO = {  # 3) 勾选「按最低价核算」+「保留所有含税单价」
    2:  (10, 10,   None),      # 单价保留、合计只留取用行
    3:  (10, 8,    80),       # 数量对齐 10、单价 8 -> 金额 8×10=80
    4:  (5,  20,   100),
    5:  (5,  25,   None),
    6:  (7,  None, None),
    7:  (9,  30,   None),
    8:  (7,  15,   105),      # 数量对齐 7、单价 15 -> 金额 15×7=105
    9:  (4,  5,    20),
    10: (6,  8,    None),
    11: (3,  22,   66),
    12: (8,  22,   None),
    13: (2,  40,   80),
    14: (2,  10,   None),      # 电芯行单价还原（该组不属整组无值），合计仍为空
    15: (6,  9,    54),
    16: (6,  None, None),
    17: (11, None, None),      # 整组无值 -> 不保留
    18: (11, None, None),
    19: (10, 100,  1000),
    20: (10, 2,    None),      # 4 开头无效料号单价还原，合计为空
    21: (7,  26.169, None),    # 单价保留、合计只留取用行
    22: (7,  12.3456, 86.4192),  # 数量对齐 7、4位单价 -> 金额同样 4 位
}

# 期望高亮：(含税单价列, 价税合计列)
FILL_STD = {
    6: ("FFFF00", "FFFF00"),   # 组C 取替代 -> 标准行标黄
    7: ("FFFF00", "FFFF00"),   # 取用的替代行标黄
    17: ("FFA500", "FFA500"),  # 整组无值 -> 标橙
}
FILL_LOW = {
    2: ("FFFF00", "FFFF00"),   # 组A 取替代 -> 标准行标黄
    3: ("FFFF00", "FFFF00"),
    6: ("FFFF00", "FFFF00"),
    8: ("FFFF00", "FFFF00"),
    17: ("FFA500", "FFA500"),
    21: ("FFFF00", "FFFF00"),  # 组J 取替代 -> 标准行标黄
    22: ("FFFF00", "FFFF00"),
}
FILL_COMBO = {
    2: (None, "FFFF00"),       # 保留单价模式下不再给单价列涂黄
    3: (None, "FFFF00"),
    6: (None, "FFFF00"),
    8: (None, "FFFF00"),
    17: ("FFA500", "FFA500"),  # 标橙不受该选项影响
    21: (None, "FFFF00"),
    22: (None, "FFFF00"),
}


def build_source(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BOM"
    for r in range(1, 38):
        ws.cell(row=r, column=1).value = f"页头信息 {r}"
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=3)
    for c, name in enumerate(HEADER, 1):
        ws.cell(row=38, column=c).value = name
    for i, (lvl, code, name, typ, qty, price, amount) in enumerate(DATA):
        r = 39 + i
        ws.cell(row=r, column=1).value = lvl
        ws.cell(row=r, column=2).value = code
        ws.cell(row=r, column=3).value = name
        ws.cell(row=r, column=4).value = typ
        ws.cell(row=r, column=5).value = qty
        ws.cell(row=r, column=6).value = qty
        ws.cell(row=r, column=7).value = price
        ws.cell(row=r, column=8).value = amount
        ws.cell(row=r, column=9).value = round(price / 1.13, 4) if price is not None else None
        ws.cell(row=r, column=10).value = "CNY"
    wb.save(path)


def norm_color(v):
    if not isinstance(v, str):
        return None
    s = v[-6:]
    if s in ("000000", "FFFFFF", "ffffff"):
        return None
    return s.upper()


def read_result(path):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    header = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
    idx = lambda k: header.index(k) + 1
    code_col, type_col, qty_col = idx("料品编码"), idx("子项类型"), idx("实际用量")
    price_col, amount_col = idx("含税单价"), idx("价税合计")

    out, fills = {}, {}
    for r in range(2, ws.max_row + 1):
        typ = str(ws.cell(row=r, column=type_col).value or "").strip()
        if typ == "合计" or ws.cell(row=r, column=code_col).value is None:
            continue
        q = ws.cell(row=r, column=qty_col).value
        p = ws.cell(row=r, column=price_col).value
        a = ws.cell(row=r, column=amount_col).value
        out[r] = (None if q in (None, "") else q,
                  None if p in (None, "") else p,
                  None if a in (None, "") else a)
        fills[r] = (norm_color(ws.cell(row=r, column=price_col).fill.start_color.rgb),
                    norm_color(ws.cell(row=r, column=amount_col).fill.start_color.rgb))
    return header, out, fills


def compare(title, got, exp, fills_got, fills_exp):
    print()
    print(f"=== {title} ===")
    ok = True
    name_of = {2 + i: d[2] for i, d in enumerate(DATA)}
    print(f"{'行':>3} {'名称':<12}{'实际用量':>9}{'含税单价':>10}{'价税合计':>10}   期望(量/价/合计)      结论")
    print("-" * 92)
    for r in sorted(exp):
        g, e = got.get(r), exp[r]
        flag = "OK" if g == e else "!! 不符"
        if g != e:
            ok = False
        print(f"{r:>3} {name_of[r]:<12}{str(g[0]):>9}{str(g[1]):>10}{str(g[2]):>10}   {str(e):<20}{flag}")
    if not ok:
        print("  ↑ 逐行找带 !! 的行")

    bad_fill = []
    for r in sorted(fills_exp):
        if fills_got.get(r) != fills_exp[r]:
            bad_fill.append((r, fills_got.get(r), fills_exp[r]))
    for r, g, e in bad_fill:
        print(f"  高亮不符 行{r}: 实际 {g} / 预期 {e}")
    if bad_fill:
        ok = False
    print(f"高亮比对: {'通过 ✅' if not bad_fill else '存在不符 ❌'}  共校验 {len(fills_exp)} 行")

    print(f"结论: {'通过 ✅' if ok else '存在不符 ❌'}")
    return ok


def main():
    src = os.path.join(HERE, "v1.1.5_最低价_测试原始数据.xlsx")
    outs = {
        "默认（不勾选）": (os.path.join(HERE, "v1.1.5_最低价_结果_默认.xlsx"), False, False, EXPECT_STD, FILL_STD),
        "按最低价核算": (os.path.join(HERE, "v1.1.5_最低价_结果_最低价.xlsx"), False, True, EXPECT_LOW, FILL_LOW),
        "最低价+保留所有含税单价": (os.path.join(HERE, "v1.1.5_最低价_结果_最低价+保留单价.xlsx"), True, True,
                                   EXPECT_COMBO, FILL_COMBO),
    }

    build_source(src)
    print("原始数据:", src, f"（{len(DATA)} 行）")

    all_ok = True
    header = None
    for title, (path, keep_all, keep_low, exp, fill_exp) in outs.items():
        clean_single_excel(src, path, keep_all_prices=keep_all, keep_lowest=keep_low)
        header, got, fills = read_result(path)
        all_ok &= compare(f"{title}   [keep_all_prices={keep_all}, keep_lowest={keep_low}]",
                          got, exp, fills, fill_exp)

    print()
    print("表头（删列后）:", header)
    print()
    print("=== 全部比对:", "通过 ✅" if all_ok else "存在不符 ❌", "===")
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
