# -*- coding: utf-8 -*-
"""
v1.1.5 验证脚本（过程文件）
验证「保留所有含税单价」勾选 / 不勾选两种模式下：
  - 含税单价列的保留与清空
  - 价税合计列是否仍按原规则取值
运行：D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe test_v1.1.5.py
"""
import os
import sys
import importlib.util

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = r"D:\calculator_python\pythonProject1\account_v1.1.5.py"

# 动态加载带点号的模块
spec = importlib.util.spec_from_file_location("account_v115", SRC)
mod = importlib.util.module_from_spec(spec)
sys.modules["account_v115"] = mod
spec.loader.exec_module(mod)
clean_single_excel = mod.clean_single_excel

# ---------------------------- 构造原始数据 ----------------------------
HEADER = ["展开级别", "料品编码", "料品名称", "子项类型", "实际用量", "标准用量",
          "含税单价", "价税合计", "未税单价", "币种"]

# 实际用量（所有行统一取 3，便于验证“价税合计 = 含税单价 × 数量”确实生效）
QTY = 3
# 这些料品的“实际用量”故意留空，用于验证数量缺失时不重算金额
NO_QTY_CODES = {"31000100"}
# 个别料品用别的数量（用于验证小数数量下单价的位数仍决定金额的位数）
QTY_OVERRIDE = {
    "31000120": 0.2,
    "31000130": 0.03,
    "31000160": 2,
}

# (展开级别, 料品编码, 名称, 子项类型, 含税单价, 价税合计)
DATA = [
    (1, "31000001", "模组A",        "标准", 10, 100),   # 行2  标准料,有价 -> 取用
    (2, "31000002", "替代件A1",     "替代", 12, 120),   # 行3  未取用替代料
    (3, "31000003", "A1的下级",     "",      5,  50),   # 行4  未取用替代料的下级(穿透)
    (1, "4AAAA",    "无效标准件B",  "标准",  8,  80),   # 行5  4开头无效料
    (2, "4BBBB",    "无效替代B1",   "替代",  9,  90),   # 行6  4开头无效料
    (1, "31000010", "标准件C",      "标准", 20, 200),   # 行7  标准料,有价 -> 取用
    (1, "4CACL001", "电芯X",        "标准", 30, 300),   # 行8  电芯物料
    (1, "12345678-01", "长前缀件",  "标准", 15, 150),   # 行9  '-'前8位 -> 无效料
    (1, "4111111",  "模组D",        "标准", 40, 400),   # 行10 4开头无效 + 下级是数字编码
    (2, "31000020", "D的数字下级",  "",      4,  40),   # 行11 数字下级 -> 不穿透
    (1, "4222222",  "模组E",        "标准", 50, 500),   # 行12 4开头无效 + 下级非数字编码
    (2, "ABC-01",   "E的字母下级",  "",      5,  50),   # 行13 非数字下级 -> 穿透清空
    (1, "31000040", "模组F",        "标准", None, None),  # 行14 标准料无价 -> 改取替代料
    (1, "31000060", "F的有效替代",  "替代", 60, 600),   # 行15 替代料被取用 -> 标黄
    (1, "31000050", "模组G",        "标准", None, None),  # 行16 整组无值 -> 标橙
    (1, "31000070", "G的替代",      "替代", None, None),  # 行17 整组无值
    (1, "31000090", "模组H",        "标准", None, 500),   # 行18 只有价税合计、单价为空 -> 无法套公式，金额保持原值
    (1, "31000100", "模组I",        "标准", 7,    700),   # 行19 实际用量为空 -> 无法套公式，金额保持原值
    # ---- 以下验证「价税合计的小数位与含税单价保持一致」 ----
    (1, "31000110", "模组J_4位价",  "标准", 1.2765,  3.8295),              # 行20 单价4位 -> 金额4位
    (1, "31000120", "模组K_3位价",  "标准", 26.169,  5.2338),              # 行21 单价3位 -> 5.2338 修约到3位 = 5.234
    (1, "31000130", "模组L_整数价", "标准", 45,      1.3499999999999999),  # 行22 单价无小数 -> 保留2位 45×0.03=1.35
    (1, "31000140", "模组M_3位价",  "标准", 0.146,   0.438),               # 行23 单价3位 -> 0.438
    (1, "31000150", "模组N_2位价",  "标准", 2.07,    6.209999999999999),   # 行24 原值是浮点噪声 -> 清理为 6.21
    (1, "31000160", "模组O_5位价",  "标准", 1.12345, 2.2469),              # 行25 单价5位 -> 金额5位
]

EXPECT = {
    #            不勾选(含税单价, 价税合计)      勾选(含税单价, 价税合计)
    #  保留下来的价税合计一律按公式重算：含税单价 × 数量(3)，不再沿用原始值
    2:  ((10, 30), (10, 30)),           # 取用行 10×3=30（原始价税合计 100 已被覆盖）
    3:  ((None, None), (12, None)),     # 未取用替代料
    4:  ((None, None), (5, None)),      # 未取用替代料的下级（穿透清空）
    5:  ((None, None), (None, None)),   # 整组不取值
    6:  ((None, None), (None, None)),   # 整组不取值
    7:  ((20, 60), (20, 60)),           # 取用行 20×3=60
    8:  ((None, None), (None, None)),   # 整组不取值
    9:  ((None, None), (None, None)),   # 整组不取值
    10: ((None, None), (None, None)),   # 整组不取值
    11: ((4, 12), (4, 12)),             # 不在任何组里的孤立行，同样按公式重算 4×3=12
    12: ((None, None), (None, None)),   # 整组不取值
    13: ((None, None), (5, None)),      # 被穿透清空 -> 没有金额可算；单价在勾选模式还原
    14: ((None, None), (None, None)),   # 标准料无价，价格改取替代料
    15: ((60, 180), (60, 180)),         # 取用的替代料 60×3=180
    16: ((None, None), (None, None)),   # 整组不取值
    17: ((None, None), (None, None)),   # 整组不取值
    18: ((None, 500), (None, 500)),     # 取用行但含税单价为空 -> 金额保持原值 500
    19: ((7, 700), (7, 700)),           # 取用行但实际用量为空 -> 金额保持原值 700
    # ---- 小数位规则：金额位数 = 含税单价位数 ----
    20: ((1.2765, 3.8295), (1.2765, 3.8295)),    # 4位价 1.2765×3 = 3.8295（不被截成 3.83）
    21: ((26.169, 5.234),  (26.169, 5.234)),     # 3位价 26.169×0.2 = 5.2338 -> 修约3位 5.234
    22: ((45, 1.35),       (45, 1.35)),          # 整数价 45×0.03 = 1.35（不足2位补2位）
    23: ((0.146, 0.438),   (0.146, 0.438)),      # 3位价 0.146×3 = 0.438
    24: ((2.07, 6.21),     (2.07, 6.21)),        # 2位价 2.07×3 = 6.21（原值 6.209999… 被清干净）
    25: ((1.12345, 2.2469), (1.12345, 2.2469)),  # 5位价 1.12345×2 = 2.2469
}

# 高亮预期：价税合计列 / 含税单价列  (黄 FFFF00 / 橙 FFA500)
FILL_EXPECT = {
    # row: (不勾选单价列, 不勾选合计列, 勾选单价列, 勾选合计列)
    14: ("FFFF00", "FFFF00", None, "FFFF00"),
    15: ("FFFF00", "FFFF00", None, "FFFF00"),
    16: ("FFA500", "FFA500", "FFA500", "FFA500"),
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
    for i, (lvl, code, name, typ, price, amount) in enumerate(DATA):
        r = 39 + i
        row_qty = QTY_OVERRIDE.get(code, QTY)
        ws.cell(row=r, column=1).value = lvl
        ws.cell(row=r, column=2).value = code
        ws.cell(row=r, column=3).value = name
        ws.cell(row=r, column=4).value = typ
        ws.cell(row=r, column=5).value = None if code in NO_QTY_CODES else row_qty
        ws.cell(row=r, column=6).value = row_qty
        ws.cell(row=r, column=7).value = price
        ws.cell(row=r, column=8).value = amount
        ws.cell(row=r, column=9).value = round(price / 1.13, 4) if price is not None else None
        ws.cell(row=r, column=10).value = "CNY"
    wb.save(path)


def norm_color(v):
    """把 openpyxl 的 rgb 归一化成 6 位色值；无填充返回 None"""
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
    code_col = header.index("料品编码") + 1
    price_col = header.index("含税单价") + 1
    amount_col = header.index("价税合计") + 1
    type_col = header.index("子项类型") + 1

    out = {}
    fills = {}
    for r in range(2, ws.max_row + 1):
        typ = str(ws.cell(row=r, column=type_col).value or "").strip()
        if typ == "合计":
            continue
        code = ws.cell(row=r, column=code_col).value
        if code is None:
            continue
        p = ws.cell(row=r, column=price_col).value
        a = ws.cell(row=r, column=amount_col).value
        out[r] = (None if p in (None, "") else p,
                  None if a in (None, "") else a)
        fp = norm_color(ws.cell(row=r, column=price_col).fill.start_color.rgb)
        fa = norm_color(ws.cell(row=r, column=amount_col).fill.start_color.rgb)
        fills[r] = (fp, fa)
    return header, out, fills


def main():
    src = os.path.join(HERE, "v1.1.5_测试原始数据.xlsx")
    out_off = os.path.join(HERE, "v1.1.5_测试结果_不勾选.xlsx")
    out_on = os.path.join(HERE, "v1.1.5_测试结果_勾选保留含税单价.xlsx")

    build_source(src)
    clean_single_excel(src, out_off, keep_all_prices=False)
    clean_single_excel(src, out_on, keep_all_prices=True)

    _, res_off, fill_off = read_result(out_off)
    _, res_on, fill_on = read_result(out_on)

    wb = openpyxl.load_workbook(src)
    ws = wb.active
    # 源文件数据行 39.. 删除前 37 行后对应输出文件第 2 行起
    names = {2 + i: d[2] for i, d in enumerate(DATA)}
    codes = {2 + i: d[1] for i, d in enumerate(DATA)}

    print("表头（删列后）:", read_result(out_off)[0])
    print()
    head = f"{'行':>3} {'编码':<14}{'名称':<14}{'不勾选(单价/合计)':<22}{'勾选(单价/合计)':<22}{'结论'}"
    print(head)
    print("-" * len(head))
    ok = True
    for r in sorted(EXPECT):
        exp_off, exp_on = EXPECT[r]
        got_off = res_off.get(r)
        got_on = res_on.get(r)
        flag = "OK" if (got_off == exp_off and got_on == exp_on) else "!! 不符"
        if flag != "OK":
            ok = False
        print(f"{r:>3} {str(codes[r]):<14}{names[r]:<14}"
              f"{str(got_off):<22}{str(got_on):<22}{flag}")
        if flag != "OK":
            print(f"      预期 -> 不勾选 {exp_off} / 勾选 {exp_on}")

    print()
    print("高亮（不勾选 含税单价/价税合计）:", {r: fill_off[r] for r in sorted(fill_off)})
    print("高亮（勾选   含税单价/价税合计）:", {r: fill_on[r] for r in sorted(fill_on)})

    print()
    for r, (e_off_p, e_off_a, e_on_p, e_on_a) in sorted(FILL_EXPECT.items()):
        got = (fill_off[r][0], fill_off[r][1], fill_on[r][0], fill_on[r][1])
        exp = (e_off_p, e_off_a, e_on_p, e_on_a)
        if got != exp:
            ok = False
            print(f"高亮 行{r} 不符: 实际 {got} / 预期 {exp}")
    print("高亮比对:", "通过 ✅" if ok else "存在不符 ❌")

    print()
    print("=== 全部预期比对:", "通过 ✅" if ok else "存在不符 ❌", "===")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
