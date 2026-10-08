# -*- coding: utf-8 -*-
"""
v1.1.6 验证脚本（过程文件）
验证本次三项改动的正确性与回归：

  A. 列处理：保留「采购时间」（替代原来的生效日期）、保留「币种」；
             删掉「生效日期」「失效日期」等原有列，输出列集合与顺序完全确定。
  B. PCBA 颜色标注：PCBA 本体行 + 其全部下级行的「料品编码 / 料品名称」涂浅蓝；
             非 PCBA 行不涂（含"规格里出现 PCBA 字样"的陷阱用例）；
             价格列的黄 / 橙成本高亮不受影响。
  C. 回归：含税单价保留、按最低价核算、替代料数量对齐、价税合计公式重算照旧。
     三种选项组合下 PCBA 标注结果必须完全一致。

运行：D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe test_v1.1.6.py
"""
import os
import sys
import importlib.util

import openpyxl
from openpyxl.styles import PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = r"D:\calculator_python\pythonProject1\account_v1.1.6.py"

# 动态加载带点号的模块（account_v1.1.6 不能直接 import）
spec = importlib.util.spec_from_file_location("account_v116", SRC)
mod = importlib.util.module_from_spec(spec)
sys.modules["account_v116"] = mod
spec.loader.exec_module(mod)
clean_single_excel = mod.clean_single_excel
is_pcba_part = mod.is_pcba_part

# ---------------------------- 构造原始数据 ----------------------------
# 完整 25 列表头（与真实报表第 38 行一致）
HEADER = ["行号", "子项项次", "类型", "展开级别", "成品编码", "料品编码", "子项类型", "料品名称",
          "规格", "替代类型", "单位名称", "标准用量", "实际用量", "是否生效", "生效日期",
          "失效日期", "采购时间", "币种", "含税单价", "未税单价", "价税合计",
          "平均含税单价", "平均未税单价", "平均未税合计", "平均单价选取时间"]

# 期望的输出列（顺序也必须一致）
EXPECT_HEADER = ["行号", "展开级别", "料品编码", "子项类型", "料品名称", "规格", "单位名称",
                 "实际用量", "采购时间", "币种", "含税单价", "价税合计"]

QTY = 2                     # 各行默认实际用量
QTY_OVERRIDE = {"1PACA01-20074": 9}   # 该替代料数量故意与标准料不一致 -> 应被对齐为 2

# (展开级别, 料品编码, 名称, 子项类型, 含税单价, 价税合计, 规格)
DATA = [
    (0, "22M1DAFICAA-0001", "整机X",       "",     None,  None,  ""),                 # r2
    (1, "31000001", "模组A",        "标准", 10,    100,   ""),                       # r3  取用
    (2, "31000002", "A的替代",      "替代", 12,    120,   ""),                       # r4  未取用->清空
    (3, "31000003", "A替代的下级",  "",     5,     50,    ""),                       # r5  穿透清空
    (1, "2PCBA01-20153", "PCBA",    "标准", 8.18,  8.18,  "PCBA，FB-L-16"),         # r6  PCBA本体
    (2, "1PACA01-00045", "贴片电容", "标准", None,  None,  ""),                       # r7  PCBA下级+标黄
    (2, "1PACA01-20074", "贴片电容", "替代", 0.045, 0.405, ""),                       # r8  取用替代+标黄+数量对齐
    (2, "1PARE01-00391", "贴片电阻", "标准", 0.1,   0.2,   ""),                       # r9  PCBA下级
    (3, "1PARE01-00099", "电阻下级", "",     0.2,   0.4,   ""),                       # r10 PCBA下级的下级
    (1, "31000010", "模组C",        "标准", 20,    200,   ""),                       # r11
    (1, "31000050", "模组G",        "标准", None,  None,  ""),                       # r12 整组无值->标橙
    (1, "31000070", "G的替代",      "替代", None,  None,  ""),                       # r13
    (1, "31000999", "PCBA组装件",   "标准", 30,    300,   ""),                       # r14 仅名称含PCBA
    (2, "31000998", "组装件下级",   "",     1,     3,     ""),                       # r15
    (1, "31000888", "散热片",       "标准", 2,     6,     "PCBA专用散热片"),          # r16 规格含PCBA->不该标蓝
    (1, "4PCBA99",  "无效PCBA",     "标准", 5,     15,    ""),                       # r17 4开头无效+PCBA
]

# 期望：(实际用量, 含税单价, 价税合计)
EXPECT = {
    2:  (QTY, None, None),        # 不在任何组里，本来就没有价格
    3:  (QTY, 10, 20),            # 取用行 10×2
    4:  (QTY, None, None),        # 未取用替代料 -> 清空
    5:  (QTY, None, None),        # 穿透清空
    6:  (QTY, 8.18, 16.36),       # PCBA 本体 8.18×2
    7:  (QTY, None, None),        # 标准料无价，改取替代
    8:  (QTY, 0.045, 0.09),       # 取用替代：数量 9 -> 对齐为 2，金额 0.045×2
    9:  (QTY, 0.1, 0.2),          # 0.1×2
    10: (QTY, 0.2, 0.4),          # 不在组内，单价保留，金额按公式 0.2×2
    11: (QTY, 20, 40),            # 20×2
    12: (QTY, None, None),        # 整组无值
    13: (QTY, None, None),        # 整组无值
    14: (QTY, 30, 60),            # 30×2
    15: (QTY, 1, 2),              # 不在组内 -> 1×2
    16: (QTY, 2, 4),              # 2×2
    17: (QTY, None, None),        # 4 开头无效料号 -> 清空
}

# 期望标浅蓝的行（PCBA 本体 + 全部下级）
EXPECT_BLUE = {6, 7, 8, 9, 10, 14, 15, 17}
# 期望不标浅蓝的行（重点：r16 的规格里有 "PCBA" 字样，但不该被标）
EXPECT_NOT_BLUE = {2, 3, 4, 5, 11, 12, 13, 16}

# 期望的价格列高亮：(含税单价列, 价税合计列)，黄=取用替代料，橙=整组无值
YELLOW = "FFFF00"
ORANGE = "FFA500"
EXPECT_FILL = {
    7:  (YELLOW, YELLOW),    # 取用替代料 -> 标准行标黄
    8:  (YELLOW, YELLOW),    # 取用替代料 -> 替代行标黄
    12: (ORANGE, ORANGE),    # 整组无值 -> 标橙
}

# ---- 用例二：整份 BOM 的顶层成品就是一块 PCBA（真实数据里 14/22 份是这样）----
# 此时"PCBA + 全部下级"= 整张表，涂了没有区分度 -> 规则：不涂。
# 但表内更深的 PCBA（板子上的子模块）照旧正常标注。
DATA_ROOT = [
    (0, "2PCBA01-99001", "PCBA",    "标准", 8.18, 8.18, ""),   # r2 根节点PCBA -> 不涂
    (1, "1PACA01-00045", "贴片电容", "标准", 0.1,  0.2,  ""),   # r3 根的下级 -> 不涂
    (1, "31000099",      "模组Z",    "标准", 5,    10,   ""),   # r4 -> 不涂
    (2, "2PCBA01-99002", "PCBA",    "标准", 12,   24,   ""),   # r5 嵌套PCBA -> 涂
    (3, "1PARE01-00391", "贴片电阻", "标准", 0.2,  0.4,  ""),   # r6 嵌套PCBA下级 -> 涂
    (1, "31000098",      "模组Y",    "标准", 3,    6,    ""),   # r7 -> 不涂
]
EXPECT_BLUE_ROOT = {5, 6}
EXPECT_NOT_BLUE_ROOT = {2, 3, 4, 7}

TEST_INPUT = os.path.join(HERE, "v1.1.6_测试原始数据.xlsx")
TEST_INPUT_ROOT = os.path.join(HERE, "v1.1.6_测试原始数据_顶层就是PCBA.xlsx")
BLUE = "BDD7EE"


def build_input(path=TEST_INPUT, data=DATA):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BOM"

    # 前 37 行页头（脚本会把它们删掉），第 38 行才是真表头
    ws.cell(row=37, column=1).value = "页头占位"
    for c, name in enumerate(HEADER, 1):
        ws.cell(row=38, column=c).value = name

    for i, (lvl, code, name, typ, price, amount, spec) in enumerate(data):
        r = 39 + i
        ws.cell(row=r, column=1).value = i + 1                    # 行号
        ws.cell(row=r, column=4).value = float(lvl)               # 展开级别
        ws.cell(row=r, column=6).value = code                     # 料品编码
        ws.cell(row=r, column=7).value = typ                      # 子项类型
        ws.cell(row=r, column=8).value = name                     # 料品名称
        ws.cell(row=r, column=9).value = spec                     # 规格
        ws.cell(row=r, column=12).value = 1                       # 标准用量
        ws.cell(row=r, column=13).value = QTY_OVERRIDE.get(code, QTY)   # 实际用量
        ws.cell(row=r, column=14).value = "是"                     # 是否生效
        ws.cell(row=r, column=15).value = "2026-08-01"            # 生效日期（应被删除）
        ws.cell(row=r, column=16).value = "2099-12-31"            # 失效日期（应被删除）
        ws.cell(row=r, column=17).value = "2026-08-%02d" % ((i % 28) + 1)   # 采购时间（应保留）
        ws.cell(row=r, column=18).value = "USD" if code == "31000999" else "CNY"  # 币种（应保留）
        ws.cell(row=r, column=19).value = price                   # 含税单价
        ws.cell(row=r, column=20).value = (None if price is None else price / 1.13)  # 未税单价
        ws.cell(row=r, column=21).value = amount                  # 价税合计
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
    price_col, amount_col, name_col = idx("含税单价"), idx("价税合计"), idx("料品名称")
    purchase_col, currency_col = idx("采购时间"), idx("币种")

    out, fills, blue, extra = {}, {}, {}, {}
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
        blue[r] = (norm_color(ws.cell(row=r, column=code_col).fill.start_color.rgb),
                   norm_color(ws.cell(row=r, column=name_col).fill.start_color.rgb))
        extra[r] = (ws.cell(row=r, column=purchase_col).value,
                    ws.cell(row=r, column=currency_col).value)
    return header, out, fills, blue, extra


def main():
    build_input()
    name_of = {2 + i: d[2] for i, d in enumerate(DATA)}
    all_ok = True

    outs = {
        "默认（都不勾）":       (os.path.join(HERE, "v1.1.6_结果_默认.xlsx"), False, False),
        "保留所有含税单价":     (os.path.join(HERE, "v1.1.6_结果_保留单价.xlsx"), True, False),
        "按最低价核算":         (os.path.join(HERE, "v1.1.6_结果_最低价.xlsx"), False, True),
    }

    for title, (path, keep_all, keep_low) in outs.items():
        clean_single_excel(TEST_INPUT, path, keep_all, keep_low)

    # ------------------------------ A. 列处理 ------------------------------
    print("=" * 96)
    print("A. 列处理（采购时间保留 / 币种保留 / 生效日期删除）")
    print("=" * 96)
    header, _, _, _, _ = read_result(outs["默认（都不勾）"][0])
    ok_cols = header == EXPECT_HEADER
    all_ok &= ok_cols
    print("  实际输出列:", header)
    print("  期望输出列:", EXPECT_HEADER)
    print("  列集合与顺序一致:", "OK ✅" if ok_cols else "不符 ❌")
    for must_gone in ("生效日期", "失效日期", "未税单价", "标准用量", "平均单价选取时间"):
        gone = must_gone not in header
        all_ok &= gone
        print("  已删除 %-14s : %s" % (must_gone, "OK ✅" if gone else "仍在 ❌"))
    for must_keep in ("采购时间", "币种"):
        kept = must_keep in header
        all_ok &= kept
        print("  已保留 %-14s : %s" % (must_keep, "OK ✅" if kept else "丢失 ❌"))

    # ------------------------- B. PCBA 颜色标注 ---------------------------
    blue_sets = {}
    for title, (path, _, _) in outs.items():
        header, out, fills, blue, extra = read_result(path)
        got_blue = {r for r, v in blue.items() if v[0] == BLUE and v[1] == BLUE}
        blue_sets[title] = got_blue

    print()
    print("=" * 96)
    print("B. PCBA 及下属物料颜色标注（料品编码 / 料品名称 涂 %s）" % BLUE)
    print("=" * 96)
    first = outs["默认（都不勾）"][0]
    header, out, fills, blue, extra = read_result(first)
    print("%3s %-14s %-8s %-7s %s" % ("行", "名称", "在PCBA?", "结果", "说明"))
    print("-" * 96)
    bad_blue = []
    for r in sorted(set(EXPECT) | EXPECT_BLUE | EXPECT_NOT_BLUE):
        is_blue = r in blue_sets["默认（都不勾）"]
        want = r in EXPECT_BLUE
        if is_blue != want:
            bad_blue.append(r)
        note = ""
        if r == 16:
            note = '规格含"PCBA"但编码/名称不含 -> 不应标'
        elif r == 17:
            note = "4 开头无效料号：价格清空，但 PCBA 标注保留"
        elif r in (7, 8):
            note = "PCBA 下级 + 价格列标黄，两种标注可共存"
        print("%3d %-14s %-8s %-7s %s" % (r, name_of[r], "是" if want else "否",
                                          "标蓝" if is_blue else "不标", note))
    if bad_blue:
        all_ok = False
        print("  ↑ 标注不符的行:", [(r, name_of[r]) for r in bad_blue])
    print("蓝色标注比对: %s  应标 %d 行 / 不应标 %d 行"
          % ("通过 ✅" if not bad_blue else "存在不符 ❌", len(EXPECT_BLUE), len(EXPECT_NOT_BLUE)))

    print()
    print("三种选项组合下 PCBA 标注是否一致:")
    for t, s in blue_sets.items():
        same = (s == blue_sets["默认（都不勾）"])
        all_ok &= same
        print("  %-16s 标蓝行数 %-3d %s" % (t, len(s), "一致 ✅" if same else "不一致 ❌ " + str(sorted(s))))

    # --------------------- C. 价格 / 高亮 / 列内容回归 ---------------------
    print()
    print("=" * 96)
    print("C. 回归：价格取值、金额公式、黄/橙高亮、新增列的内容")
    print("=" * 96)
    print("%3s %-14s %-26s %-22s %s" % ("行", "名称", "实际(量/价/合计)", "期望(量/价/合计)", "结论"))
    print("-" * 96)
    bad_val = []
    for r in sorted(EXPECT):
        g, e = out.get(r), EXPECT[r]
        flag = "OK"
        if g != e:
            bad_val.append(r)
            flag = "!! 不符"
        print("%3d %-14s %-26s %-22s %s" % (r, name_of[r], str(g), str(e), flag))
    if bad_val:
        all_ok = False
    print("取值比对: %s  共校验 %d 行" % ("通过 ✅" if not bad_val else "存在不符 ❌", len(EXPECT)))

    bad_fill = [(r, fills.get(r), EXPECT_FILL[r]) for r in EXPECT_FILL if fills.get(r) != EXPECT_FILL[r]]
    if bad_fill:
        all_ok = False
        for b in bad_fill:
            print("  高亮不符 行%d: 实际 %s / 预期 %s" % b)
    print("黄/橙高亮比对: %s  共校验 %d 行"
          % ("通过 ✅" if not bad_fill else "存在不符 ❌", len(EXPECT_FILL)))

    # 采购时间 / 币种 的内容是否原样带到输出
    src_wb = openpyxl.load_workbook(TEST_INPUT, data_only=True)
    src_ws = src_wb.active
    src_time = {39 + i: src_ws.cell(row=39 + i, column=17).value for i in range(len(DATA))}
    src_cur = {39 + i: src_ws.cell(row=39 + i, column=18).value for i in range(len(DATA))}
    exp_extra = {2 + i: (src_time[39 + i], src_cur[39 + i]) for i in range(len(DATA))}
    bad_extra = [(r, extra.get(r), exp_extra[r]) for r in exp_extra if extra.get(r) != exp_extra[r]]
    if bad_extra:
        all_ok = False
        for b in bad_extra:
            print("  采购时间/币种不符 行%d: 实际 %s / 预期 %s" % b)
    print("采购时间+币种内容比对: %s  共校验 %d 行（%s …）"
          % ("通过 ✅" if not bad_extra else "存在不符 ❌", len(exp_extra),
             extra.get(2)))

    # --------------- D. 顶层成品就是 PCBA 时不涂色（根节点例外） ---------------
    print()
    print("=" * 96)
    print("D. 顶层成品就是 PCBA 时不涂色（真实数据里 14/22 份属于这种情况）")
    print("=" * 96)
    build_input(TEST_INPUT_ROOT, DATA_ROOT)
    root_out = os.path.join(HERE, "v1.1.6_结果_顶层就是PCBA.xlsx")
    clean_single_excel(TEST_INPUT_ROOT, root_out, False, False)
    _, _, _, blue_root, _ = read_result(root_out)
    got_root = {r for r, v in blue_root.items() if v[0] == BLUE and v[1] == BLUE}
    name_root = {2 + i: d[2] for i, d in enumerate(DATA_ROOT)}

    print("%3s %-14s %-9s %-8s %s" % ("行", "名称", "应标蓝?", "实际", "说明"))
    print("-" * 96)
    bad_root = []
    for r in sorted(EXPECT_BLUE_ROOT | EXPECT_NOT_BLUE_ROOT):
        want = r in EXPECT_BLUE_ROOT
        got = r in got_root
        if want != got:
            bad_root.append(r)
        note = {2: "顶层成品 PCBA：整表都是它的下级 -> 不涂",
                3: "根 PCBA 的下级 -> 随根一起不涂",
                5: "板子内部的子模块 PCBA -> 正常涂",
                6: "子模块 PCBA 的下级 -> 正常涂"}.get(r, "")
        print("%3d %-14s %-9s %-8s %s" % (r, name_root[r], "是" if want else "否",
                                          "标蓝" if got else "不标", note))
    if bad_root:
        all_ok = False
        print("  ↑ 标注不符的行:", [(r, name_root[r]) for r in bad_root])
    print("根节点例外比对: %s  标蓝 %d 行（应为 %d 行）"
          % ("通过 ✅" if not bad_root else "存在不符 ❌",
             len(got_root), len(EXPECT_BLUE_ROOT)))
    if got_root - EXPECT_BLUE_ROOT:
        print("  多涂的行:", sorted(got_root - EXPECT_BLUE_ROOT))

    print()
    print("=" * 96)
    print("总结果:", "全部通过 ✅" if all_ok else "存在不符 ❌")
    print("=" * 96)
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
