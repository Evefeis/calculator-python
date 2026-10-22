# -*- coding: utf-8 -*-
"""v1.1.9 验证：①总览 sheet 内容正确 ②业务逻辑与 v1.1.7 逐格一致 ③口径与用户参照表对上。

【v1.1.9 重做后的口径】分类改为「成本分析」口径 —— 单层品类，固定 11 行：
    PCBA / 包材 / 电气 / 电芯 / 辅材 / 结构 / 连接器 / 铜铝排 / 线束 / 消防 / 集成母排
总价 = 该品类所有行「价税合计」之和（标准行与替代行都计入）；
品类靠「品类映射-成本口径.xlsx」做最长前缀匹配；本期无成本的品类显示「/」。

分组：
  A. 端到端（原始数据）：勾总览 -> 固定品类次序 / 容量 / 总计自洽 / 空品类显示「/」
  B. 回归：不勾总览时，v1.1.9 与 v1.1.7 跑同一输入的结果逐格一致
  C. 口径对照：★ 与用户给的 260831 成本分析基准表逐格比对（11 品类 + 总计 + wh成本 + 容量）
  D. 容量规则：M7（连乘）/ M1D（只算标准路径）/ PCBA 单板（无电芯）
  E. 容错：品类映射表缺失时不崩、给出提示
"""
import os
import re
import sys
import shutil
import importlib.util

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from overview_eval import read_overview                       # noqa: E402
V119 = r"D:\calculator_python\pythonProject1\account_v1.1.9.py"
V117 = r"D:\calculator_python\pythonProject1\account_v1.1.7.py"
RAW = r"D:\工作\成本核算-脚本版\原始数据"
DONE = r"D:\工作\成本核算-脚本版\核算后数据"
REF831 = r"D:\软件\微信文件\xwechat_files\wxid_pclkqxjt42g322_33ee\msg\file\2026-08\260831-11FB20000ZA-20001.xlsx"
TMP = os.path.join(HERE, "out_summary_check")

# 用户基准表 sheet2「成本分析」的期望值（B 列 = 总价含税，C 列 = WH成本）
REF_SHEET = "成本分析"
REF_EXPECT = {
    "PCBA": 491.77748, "包材": 67.25, "电气": "/", "电芯": "/", "辅材": 191.2127,
    "结构": 581.9, "连接器": 41.187, "铜铝排": 131.18, "线束": 408.61,
    "消防": 25, "集成母排": 97.6, "总计": 2035.71718,
}


def load_mod(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    m = importlib.util.module_from_spec(spec)
    sys.modules[name] = m
    spec.loader.exec_module(m)
    return m


m9 = load_mod("acct119", V119)
m7 = load_mod("acct117", V117)

fail = []
passed = [0]


def check(cond, msg):
    if cond:
        passed[0] += 1
        print(f"    ✅ {msg}")
    else:
        fail.append(msg)
        print(f"    ❌ {msg}")


def grid(path, sheet=None):
    """读死值。**只用于数据表**；总览请用 read_overview（那边是活公式）。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    g = [[c.value for c in row] for row in ws.iter_rows()]
    wb.close()
    return g


def ov_grid(path):
    """读总览：用 overview_eval 把 SUMIF 活公式算成值。

    v1.1.9 起总览主表金额是活公式，而这些文件刚生成、Excel 没打开过，
    `data_only=True` 拿不到缓存值（全是 None），必须自己求值。
    """
    return read_overview(path)


def inline_of(ws):
    """读表内自带的品类列（与主程序 clean_single_excel 第 6.5 / 10.95 步同口径）。

    260831 这类表头在第 1 行、第 12 列叫「品类」；260727 的 US5000 叫「分类」。
    有这一列时总览应当优先用它，而不是拿编码去猜前缀。

    顺带做一件事：把同义写法就地改写成规范名（结构件→结构、铜排→铜铝排）。
    主程序第 10.95 步写「品类」列时就是这么干的；总览的 SUMIF 条件用的是规范名，
    表里若留着原文（「结构件」）就一条都匹配不上，整类显示「/」。
    """
    hr = m9.sheet_header_row(ws) or 1
    header = [str(ws.cell(row=hr, column=c).value or "").strip()
              for c in range(1, ws.max_column + 1)]
    col = m9.find_inline_category_col(header)
    if not col:
        return {}
    code_col = m9._find_col(header, ["料品编码", "子项编码", "物料编码", "物料号"], 3)
    out = {}
    for r in range(hr + 1, m9.sheet_real_last_row(ws) + 1):
        c = ws.cell(row=r, column=col)
        code = ws.cell(row=r, column=code_col).value
        cat = m9.normalize_category(c.value)
        if code is not None and cat:
            out.setdefault(str(code).strip(), cat)
        if cat and c.value is not None and str(c.value).strip() != cat:
            c.value = cat                      # 同义词改写成规范名，SUMIF 才匹配得上
    return out


def overview_of(path, sheet_name=None, category_map=None, out_suffix="_ov.xlsx",
                use_inline=True):
    """在（副本）工作簿上生成总览，返回总览的二维值；不改原文件。"""
    tmp = os.path.join(TMP, os.path.basename(path).replace(".xlsx", out_suffix))
    os.makedirs(TMP, exist_ok=True)
    if os.path.exists(tmp):                    # 上一轮可能留下只读副本，先解锁再删
        try:
            os.chmod(tmp, 0o666)
            os.remove(tmp)
        except Exception:
            pass
    shutil.copyfile(path, tmp)                 # copyfile 不复制只读属性（copy2 会，导致存不进去）
    try:
        os.chmod(tmp, 0o666)
    except Exception:
        pass
    # 必须 data_only=True：老核算结果里价税合计是公式，取公式文本会得到 0
    wb = openpyxl.load_workbook(tmp, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb[wb.sheetnames[0]]
    if category_map is None:
        category_map = m9.load_category_dict()
    inline = inline_of(ws) if use_inline else {}
    info = m9.build_overview_sheet(wb, ws, category_map, source_name=os.path.basename(path),
                                   inline_categories=inline)
    wb.save(tmp)
    wb.close()
    return ov_grid(tmp), info


def cell(rows, label, col=None):
    """按标签找一行；col 指定则取该列（0-based），否则在整行里找第一个非标签值。"""
    for row in rows:
        for i, v in enumerate(row):
            if str(v or "").strip() == label:
                if col is not None:
                    return row[col] if col < len(row) else None
                for j, w in enumerate(row):
                    if j != i and w not in (None, ""):
                        return w
                return None
    return None


def fnum(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def close_to(a, b, tol=1e-6):
    a, b = fnum(a), fnum(b)
    if a is None or b is None:
        return False
    return abs(a - b) <= tol


def cap_of(path, sheet_name=None):
    """直接调 compute_capacity 算数据表的容量与电芯明细。

    为什么不用总览表读：9/24 起总览按用户要求去掉了信息区与「电芯构成明细」，
    容量只剩底部一个数、明细不再输出 —— 想验「只算标准路径」这类口径，
    只能回到源函数上验。返回 ((容量Wh, 明细list, 提示list), 已打开的工作簿)。
    """
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet_name] if sheet_name else wb[wb.sheetnames[0]]
    hd = [str(ws.cell(row=1, column=c).value or "").strip()
          for c in range(1, ws.max_column + 1)]
    lr = m9.sheet_real_last_row(ws)
    lm = {}
    for r in range(2, lr + 1):
        raw = ws.cell(row=r, column=m9._find_col(hd, ["展开级别", "层级", "级别"], 2)).value
        d = "".join(filter(str.isdigit, str(raw))) if raw is not None else ""
        lm[r] = int(d) if d else 999
    qty_i = m9._find_col(hd, ["实际用量", "实际耗用", "用量", "数量", "标准用量"])
    qty_name = hd[qty_i - 1] if qty_i else ""
    res = m9.compute_capacity(
        ws, lm, m9._find_col(hd, ["料品编码", "子项编码", "物料编码", "物料号"], 3),
        m9._find_col(hd, ["料品名称", "子项名称", "物料名称", "品名"], 5),
        m9._find_col(hd, ["规格"]), m9._find_col(hd, ["子项类型", "类型"]),
        qty_i, lr, qty_relative=qty_name in ("标准用量", "基本用量"))
    return res, wb, qty_name


print("=" * 84)
print("A. 端到端：勾「核算总览」跑 260825-11FB20000ZA-20001")
os.makedirs(TMP, exist_ok=True)
src = os.path.join(RAW, "260825-11FB20000ZA-20001.xlsx")
dst = os.path.join(TMP, "260825-11FB20000ZA-20001.xlsx")
m9.clean_single_excel(src, dst, False, False, True)

wb = openpyxl.load_workbook(dst)           # 不取 data_only：要看合计公式本身
ws_d = wb["默认文档"]
hd = [c.value for c in ws_d[1]]
last_type = ws_d.cell(row=ws_d.max_row, column=hd.index("子项类型") + 1).value
check(last_type == "合计", "数据表末行仍是「合计」")
sum_formula = ws_d.cell(row=ws_d.max_row, column=hd.index("价税合计") + 1).value
wb.close()
check(str(sum_formula).startswith("=SUM("), f"数据表合计公式 = {sum_formula}")

rows = ov_grid(dst)
# 【9/24 版式】总览只剩结果：标题 → 主表 → 总计 / 未分类合计 → wh成本 / 容量
# （只有出异常时才会有额外的提示块，正常表一行都没有）
cap = fnum(cell(rows, "容量", 1))          # 底部指标块的「容量」行，值在 B 列
check(cap is not None and abs(cap - 20070.4) < 1e-6,
      f"底部「容量」= {cap}（期望 20070.4）")
_tot = fnum(cell(rows, "总计", 1))
_wh = fnum(cell(rows, "wh成本", 1))
check(_tot is not None and _wh is not None and abs(_wh - _tot / cap) < 1e-9,
      f"底部「wh成本」= {_wh}（= 总计 {_tot} ÷ 容量 {cap}）")

# 被删掉的三大段必须真的不在 —— 防回归（用户 9/24 要求「红框内的都去掉」）
check(cell(rows, "产品编码") is None and cell(rows, "产品名称") is None
      and cell(rows, "数据来源") is None and cell(rows, "生成时间") is None
      and cell(rows, "容量(Wh)") is None and cell(rows, "容量(kWh)") is None
      and cell(rows, "电芯颗数") is None and cell(rows, "单WH成本(元/Wh)") is None,
      "总览不再输出「产品名称/编码/数据来源/生成时间/容量(Wh)/单WH成本」信息区")
check(not any("电芯构成明细" in str(v) for r in rows for v in r if v),
      "总览不再输出「电芯构成明细」")
check(not any(str(v or "").lstrip().startswith(("口径说明", "①", "②", "③", "④", "⑤", "⑥"))
              for r in rows for v in r if v),
      "总览不再输出「口径说明①~⑥」")
check(not any(str(v or "").startswith("⚠") for r in rows for v in r if v),
      "正常表里没有异常提示块")

# 电芯口径改为直接调 compute_capacity 验（总览里已没有明细可读）
(_c1, _d1, _w1), _wb1, _q1 = cap_of(dst)
_wb1.close()
check(abs(_c1 - 20070.4) < 1e-6, f"compute_capacity 直算 = {_c1}（期望 20070.4）")
check(len(_d1) == 2 and all(d["counted"] for d in _d1),
      f"电芯明细 {len(_d1)} 条、都是标准路径（各 {round(_d1[0]['wh'], 4)} Wh）")
check(abs(sum(d["wh"] for d in _d1) - 20070.4) < 1e-6, "两条电芯 Wh 相加 = 20070.4")

# ---- 主表：表头 3 列 + 固定 11 个品类（次序照基准表）+ 总计 ----
# 表头行不再写死行号（9/24 起前面的信息区/电芯明细去掉，行号会变），按标签找
head = None
for r in rows:
    if r and str(r[0] or "").strip() == "品类":
        head = [str(c or "").strip() for c in r[:3]]
        break
check(head == ["品类", "总价（含税）", "WH成本"], f"主表表头 = {head}")

cat_rows = []
started = False
for r in rows:
    if not r or not str(r[0] or "").strip():
        continue
    nm = str(r[0]).strip()
    if nm == "总计":
        break
    if nm == "品类":
        started = True
        continue
    if started:
        cat_rows.append(nm)
check(cat_rows == m9.CATEGORY_FIXED_ORDER,
      f"品类行 = 固定 11 类且次序一致（实得 {len(cat_rows)} 行：{' → '.join(cat_rows)}）")

total = fnum(cell(rows, "总计", 1))
detail_sum = sum((fnum(cell(rows, nm, 1)) or 0) for nm in cat_rows)
check(abs(detail_sum - total) < 1e-6, f"Σ品类明细 = 总计（{detail_sum:.5f} vs {total}）")

# 空品类显示「/」而不是 0
empty_ok = all(str(cell(rows, nm, 1)).strip() == "/" for nm in ("电气", "电芯"))
check(empty_ok, "本期无成本的品类（电气 / 电芯）显示「/」而不是 0")

# 每条明细的 WH成本 = 金额 ÷ 容量
ok_unit = True
for nm in cat_rows:
    amt = fnum(cell(rows, nm, 1))
    if amt is None:
        continue
    if abs(amt - amt / cap * cap) > 1e-9 or not close_to(cell(rows, nm, 2), amt / cap, 1e-9):
        ok_unit = False
check(ok_unit, "每条明细的 WH成本 = 该品类总价 ÷ 容量")

check(close_to(cell(rows, "wh成本", 1), total / cap, 1e-9),
      f"底部 wh成本 = 总计 ÷ 容量（{cell(rows, 'wh成本', 1)}）")
check(close_to(cell(rows, "容量", 1), cap, 1e-6), f"底部 容量 = {cell(rows, '容量', 1)}")

wb = openpyxl.load_workbook(dst)
ws_o = wb["总览"]
check(wb.sheetnames == ["默认文档", "总览"], f"sheet 顺序 = {wb.sheetnames}")
check(ws_o.freeze_panes is not None, f"总览冻结窗格 = {ws_o.freeze_panes}")
check(ws_o.sheet_view.showGridLines is False, "总览不显示网格线")
wb.close()

print()
print("=" * 84)
print("B. 回归：不勾总览时 v1.1.9 与 v1.1.7 跑同一输入 —— 只允许 USD 行的价格变动")
# 【v1.1.9 的两处刻意差异】
#   ① 「币种 = USD」的行，含税单价与价税合计 ×1.13；
#   ② 不勾总览时不再多写「品类」列（v1.1.7 会无条件写），列清单与 v1.1.6 一致。
#   其余每一格（含非 USD 行的价格、编码、数量）都必须与 v1.1.7 逐格一致。
def col_of(hdr_row, name):
    for i, v in enumerate(hdr_row, 1):
        if str(v or "").strip() == name:
            return i
    return None


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def same_val(a, b):
    """数值按容差比，其余按去空白后的字符串比（None 与空串视为相同）。"""
    if is_num(a) and is_num(b):
        return abs(a - b) < 1e-9
    if (a is None or str(a).strip() == "") and (b is None or str(b).strip() == ""):
        return True
    return str(a).strip() == str(b).strip()


usd_touched = 0
all_same = True
tested = 0
for fname in ("260825-11FB20000ZA-20001.xlsx", "260907-22M7AEUICAA-20013.xlsx",
              "260914-22M1DAFICAA-20001.xlsx", "260901-2PCBA01-20256.xlsx",
              "260902-11BP48100ZA-20004.xlsx", "260908-11FH10050ZA-00001.xlsx"):
    a = os.path.join(TMP, "cmp117_" + fname)
    b = os.path.join(TMP, "cmp118_" + fname)
    m7.clean_single_excel(os.path.join(RAW, fname), a, False, False)
    m9.clean_single_excel(os.path.join(RAW, fname), b, False, False)
    ga, gb = grid(a), grid(b)
    tested += 1
    if len(ga) != len(gb):
        all_same = False
        print(f"    ❌ {fname}: 行数不同 {len(ga)} vs {len(gb)}")
        continue

    hdr = [str(v or "").strip() for v in gb[0]]
    hdr7 = [str(v or "").strip() for v in ga[0]]

    # --- 列清单：v1.1.9 不勾总览必须正好 12 列、没有「品类」；v1.1.7 比它多末尾一列「品类」---
    if len(hdr) != 12 or "品类" in hdr:
        all_same = False
        print(f"    ❌ {fname}: 不勾总览时应为 12 列且没有「品类」列，"
              f"实得 {len(hdr)} 列，末两列 {hdr[-2:]}")
    if hdr7 != hdr + ["品类"]:
        all_same = False
        print(f"    ❌ {fname}: 表头对不上\n        v1.1.7 = {hdr7}\n        v1.1.9 = {hdr}"
              f"\n        期望 v1.1.9 = v1.1.7 去掉末尾那列「品类」")

    n_cmp = min(len(hdr), len(hdr7))          # 只比两边都有的前 12 列
    if "币种" not in hdr:
        # 没有「币种」列的表必须逐格完全一致
        if [r[:n_cmp] for r in ga] != [r[:n_cmp] for r in gb]:
            all_same = False
            print(f"    ❌ {fname}: 没有「币种」列却出现差异")
        wp = openpyxl.load_workbook(b)
        if wp[wp.sheetnames[0]].data_validations.dataValidation:
            all_same = False
            print(f"    ❌ {fname}: 不勾总览却挂了「品类」下拉（数据验证）")
        wp.close()
        continue

    pc, ac, cc = col_of(hdr, "含税单价"), col_of(hdr, "价税合计"), col_of(hdr, "币种")
    bad_rows = []
    for i, (ra, rb) in enumerate(zip(ga, gb), 1):
        if i == 1:
            continue
        cells = [c for c in range(n_cmp) if not same_val(ra[c], rb[c])]
        if not cells:
            continue
        if str(rb[cc - 1] or "").strip().upper() != "USD":
            bad_rows.append(("非USD行被改", i, [c + 1 for c in cells]))
            continue
        usd_touched += 1
        extra = [c for c in cells if c not in (pc - 1, ac - 1)]
        if extra:
            bad_rows.append(("USD行改了别的列", i, [c + 1 for c in extra]))
        p_old, p_new = ra[pc - 1], rb[pc - 1]
        a_old, a_new = ra[ac - 1], rb[ac - 1]
        if not (is_num(p_old) and is_num(p_new) and abs(p_new - p_old * 1.13) < 1e-9):
            bad_rows.append(("单价不是 1.13 倍", i, (p_old, p_new)))
        if not (is_num(a_old) and is_num(a_new) and abs(a_new - a_old * 1.13) < 1e-6):
            bad_rows.append(("金额不是 1.13 倍", i, (a_old, a_new)))
    if bad_rows:
        all_same = False
        for what, i, detail in bad_rows[:5]:
            print(f"    ❌ {fname}: {what} 第{i}行 {detail}")

    wbs = openpyxl.load_workbook(b)
    ws8 = wbs[wbs.sheetnames[0]]
    if ws8.data_validations.dataValidation:
        all_same = False
        print(f"    ❌ {fname}: 不勾总览却挂了「品类」下拉（数据验证）")
    if "总览" in wbs.sheetnames:
        all_same = False
        print(f"    ❌ {fname}: 不勾总览却出现了「总览」sheet")
    wbs.close()
check(all_same, f"{tested} 份文件：仍是 12 列、没有「品类」列与下拉、没有「总览」sheet；"
                f"前 12 列里非 USD 行逐格一致、USD 行（{usd_touched} 行）价格恰好 ×1.13")

# B2. 反向：同一份文件勾上总览，才该多出「品类」列 + 下拉 + 「总览」sheet
fname = "260908-11FH10050ZA-00001.xlsx"
p_sum = os.path.join(TMP, "catcol_on_" + fname)
m9.clean_single_excel(os.path.join(RAW, fname), p_sum, False, False, True)
wb_sum = openpyxl.load_workbook(p_sum)
ws_sum = wb_sum[wb_sum.sheetnames[0]]
hdr_sum = [str(ws_sum.cell(row=1, column=c).value or "").strip()
           for c in range(1, ws_sum.max_column + 1)]
check(len(hdr_sum) == 13 and hdr_sum[-1] == "品类",
      f"勾了总览才有「品类」列（{len(hdr_sum)} 列，最后一列 = {hdr_sum[-1]!r}）")
check(len(ws_sum.data_validations.dataValidation) == 1, "勾了总览才挂「品类」下拉")
check("总览" in wb_sum.sheetnames, "勾了总览才有「总览」sheet")
wb_sum.close()

print()
print("=" * 84)
print("C. 口径对照")
# C1. 已完成的核算结果（260825 同产品）
rows, info = overview_of(os.path.join(DONE, "260825-11FB20000ZA-20001.xlsx"))
t = fnum(cell(rows, "总计", 1))
cap = fnum(cell(rows, "容量", 1))
check(abs(cap - 20070.4) < 1e-6, f"已有核算后数据 260825：容量 = {cap}")
check(abs(t - 2031.54718) < 1e-4, f"  总计 = {t}（期望 2031.54718）")
check(close_to(cell(rows, "总计", 1), 2031.54718, 1e-4), f"  总计口径 = 全部行价税合计之和")
# 【v1.1.8 字典校准】干燥剂（5PMAS02-00005，0.5996 元）按表内手填改判「包材」：
#   包材 = 67.25 + 0.5996、辅材 = 187.0427 - 0.5996；总计不变。
for nm, exp in (("PCBA", 491.77748), ("包材", 67.8496), ("结构", 581.9), ("线束", 408.61),
                ("辅材", 186.4431), ("铜铝排", 131.18)):
    check(close_to(cell(rows, nm, 1), exp, 1e-4), f"  {nm} = {cell(rows, nm, 1)}（期望 {exp}）")

# C2. ★ 与用户基准表的 sheet2 逐格比对
print("    " + "-" * 74)
print("    ★ 与用户基准表 260831 的 sheet2「成本分析」逐格比对：")
rows2, info2 = overview_of(REF831)
ref = openpyxl.load_workbook(REF831, data_only=True)[REF_SHEET]
ref_map = {}
for br in range(1, ref.max_row + 1):
    nm = str(ref.cell(br, 1).value or "").strip()
    if nm in REF_EXPECT:
        ref_map[nm] = ref.cell(br, 2).value
check(len(ref_map) == 12, f"  基准表读到 {len(ref_map)} 行（11 品类 + 总计）")

mismatch = []
for nm, exp in REF_EXPECT.items():
    got = cell(rows2, nm, 1)
    exp_v = ref_map.get(nm, exp)
    if isinstance(exp_v, str):
        ok = str(got).strip() == exp_v
    else:
        ok = close_to(got, exp_v, 1e-6)
    if not ok:
        mismatch.append((nm, exp_v, got))
check(not mismatch, f"  12 行（11 品类 + 总计）与基准表逐格一致" +
      ("" if not mismatch else f"；不一致：{mismatch}"))

check(close_to(cell(rows2, "总计", 1), ref.cell(15, 2).value, 1e-6),
      f"  总计 = {cell(rows2, '总计', 1)}（基准表 B15 = {ref.cell(15, 2).value}）")
check(close_to(cell(rows2, "容量", 1), ref.cell(19, 2).value, 1e-6),
      f"  容量 = {cell(rows2, '容量', 1)}（基准表 B19 = {ref.cell(19, 2).value}）")
check(abs(fnum(cell(rows2, "wh成本", 1)) - ref.cell(18, 2).value) < 1e-12 * max(1, abs(ref.cell(18, 2).value)),
      f"  wh成本 = {cell(rows2, 'wh成本', 1)}（基准表 B18 = {ref.cell(18, 2).value}）")

# C3. 公式区间末端：必须止于最后一条数据行，不能把「合计」行圈进去
#   Excel 会把「合计」格的 SUM 当成真值算出来，圈进去等于把总数再加一遍 ——
#   260831 实测：总计 2035.71718 会变成 4071.43436（正好 2 倍）。
ov_path = os.path.join(TMP, os.path.basename(REF831).replace(".xlsx", "_ov.xlsx"))
wb = openpyxl.load_workbook(ov_path)
wo = wb["总览"]
tot_f = next((str(wo.cell(r, 2).value or "") for r in range(1, wo.max_row + 1)
              if str(wo.cell(r, 1).value or "").strip() == "总计"), "")
ds = wb[wb.sheetnames[0]]
dhdr = [str(c.value or "").strip() for c in ds[1]]
tcol = dhdr.index("子项类型") + 1
trow = next((r for r in range(ds.max_row, 1, -1)
             if str(ds.cell(r, tcol).value or "").strip() == "合计"), None)
m_end = re.search(r":\$[A-Z]{1,3}\$(\d+)\)\s*$", tot_f)
end_row = int(m_end.group(1)) if m_end else -1
check(trow is not None and end_row == trow - 1,
      f"  总计公式区间止于最后一条数据行（结束行 {end_row}，合计行在第 {trow} 行）：{tot_f}")
wb.close()

# C4. 真实流程（clean_single_excel）：表内的同义写法会被归一化
#   ERP / 人工表里写的是「结构件」「铜排」，而 SUMIF 条件用的是「结构」「铜铝排」；
#   第 10.95 步写「品类」列时就改写成规范名，否则整类一条都匹配不上、显示「/」。
p831 = os.path.join(TMP, "260831_real.xlsx")
m9.clean_single_excel(REF831, p831, False, False, True)
wb = openpyxl.load_workbook(p831)
ws = wb[wb.sheetnames[0]]
hdr = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
c8 = m9.find_inline_category_col(hdr)
vals = set()
for r in range(2, m9.sheet_real_last_row(ws) + 1):
    v = ws.cell(row=r, column=c8).value
    if v is not None and str(v).strip():
        vals.add(str(v).strip())
wb.close()
check("结构件" not in vals and "铜排" not in vals and "结构" in vals and "铜铝排" in vals,
      f"  同义写法已归一化（结构件/铜排 → 结构/铜铝排；实得 {len(vals)} 种：{sorted(vals)}）")
g831 = ov_grid(p831)
check(close_to(cell(g831, "结构", 1), 581.9, 1e-6) and close_to(cell(g831, "铜铝排", 1), 131.18, 1e-6),
      f"  真实流程：结构 = {cell(g831, '结构', 1)}（期望 581.9）、"
      f"铜铝排 = {cell(g831, '铜铝排', 1)}（期望 131.18）")

print()
print("=" * 84)
print("D. 容量规则")
for fname, exp in (("260907-22M7AEUICAA-20013.xlsx", 261248.0),
                   ("260914-22M1DAFICAA-20001.xlsx", 126604.8),
                   ("260907-2PCBA01-01021.xlsx", 0.0)):
    p = os.path.join(TMP, "cap_" + fname)
    m9.clean_single_excel(os.path.join(RAW, fname), p, False, False, True)
    rows = ov_grid(p)
    cap = fnum(cell(rows, "容量", 1))
    if exp > 0:
        check(cap is not None and abs(cap - exp) < 1e-4, f"{fname[:26]}: 容量 = {cap}（期望 {exp}）")
    else:
        check(cap is not None and abs(cap) < 1e-9, f"{fname[:26]}: 容量 = {cap}（无电芯，期望 0）")
        check(str(cell(rows, "总计", 2)).strip() == "/", f"  总计的 WH成本列 = {cell(rows, '总计', 2)}")
    if fname.startswith("260914"):
        # 9/24 起总览不再输出「电芯构成明细」，明细改为直接调 compute_capacity 取
        (_cm, _dm, _wm), _wbm, _qm = cap_of(p)
        _wbm.close()
        std = [d for d in _dm if d["counted"]]
        alt = [d for d in _dm if not d["counted"]]
        check(len(std) == 2 and len(alt) == 2,
              f"  M1D 明细：标准 {len(std)} / 替代 {len(alt)}（期望 2/2）")
        # 3.2V × 314Ah × 63 颗 = 63302.4 Wh；标准/替代四条都在明细里（替代不计入容量）
        n_63302 = sum(1 for d in _dm if abs(d["wh"] - 63302.4) < 1e-6)
        check(n_63302 == 4, f"  4 条电芯各 63302.4 Wh（实得 {n_63302} 条）")
        _n = sum(d["count"] for d in std)
        check(abs(_n - 126.0) < 1e-9, f"  电芯颗数 = {_n}（只数标准路径，期望 126）")
        check(abs(_cm - 126604.8) < 1e-4, f"  标准路径合计 = {_cm} Wh = 126.6048 kWh")
        # 「实际用量」是 ERP 累计口径 -> 不能连乘；连乘会放大成百倍（M1D 会算成 43425 kWh）
        check(_qm in ("实际用量", "标准用量", "基本用量"),
              f"  用量列「{_qm}」按口径判定（累计口径→不连乘 / 相对口径→连乘）")
        check(_qm == "实际用量" and abs(_cm - 126604.8) < 1e-4,
              f"  用量列「{_qm}」走的是「不连乘」分支（否则颗数会放大成百倍）")

print()
print("=" * 84)
print("E. 容错：品类映射表缺失")
wb = openpyxl.load_workbook(os.path.join(DONE, "260907-2PCBA01-01021.xlsx"))
info = m9.build_overview_sheet(wb, wb[wb.sheetnames[0]], {}, source_name="x.xlsx")
tmp = os.path.join(TMP, "_nodict.xlsx")
wb.save(tmp)
wb.close()
rows = ov_grid(tmp)
check(any("未能读到品类映射表" in str(r[0]) for r in rows if r), "映射表缺失时总览顶部给出提示")
check(any("已查找以下位置" in str(r[0]) for r in rows if r), "提示里列出了全部查找位置")
check(len([r for r in rows if r and str(r[0]).strip() in m9.CATEGORY_FIXED_ORDER]) == len(m9.CATEGORY_FIXED_ORDER),
      "映射表缺失时，固定 11 个品类行仍然输出（全部显示「/」）")

print()
print("=" * 84)
print(f"通过 {passed[0]} 项，失败 {len(fail)} 项")
for m in fail:
    print("   ❌", m)
print("结果:", "全部通过 ✅" if not fail else "存在失败 ❌")
sys.exit(0 if not fail else 1)
