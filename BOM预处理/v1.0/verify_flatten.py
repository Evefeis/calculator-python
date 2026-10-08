# -*- coding: utf-8 -*-
"""
独立校验脚本：核对「-展开.xlsx」是否严格等价于源手工 BOM。
不 import 主程序，全部用 openpyxl 重读两个文件独立复算。

用法：python verify_flatten.py <源文件> <结果文件> [blank|price]
      blank（默认）= 结果表「含税单价 / 价税合计」两列应当全空
      price         = 结果表搬运了原表价格，校验多重集守恒 + 公式指向本行
"""
import re
import sys
import os
from collections import Counter

import openpyxl

PROG = r'D:\calculator_python\pythonProject1\bom_flatten_v1.0.py'


def prog_mark_header(path=PROG):
    """从主程序**源码文本**里读出标记列表头（不 import、不执行程序，保持本脚本的独立性）。

    用户会改这个表头（首版「标准/替代」→ 后被改成「子项类型」），
    所以绝不能在这里写死，否则程序一改名就整条误报失败。
    """
    try:
        s = open(path, encoding='utf-8').read()
    except Exception:
        return None
    m = re.search(r'OUT_HEADERS\s*=\s*\[(.*?)\]', s, re.S)
    items = re.findall(r'"([^"]*)"', m.group(1)) if m else []
    return items[16] if len(items) > 16 else None

OK = []
NG = []


def chk(cond, msg):
    (OK if cond else NG).append(msg)
    print(("  [通过] " if cond else "  [不符] ") + msg)


def blank(v):
    return v is None or str(v).strip() == ""


def same(a, b):
    """空值等价：None / '' / 空白 都算同一个"""
    if blank(a) and blank(b):
        return True
    if blank(a) or blank(b):
        return False
    return str(a).strip() == str(b).strip()


def main(src, dst, mode="blank"):
    print("=" * 78)
    print("源文件  :", src)
    print("结果文件:", dst)
    print("价格模式:", "两列留空（默认口径）" if mode == "blank" else "搬运原表价格")
    print("=" * 78)

    ws = openpyxl.load_workbook(src)['物料清单']
    wb2 = openpyxl.load_workbook(dst, data_only=False)
    SH = "物料清单-展开"

    LAST = 463
    S_CODE, S_NAME, S_SPEC, S_BRAND, S_MPN, S_REF, S_QTY = 10, 11, 12, 13, 14, 15, 16
    S_ALT_CODE, S_ALT_NAME, S_ALT_SPEC, S_ALT_BRAND, S_ALT_MPN = 18, 19, 20, 21, 22
    S_DRAW, S_REMARK, S_PRICE, S_AMOUNT = 24, 25, 26, 27

    # ---------- 0. 工作簿结构 ----------
    print("\n--- 0. 工作簿结构 ---")
    print("    结果文件工作表:", wb2.sheetnames)
    chk(SH in wb2.sheetnames, "含工作表「%s」" % SH)
    chk("封面" in wb2.sheetnames, "保留「封面」表")
    chk("物料清单" not in wb2.sheetnames, "原「物料清单」表已从结果文件中移除（源文件里仍在）")
    ws2 = wb2[SH]

    # ---------- 1. 表头 ----------
    print("\n--- 1. 表头与列结构 ---")
    hdr = [str(ws2.cell(row=1, column=c).value or "") for c in range(1, 22)]
    print("    " + " | ".join(h if h else "·" for h in hdr))
    chk(hdr[0] == "序号", "第 1 列 = 序号")
    chk(hdr[1] == "零件层次", "第 2 列 = 零件层次（8 个层次窄列的首列，无合并）")
    chk(hdr[9] == "物料编码" and hdr[15] == "数量", "第 10 列 = 物料编码，第 16 列 = 数量")
    MARK_HDR = prog_mark_header()
    chk(bool(MARK_HDR) and hdr[16] == MARK_HDR,
        "第 17 列 = 新增标记列「%s」，紧跟数量之后 ✅（从程序源码读，不硬编码）" % MARK_HDR)
    chk(hdr[17] == "图纸（有无图件：2D图做区分）" and hdr[18] == "备注", "18/19 列 = 图纸/备注")
    chk(hdr[19] == "含税单价" and hdr[20] == "价税合计",
        "20/21 列表头 = 含税单价 / 价税合计 ✅（实测 %r / %r）" % (hdr[19], hdr[20]))
    olds = [str(ws2.cell(row=1, column=c).value or "") for c in range(17, 22)]
    chk(not any("替代料物料编码" == x or "替代类型" == x for x in olds), "原替代列（替代类型/替代料编码…）已删除")

    # ---------- 2. 取消合并 ----------
    print("\n--- 2. 全部取消合并 ---")
    n_merge = len(ws2.merged_cells.ranges)
    print("    结果表合并单元格数 =", n_merge)
    chk(n_merge == 0, "结果表零合并单元格 ✅")

    # ---------- 3. 分组重建 ----------
    print("\n--- 3. 从源表重建分组（只看合并块） ---")
    blocks = []
    for rng in ws.merged_cells.ranges:
        if rng.min_col <= S_CODE <= rng.max_col and rng.max_row > rng.min_row:
            blocks.append((rng.min_row, rng.max_row))
    blocks.sort()
    covered = set()
    for a, b in blocks:
        covered.update(range(a, b + 1))
    singles = [r for r in range(2, LAST + 1) if r not in covered
               and not blank(ws.cell(row=r, column=S_CODE).value)]
    groups = sorted(blocks + [(r, r) for r in singles])
    print("    %d 个组（多行合并块 %d + 单行组 %d）" % (len(groups), len(blocks), len(singles)))

    # ---------- 4. 逐组逐行溯源比对 ----------
    print("\n--- 4. 逐组逐行溯源比对（料号/品名/规格/品牌/MPN/位号/数量/标记/图纸/备注/含税单价） ---")
    nrow = ws2.max_row - 1
    bad = []
    p = 2
    n_std = n_alt = 0
    for a, b in groups:
        lvl_vals = [ws.cell(row=a, column=c).value for c in range(2, S_CODE)]
        std_qty = ws.cell(row=a, column=S_QTY).value
        # 期望：标准行 + 块内每一条替代
        exp = [dict(kind="标准", code=ws.cell(row=a, column=S_CODE).value,
                    name=ws.cell(row=a, column=S_NAME).value,
                    spec=ws.cell(row=a, column=S_SPEC).value,
                    brand=ws.cell(row=a, column=S_BRAND).value,
                    mpn=ws.cell(row=a, column=S_MPN).value,
                    ref=ws.cell(row=a, column=S_REF).value,
                    qty=std_qty,
                    prc=(ws.cell(row=a, column=S_PRICE).value if mode != "blank" else None))]
        for r in range(a, b + 1):
            if blank(ws.cell(row=r, column=S_ALT_CODE).value):
                continue
            exp.append(dict(kind="替代", code=ws.cell(row=r, column=S_ALT_CODE).value,
                            name=ws.cell(row=r, column=S_ALT_NAME).value,
                            spec=ws.cell(row=r, column=S_ALT_SPEC).value,
                            brand=ws.cell(row=r, column=S_ALT_BRAND).value,
                            mpn=ws.cell(row=r, column=S_ALT_MPN).value,
                            ref=None, qty=std_qty,
                            prc=(ws.cell(row=r, column=S_PRICE).value if (mode != "blank" and r != a)
                                 else None)))
        for e in exp:
            if p > ws2.max_row:
                bad.append((a, "结果行数不够"))
                break
            g = lambda c: ws2.cell(row=p, column=c).value
            if not same(g(10), e['code']):
                bad.append((a, p, "物料编码", g(10), e['code']))
            if not same(g(11), e['name']):
                bad.append((a, p, "品名", g(11), e['name']))
            if not same(g(12), e['spec']):
                bad.append((a, p, "规格", g(12), e['spec']))
            if not same(g(13), e['brand']):
                bad.append((a, p, "品牌", g(13), e['brand']))
            if not same(g(14), e['mpn']):
                bad.append((a, p, "MPN", g(14), e['mpn']))
            if not same(g(15), e['ref']):
                bad.append((a, p, "位号", g(15), e['ref']))
            if not same(g(16), e['qty']):
                bad.append((a, p, "数量", g(16), e['qty']))
            if str(g(17) or "") != e['kind']:
                bad.append((a, p, "标记列(标准/替代)", g(17), e['kind']))
            if not same(g(18), ws.cell(row=a, column=S_DRAW).value):
                bad.append((a, p, "图纸", g(18), ws.cell(row=a, column=S_DRAW).value))
            if not same(g(19), ws.cell(row=a, column=S_REMARK).value):
                bad.append((a, p, "备注", g(19), ws.cell(row=a, column=S_REMARK).value))
            if not same(g(20), e['prc']):
                bad.append((a, p, "含税单价", g(20), e['prc']))
            # 层次
            for i, lv in enumerate(lvl_vals):
                got = g(2 + i)
                if e['kind'] == "替代":
                    if not same(got, lv):
                        bad.append((a, p, "层次", got, lv))
            n_std += 1 if e['kind'] == "标准" else 0
            n_alt += 1 if e['kind'] == "替代" else 0
            p += 1
    print("    应输出 %d 行（标准 %d + 替代 %d）；实际 %d 行" % (p - 2, n_std, n_alt, nrow))
    chk(not bad, "全部单元格与源表逐项一致（异常 %d）%s" % (len(bad), bad[:6]))
    chk(p - 2 == nrow, "重建出的行数 == 结果表实际行数（%d == %d）" % (p - 2, nrow))

    # ⚠️ 期望值一律**从源文件当场算**，绝不写死数字：
    #    写死 551/328/223 这种，源 BOM 被用户改一次就整片误报（曾因此白排查一轮）。
    src_std = [ws.cell(row=r, column=S_CODE).value for r in range(2, LAST + 1)
               if not blank(ws.cell(row=r, column=S_CODE).value)]
    src_alt = [ws.cell(row=r, column=S_ALT_CODE).value for r in range(2, LAST + 1)
               if not blank(ws.cell(row=r, column=S_ALT_CODE).value)]
    exp_std, exp_alt = len(src_std), len(src_alt)

    # 无归属替代行：本行没有物料编码、**又不在任何「物料编码」合并块内**，但它有替代料编码
    #   -> 归不到任何标准料，展开时必被丢弃。
    # ⚠️ 必须排除合并块覆盖的行：openpyxl 读合并区的非锚点单元格都是 None，
    #    不排除的话会把块内正常的替代行全算进来（曾算出 239 这种离谱数字）。
    jcovered = set()
    for rng in ws.merged_cells.ranges:
        if rng.min_col <= S_CODE <= rng.max_col and rng.max_row > rng.min_row:
            jcovered.update(range(rng.min_row, rng.max_row + 1))
    orphan = [r for r in range(2, LAST + 1)
              if r not in jcovered
              and blank(ws.cell(row=r, column=S_CODE).value)
              and not blank(ws.cell(row=r, column=S_ALT_CODE).value)]
    if orphan:
        print("    ⚠️ 源表有 %d 行「有替代料编码但无归属」：行 %s（替代料 %s）"
              % (len(orphan), orphan[:10],
                 [ws.cell(row=r, column=S_ALT_CODE).value for r in orphan[:10]]))
        print("       这些替代料在展开时必然丢失 —— 通常是源表「物料编码」列合并被破坏，"
              "请先回源表修好再处理。")

    chk(n_std == exp_std, "标准行数 == 源表标准料数（%d）" % exp_std)
    chk(n_alt + len(orphan) == exp_alt,
        "替代行数 %d + 无归属 %d == 源表替代条目数（%d）" % (n_alt, len(orphan), exp_alt))
    chk(nrow == exp_std + exp_alt - len(orphan),
        "结果行数 %d == 源表条目 %d - 无归属 %d" % (nrow, exp_std + exp_alt, len(orphan)))

    # ---------- 5. 料号多重集守恒 ----------
    print("\n--- 5. 料号集合 ---")
    out_codes = [ws2.cell(row=r, column=10).value for r in range(2, ws2.max_row + 1)]
    dup = {k: v for k, v in Counter(src_std + src_alt).items() if v > 1}
    dup_inner = {k: v for k, v in Counter(src_alt).items() if v > 1}
    missing_now = Counter(src_std + src_alt) - Counter(out_codes)
    extra = Counter(out_codes) - Counter(src_std + src_alt)
    # 期望集合 = 源标准 ∪ 源替代，**再扣掉已识别的「无归属」行**。
    # 目的是把两件事分开断言：程序有没有多丢（第一条）/ 源表本身有没有缺陷（第二条），
    # 免得因为源表有问题就把程序判成有问题。
    orphan_codes = [ws.cell(row=r, column=S_ALT_CODE).value for r in orphan]
    expect = Counter(src_std + src_alt) - Counter(orphan_codes)
    missing = expect - Counter(out_codes)
    extra2 = Counter(out_codes) - expect
    chk(not missing and not extra2,
        "输出料号 == 源标准(%d) ∪ 源替代(%d) 扣掉无归属(%d)，无多丢无新增（缺 %d / 多 %d）"
        % (len(src_std), len(src_alt), len(orphan), sum(missing.values()), sum(extra2.values())))
    if missing:
        print("    程序多丢的料号: %s" % list(missing.elements())[:10])
    chk(not orphan,
        "★ 源表无「无归属」替代行 —— 有 %d 行时（行 %s，料号 %s）这些替代料必然丢失，"
        "请回源表修复「物料编码」列的合并后重跑"
        % (len(orphan), orphan[:10], orphan_codes[:10]))
    if missing_now:
        print("    （原始差额 %d 个料号，其中 %d 个来自上述无归属行）"
              % (sum(missing_now.values()), len(orphan_codes)))
    chk(len(set(src_std)) == len(src_std), "源标准编码无重复")
    print("    说明：源数据里 %d 个替代编码在不同组重复出现、%d 个编码既当标准又当替代"
          % (len(dup_inner), len(set(dup) & set(src_std))))

    # ---------- 6. 序号 ----------
    print("\n--- 6. 序号重排 ---")
    seqs = [ws2.cell(row=r, column=1).value for r in range(2, ws2.max_row + 1)]
    chk(seqs == list(range(1, nrow + 1)), "序号重排为 1..%d 连续，无重复无跳号" % nrow)

    # ---------- 7. 价格列 ----------
    print("\n--- 7. 价格列 ---")
    if mode == "blank":
        nz_p = [(r, ws2.cell(row=r, column=20).value) for r in range(2, ws2.max_row + 1)
                if not blank(ws2.cell(row=r, column=20).value)]
        nz_a = [(r, ws2.cell(row=r, column=21).value) for r in range(2, ws2.max_row + 1)
                if not blank(ws2.cell(row=r, column=21).value)]
        chk(not nz_p, "「含税单价」%d 行全空（非空 %d 个）%s" % (nrow, len(nz_p), nz_p[:4]))
        chk(not nz_a, "「价税合计」%d 行全空（非空 %d 个）%s" % (nrow, len(nz_a), nz_a[:4]))
    else:
        src_price = [ws.cell(row=r, column=S_PRICE).value for r in range(2, LAST + 1)
                     if isinstance(ws.cell(row=r, column=S_PRICE).value, (int, float))
                     and ws.cell(row=r, column=S_PRICE).value]
        out_price = [ws2.cell(row=r, column=20).value for r in range(2, ws2.max_row + 1)
                     if isinstance(ws2.cell(row=r, column=20).value, (int, float))
                     and ws2.cell(row=r, column=20).value]
        chk(Counter(round(float(x), 8) for x in src_price) ==
            Counter(round(float(x), 8) for x in out_price),
            "单价非零值多重集守恒（源 %d 个 / 结果 %d 个）" % (len(src_price), len(out_price)))
        f_bad = []
        for r in range(2, ws2.max_row + 1):
            v = ws2.cell(row=r, column=21).value
            s = str(v).replace("$", "")
            if not (isinstance(v, str) and v.startswith("=") and ("T%d" % r) in s and ("P%d" % r) in s):
                f_bad.append((r, v))
        chk(not f_bad, "总价公式全部指向本行的单价/数量（异常 %d）%s" % (len(f_bad), f_bad[:4]))

    # ---------- 8. 源文件保护 ----------
    print("\n--- 8. 源文件保护 ---")
    wb_src = openpyxl.load_workbook(src)
    w = wb_src['物料清单']
    # 源文件是否原样未动：不再写死「881 处合并 / 尾行 = 1132.35792」这类快照数字
    # （用户改过源表后必然误报），改成断言**结构性质**：仍保有合并、尾行仍有小计、
    # 工作表未变。真正的「一个字节都没动」由 run_all 的哈希比对负责。
    n_merge_src = len(w.merged_cells.ranges)
    print("    源文件合并 %d 处、行数 %d、尾行 %s" % (n_merge_src, w.max_row,
                                                w.cell(row=w.max_row, column=27).value))
    chk(n_merge_src > 0 and len(ws2.merged_cells.ranges) == 0,
        "源文件保留合并(%d 处)，结果表 0 处" % n_merge_src)
    tail = None
    for r in range(w.max_row, 1, -1):
        if not blank(w.cell(row=r, column=27).value):
            tail = (r, w.cell(row=r, column=27).value)
            break
    chk(tail is not None, "源文件尾行小计仍在（第 %s 行 = %r）"
        % (tail[0] if tail else "?", tail[1] if tail else None))
    chk(wb_src.sheetnames == ['封面', '物料清单'], "源文件工作表未变")
    chk(os.path.abspath(src) != os.path.abspath(dst), "输入输出不是同一个文件")

    # ---------- 汇总 ----------
    print("\n" + "=" * 78)
    print("通过 %d 项，不符 %d 项" % (len(OK), len(NG)))
    if NG:
        print("不符明细：")
        for m in NG:
            print("  -", m)
    print("=" * 78)
    return 1 if NG else 0


if __name__ == "__main__":
    m = sys.argv[3] if len(sys.argv) > 3 else "blank"
    sys.exit(main(sys.argv[1], sys.argv[2], m))
