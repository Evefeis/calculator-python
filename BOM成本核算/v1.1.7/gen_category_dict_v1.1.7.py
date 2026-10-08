# -*- coding: utf-8 -*-
"""
生成「料品编码 -> 成本口径品类」映射表（品类映射-成本口径.xlsx）。

来源表
  SRC  ：260831-11FB20000ZA-20001.xlsx（sheet1「20度电-非加热带消防」）
         表头在第 1 行，C 列 = 料品编码，L 列 = 品类（人工标注 / 上游系统给出）。
         品类是**单层**的：PCBA / 辅材 / 连接器 / 线束 / 结构件 / 铜排 / 包材 / 集成母排 / 消防。
  SRC2 ：260727-FH PLUS EU-系统BOM(1).xlsx —— 只用来**校准**（见下）。

字典设计（三级条目，查找时按「串长从长到短」匹配 —— 最长前缀优先）：
  1. 完整编码条目   —— 化解前缀冲突（5WRPY01 跨 线束 / 集成母排），也用于「手填校准」；
  2. 7 位精确条目   —— 料品编码「-」前整段，如 5STPT04 -> 铜铝排（基本唯一）；
  3. 5 位兜底条目   —— 1 位数字 + 4 位字母，如 1PACA -> PCBA；
                        只在「该 5 位下所有 7 位前缀品类一致」时才写，否则宁可留空。

【校准 260923】差异项以表内分类列为准
  260831 与 260727 是两条产品线，对**同一个 7 位前缀**的口径并不一致
  （例：5STPT02 在 260831 标「辅材」、在 260727 标「结构」）。
  用户拍板「差异项全部按手填为准，以 260727 那版为准」，于是拿 SRC2 里
  表内自带的品类列（US5000 sheet 的「分类」列 / PACK-EU 人工表手填的「品类」列）
  与当前字典逐条比对，把不一致的料号改过来。

  ★ 校准粒度由 CALIBRATE_LEVEL 决定，默认 'code'：
    · 'code'   —— 只改「有分歧的那几个料号」（完整编码条目）。
                  零副作用：别的产品线里同前缀的料号不受影响。
    · 'prefix' —— 整个 7 位前缀都跟手填走。覆盖更广，但**会波及其他产品线**：
                  实测会把 `5STTM01-20001 SLH8000-TO-247MOSFET` 判成「结构」、
                  把 `5STPT03-20032 依必安派特风机` 判成「PCBA」、
                  把 `5PMAS03-00015 胶带` 判成「包材」—— 这些都是别的产品线的料号，
                  只是恰好共用前缀。除非确认「前缀 = 品类」成立，否则别开。

用法：
    D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe gen_category_dict_v1.1.7.py
"""
import collections
import os
import shutil

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

SRC = r"D:\软件\微信文件\xwechat_files\wxid_pclkqxjt42g322_33ee\msg\file\2026-08\260831-11FB20000ZA-20001.xlsx"
SRC2 = r"D:\软件\微信文件\xwechat_files\wxid_pclkqxjt42g322_33ee\msg\file\2026-07\260727-FH PLUS EU-系统BOM(1).xlsx"
DICT_NAME = "品类映射-成本口径.xlsx"

# 校准粒度：'code'（默认，只改有分歧的料号）| 'prefix'（整个前缀跟手填走）
CALIBRATE_LEVEL = "code"

HERE = os.path.dirname(os.path.abspath(__file__))
# 字典落这两个目录（都是目录，main 里再拼文件名）
# ★ 刻意**不往 D:\calculator_python\pythonProject1（.py 同目录）放** ——
#   查找优先级里 .py 同目录排在「_品类映射」之前，放那里会让用户改了
#   _品类映射 那份却不生效。打包要用的副本由打包命令的 --add-data 直接从 _品类映射 取。
OUTS = [
    HERE,                                        # 过程目录留档
    r"D:\工作\成本核算-脚本版\_品类映射",        # 这台机器长期维护的位置（用户直接改这里）
]

# sheet2「成本分析」的固定品类与次序 —— 总览 sheet 就照这个顺序输出
FIXED_CATEGORIES = ["PCBA", "包材", "电气", "电芯", "辅材", "结构",
                    "连接器", "铜铝排", "线束", "消防", "集成母排"]
# 分类表里的叫法 -> 成本分析表里的叫法
NAME_ALIAS = {"结构件": "结构", "铜排": "铜铝排", "电池": "电芯"}

# 表内自带品类列的列名（ERP 的 13 列模板叫「分类」，人工维护表叫「品类」）
INLINE_CATEGORY_HEADERS = ("品类", "分类", "料品分类", "物料分类")
CODE_HEADER_KEYWORDS = ("物料编码", "料品编码", "物料代码", "料号")

# ---------------------------------------------------------------------------
# 前缀级覆盖表（只在 CALIBRATE_LEVEL == 'prefix' 时生效）
#   7 位前缀 -> (品类, 来源标记)
#   来源 A = 260727 US5000 sheet 的「分类」列；B = PACK-EU 人工表手填的「品类」列
#   A+B    = 两处一致
# ---------------------------------------------------------------------------
OVERRIDE_PREFIX = {
    "5STPT02": ("结构", "A+B"),   # 极耳支架 / 高压支座 / 高压保护盖
    "5STPT03": ("PCBA", "A"),     # 采样镍片
    "5STPT01": ("辅材", "A+B"),   # 绝缘片 / 模组前后压条
    "5STAS05": ("结构", "B"),     # 吸塑盖 / 端绝缘板
    "5PMPA06": ("包材", "A"),     # 质保卡
    "5PMPA07": ("包材", "A+B"),   # 产品标签 / 规格标签 / 垃圾箱标识
    "5PMPA08": ("包材", "A"),     # 说明书 / 装箱清单
    "5PMAS02": ("包材", "B"),     # 干燥剂
    "5STTM01": ("结构", "A"),     # US5000 散热器        ← 以下 7 个前缀在 260831
    "5STTM02": ("辅材", "A"),     # 导热硅胶垫                里根本没有规则，属纯新增
    "AESTP03": ("辅材", "A"),     # 透明胶带
    "5STFA04": ("辅材", "A"),     # 方形卡扣浮动螺母-M6
    "4CACL01": ("电芯", "B"),     # 磷酸铁锂电芯（成本大头，原先未匹配）
    "3SYEE02": ("电气", "B"),     # 熔断器
    "5STPA01": ("结构", "B"),     # BMU 固定支架
}
# 前缀级模式下的「完整编码例外」（同前缀下个别料号不同类）
OVERRIDE_CODE_PREFIX_MODE = {
    "5STPT03-20081": ("结构", "B"),   # 把手：同前缀其余是 PCBA
}
SOURCE_LABEL = {
    "A": "260727 US5000「分类」列",
    "B": "260727 人工表手填「品类」",
    "A+B": "260727 US5000「分类」列 + 人工表手填（两处一致）",
}


def norm_cat(val):
    """归一成固定 11 类之一；认不出来返回 None。"""
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    s = NAME_ALIAS.get(s, s)
    return s if s in FIXED_CATEGORIES else None


def last_data_row(ws, hard_cap=200000):
    """真实有内容的最后一行（有些 sheet 的维度被格式撑到 1048576）。"""
    last = 0
    try:
        for (r, _c), cell in ws._cells.items():
            if cell.value is not None and r > last:
                last = r
    except Exception:
        last = 0
    if not last:
        last = ws.max_row or 1
    return max(1, min(int(last), hard_cap))


def read_pairs(path):
    """读 260831 的 (料品编码, 品类)；品类为空的行（成品/半成品/模组/电芯）单独返回。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    pairs, blanks = [], []
    for r in range(2, last_data_row(ws) + 1):
        code = ws.cell(row=r, column=3).value
        cat = ws.cell(row=r, column=12).value
        if code is None:
            continue
        code = str(code).strip()
        cat = ("" if cat is None else str(cat).strip())
        if not code or code == "合计":
            continue
        if cat:
            pairs.append((code, cat))
        else:
            blanks.append((code, str(ws.cell(row=r, column=5).value or "").strip()))
    wb.close()
    return pairs, blanks


def read_inline_categories(path):
    """读 SRC2 里**所有** sheet 的表内品类列。

    返回 ({料品编码: {"手填": Counter, "ERP分类": Counter}}, per_sheet)。
    两个来源分开放，是因为同一个料号在两处可能不一致（实测 2 例），
    这时按用户口径「以手填为准」取人工表那一份。

    来源判定跟着列名走：人工维护表把这一列叫「品类」（工程师手填），
    ERP 导出的 13 列模板叫「分类」。
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    got = collections.defaultdict(lambda: {"手填": collections.Counter(),
                                           "ERP分类": collections.Counter()})
    per_sheet = []
    for name in wb.sheetnames:
        ws = wb[name]
        max_col = max(1, min(ws.max_column or 1, 80))
        hrow = cat_col = code_col = cat_head = None
        for r in range(1, 8):
            c_cat = c_code = c_head = None
            for c in range(1, max_col + 1):
                v = ws.cell(row=r, column=c).value
                if v is None:
                    continue
                s = str(v).strip().replace("\n", "")
                if c_cat is None and s in INLINE_CATEGORY_HEADERS:
                    c_cat, c_head = c, s
                if c_code is None and any(k in s for k in CODE_HEADER_KEYWORDS):
                    c_code = c
            if c_cat and c_code:
                hrow, cat_col, code_col, cat_head = r, c_cat, c_code, c_head
                break
        if hrow is None:
            continue
        src = "手填" if cat_head == "品类" else "ERP分类"
        n = 0
        for r in range(hrow + 1, last_data_row(ws) + 1):
            code = ws.cell(row=r, column=code_col).value
            cat = norm_cat(ws.cell(row=r, column=cat_col).value)
            if code is None or not cat:
                continue
            code = str(code).strip()
            if not code or code == "合计":
                continue
            got[code][src][cat] += 1
            n += 1
        per_sheet.append((name, hrow, cat_col, code_col, n, src))
    wb.close()
    return got, per_sheet


def pick_inline(rec):
    """一个料号的表内品类：手填优先，其次 ERP 分类列；同来源内取多数。"""
    for src in ("手填", "ERP分类"):
        cnt = rec.get(src) or {}
        if cnt:
            cat, n = collections.Counter(cnt).most_common(1)[0]
            return cat, f"表内{src} {cat}×{n}"
    return None, ""


def build_entries(pairs):
    """生成 (前缀, 品类, 条目类型, 备注) 列表。"""
    by7 = collections.defaultdict(collections.Counter)
    for code, cat in pairs:
        by7[code.split("-")[0]][cat] += 1

    entries = []
    conflict_prefixes = []
    for pre7 in sorted(by7):
        cnt = by7[pre7]
        if len(cnt) == 1:
            cat = next(iter(cnt))
            entries.append((pre7, cat, "7位精确", ""))
        else:
            # 同一 7 位前缀落在多个品类 -> 7 位只能取多数派，另加完整编码特例兜精确
            main, main_n = cnt.most_common(1)[0]
            conflict_prefixes.append((pre7, dict(cnt)))
            detail = "、".join(f"{c}({n})" for c, n in cnt.most_common())
            entries.append((pre7, main, "7位多数派",
                            f"该前缀下混有多个品类：{detail}；少数派见下面的完整编码条目"))
            for code, cat in pairs:
                if code.split("-")[0] == pre7 and cat != main:
                    entries.append((code, cat, "完整编码",
                                    f"从「{pre7}·{main}」里挑出来的例外"))

    # 5 位兜底：该 5 位下所有 7 位前缀品类一致时才写
    by5 = collections.defaultdict(set)
    for code, cat in pairs:
        by5[code[:5]].add(cat)
    added = 0
    for pre5 in sorted(by5):
        cats = by5[pre5]
        if len(cats) == 1 and pre5 not in {e[0] for e in entries}:
            entries.append((pre5, next(iter(cats)), "5位兜底",
                            "该 5 位下所有三级段都是这个品类；三级段更新时用它兜住"))
            added += 1

    order = {"完整编码": 0, "7位精确": 1, "7位多数派": 2, "5位兜底": 3}
    entries.sort(key=lambda e: (order[e[2]], e[0]))
    return entries, conflict_prefixes, added


def lookup(entries, code):
    """最长前缀匹配（与主程序同口径）。"""
    c = str(code or "").strip().upper()
    if not c:
        return None
    for e in sorted(entries, key=lambda x: -len(x[0])):
        if c.startswith(e[0].upper()):
            return NAME_ALIAS.get(e[1], e[1])
    return None


def apply_prefix_overrides(pairs):
    """前缀级校准：直接把 pairs 里命中前缀的品类改写（7 位/5 位条目会跟着重算）。"""
    out, log = [], []
    for code, cat in pairs:
        pre7 = code.split("-")[0].upper()
        new, src = cat, ""
        if code.upper() in OVERRIDE_CODE_PREFIX_MODE:
            new, src = OVERRIDE_CODE_PREFIX_MODE[code.upper()]
        elif pre7 in OVERRIDE_PREFIX:
            new, src = OVERRIDE_PREFIX[pre7]
        if new != cat:
            log.append((code, cat or "(空)", new, SOURCE_LABEL.get(src, src)))
        out.append((code, new))
    return out, log


def calibrate_by_code(entries, got):
    """料号级校准：只挑出「表内品类与当前字典不一致」的料号。

    返回 (overrides{料号: 品类}, log[(料号, 原品类, 校准后, 依据)])。
    """
    overrides, log = {}, []
    for code in sorted(got):
        cat, why = pick_inline(got[code])
        if not cat:
            continue
        cur = lookup(entries, code)
        if cur == cat:
            continue
        overrides[code] = cat
        log.append((code, cur or "(未匹配)", cat, why))
    return overrides, log


def write_dict(entries, out_path, src_pairs, blanks, fix_log, level):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "品类映射"

    ws["A1"] = "成本口径品类映射"
    ws.merge_cells("A1:D1")
    ws["A1"].font = Font(name="微软雅黑", size=13, bold=True, color="1E293B")
    ws.row_dimensions[1].height = 26
    ws["A2"] = (f"来源：{os.path.basename(SRC)}（{len(src_pairs)} 行带品类标注）     "
                f"查找规则：料品编码按「串长从长到短」匹配，命中即止（最长前缀优先）     "
                f"校准 260923（{level} 粒度）：差异项以 260727 表内分类列为准，{len(fix_log)} 条已改写")
    ws.merge_cells("A2:D2")
    ws["A2"].font = Font(name="微软雅黑", size=9, color="64748B")

    head = ["料品编码前缀", "品类", "条目类型", "备注"]
    thin = Side(style="thin", color="BFC9D6")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    for ci, name in enumerate(head, 1):
        c = ws.cell(row=3, column=ci, value=name)
        c.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color="0066CC")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = box
    ws.row_dimensions[3].height = 22

    type_fill = {
        "完整编码": PatternFill("solid", start_color="FDE7E9"),
        "7位精确": None,
        "7位多数派": PatternFill("solid", start_color="FFF4D6"),
        "手填校准": PatternFill("solid", start_color="DCFCE7"),
        "校准新增": PatternFill("solid", start_color="DCFCE7"),
        "5位兜底": PatternFill("solid", start_color="EAF1FB"),
    }
    r = 4
    for pre, cat, typ, note in entries:
        for ci, val in enumerate((pre, cat, typ, note), 1):
            c = ws.cell(row=r, column=ci, value=val)
            c.font = Font(name="微软雅黑", size=10, color="1E293B")
            c.border = box
            c.alignment = Alignment(horizontal="left", vertical="center")
            if type_fill.get(typ):
                c.fill = type_fill[typ]
        r += 1

    # 固定品类清单
    r += 1
    ws.cell(row=r, column=1, value="成本分析表的固定品类与次序（总览 sheet 照此输出）：").font = \
        Font(name="微软雅黑", size=10, bold=True, color="475569")
    r += 1
    ws.cell(row=r, column=1, value=" → ".join(FIXED_CATEGORIES)).font = \
        Font(name="微软雅黑", size=10, color="1E293B")

    # 品类为空的料品
    r += 2
    ws.cell(row=r, column=1, value="品类为空的料品（成品 / 半成品 / 模组 / 电芯，共 %d 行）：" % len(blanks)).font = \
        Font(name="微软雅黑", size=10, bold=True, color="475569")
    r += 1
    for code, name in blanks:
        ws.cell(row=r, column=1, value=f"{code}  {name}").font = Font(name="微软雅黑", size=9, color="64748B")
        r += 1

    # 校准记录
    r += 2
    ws.cell(row=r, column=1,
            value="【校准 260923】差异项以 260727 表内分类列为准：").font = \
        Font(name="微软雅黑", size=10, bold=True, color="B45309")
    r += 1
    ws.cell(row=r, column=1, value=(
        "依据 260727-FH PLUS EU-系统BOM(1).xlsx 里表内自带的品类列："
        "US5000 sheet 的「分类」列（ERP 导出）+ PACK-EU 人工表手填的「品类」列。"
        "只影响「表里没有品类列」的文件；260831 / 260727 这类自带品类列的文件走"
        "主程序的「表内分类列优先」，不受本表影响。"
    )).font = Font(name="微软雅黑", size=9, color="64748B")
    r += 2
    for ci, h in enumerate(["料品编码", "原品类", "校准后", "依据"], 1):
        c = ws.cell(row=r, column=ci, value=h)
        c.font = Font(name="微软雅黑", size=9, bold=True, color="92400E")
        c.fill = PatternFill("solid", start_color="FEF3C7")
    r += 1
    for code, old, new, src in fix_log:
        ws.cell(row=r, column=1, value=code).font = Font(name="Consolas", size=9, color="1E293B")
        ws.cell(row=r, column=2, value=old).font = Font(name="微软雅黑", size=9, color="64748B")
        ws.cell(row=r, column=3, value=new).font = Font(name="微软雅黑", size=9, color="B45309")
        ws.cell(row=r, column=4, value=src).font = Font(name="微软雅黑", size=9, color="64748B")
        r += 1

    for col, w in (("A", 24), ("B", 12), ("C", 13), ("D", 70)):
        ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = ws.cell(row=4, column=1)

    wb.save(out_path)
    wb.close()
    return out_path


def main():
    print("主来源:", SRC)
    pairs, blanks = read_pairs(SRC)
    print("带品类标注的行:", len(pairs), " 品类为空的行:", len(blanks))

    print("\n校准来源:", SRC2)
    got, per_sheet = read_inline_categories(SRC2)
    print("读到自带品类列的 sheet:", len(per_sheet), "/ 料号数:", len(got))
    for name, hr, cc, kc, n, src in per_sheet:
        if n:
            print(f"   {name[:44]:<46} 表头行={hr} 品类列={cc} 编码列={kc}  {n} 行（来源={src}）")

    added_code = added_pre = 0
    if CALIBRATE_LEVEL == "prefix":
        pairs, fix_log = apply_prefix_overrides(pairs)
        print(f"\n【前缀级校准】改写 {len(fix_log)} 行")
        entries, conflicts, added5 = build_entries(pairs)
        have = {e[0] for e in entries}
        for code, (cat, src) in sorted(OVERRIDE_CODE_PREFIX_MODE.items()):
            if code in have:
                continue
            entries.append((code, cat, "手填校准",
                            f"校准 260923：{SOURCE_LABEL.get(src, src)} = {cat}"))
            added_code += 1
        src_pre = {c.split("-")[0].upper() for c, _ in pairs}
        for pre, (cat, src) in sorted(OVERRIDE_PREFIX.items()):
            if pre not in src_pre and pre not in have:
                entries.append((pre, cat, "校准新增",
                                f"校准 260923：{SOURCE_LABEL.get(src, src)} = {cat}；"
                                f"{os.path.basename(SRC)} 源表里没有此前缀"))
                added_pre += 1
    else:
        entries, conflicts, added5 = build_entries(pairs)
        overrides, fix_log = calibrate_by_code(entries, got)
        print(f"\n【料号级校准】与当前字典不一致的料号 {len(overrides)} 个")
        for code, old, new, src in fix_log:
            print(f"   {code:<20} {old:<8} -> {new:<6} ({src})")
        have = {e[0] for e in entries}
        for code, cat in sorted(overrides.items()):
            if code in have:
                continue
            old = lookup(entries, code) or "(未匹配)"
            entries.append((code, cat, "手填校准",
                            f"校准 260923：260727 表内品类 = {cat}（原字典判 {old}）"))
            added_code += 1

    order = {"完整编码": 0, "手填校准": 1, "7位精确": 2, "7位多数派": 3, "校准新增": 4, "5位兜底": 5}
    entries.sort(key=lambda e: (order.get(e[2], 9), e[0]))

    print()
    print("字典条目数:", len(entries),
          "（5 位兜底 %d 条 / 手填校准 %d 条 / 纯新增前缀 %d 条）"
          % (added5, added_code, added_pre))
    print("存在前缀冲突的 7 位前缀:", len(conflicts))
    for pre, d in conflicts:
        print("   ", pre, d)

    first = write_dict(entries, os.path.join(OUTS[0], DICT_NAME), pairs, blanks,
                       fix_log, CALIBRATE_LEVEL)
    print()
    for d in OUTS:
        os.makedirs(d, exist_ok=True)
        dst = os.path.join(d, DICT_NAME)
        if os.path.abspath(dst) != os.path.abspath(first):
            shutil.copy2(first, dst)
        print("已写出: %-70s %d 字节" % (dst, os.path.getsize(dst)))


if __name__ == "__main__":
    main()
