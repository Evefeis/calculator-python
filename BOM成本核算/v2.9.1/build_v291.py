# -*- coding: utf-8 -*-
"""生成 account_v2.9.1.py —— 把 v1.1.7 的「标准 BOM 分析报表」能力合并进 v2.9.0。

合并原则（用户拍板）：
  · 基座 = account_v2.9.0.py（保住手工 BOM + 缩进式自动展平 + 多 sheet + 价格库）
  · 移植 = account_v1.1.7.py 的 6 类分析能力，全部**挂在标准 BOM 路径**
           （品类字典 / 品类列 + 下拉 / PCBA 标色 / 容量与单 WH 成本 / 总览 sheet / 未分类清单）
  · 不动 = 手工 BOM 路径、展平逻辑、UI 骨架、拖放

用法：<venv-python> build_v291.py
产出：D:\\calculator_python\\pythonProject1\\account_v2.9.1.py
"""
import io
import os
import sys

PROJ = r"D:\calculator_python\pythonProject1"
SRC_290 = os.path.join(PROJ, "account_v2.9.0.py")
SRC_117 = os.path.join(PROJ, "account_v1.1.7.py")
OUT = os.path.join(PROJ, "account_v2.9.1.py")


def read_text(path):
    with io.open(path, "r", encoding="utf-8", newline="") as f:
        return f.read()


def norm(text):
    """统一成 LF，便于与脚本里写的锚点逐字匹配。"""
    return text.replace("\r\n", "\n")


def slice_lines(lines, a, b):
    """1-based 闭区间取原文（含内部空行）。"""
    return "\n".join(lines[a - 1:b]) + "\n"


# ----------------------------------------------------------------- 读源
t290 = norm(read_text(SRC_290))
L117 = norm(read_text(SRC_117)).split("\n")

# ----------------------------------------------------------------- 1. 版本头
NEW_DOC = '''"""BOM 成本核算工作台 v2.9.1

v2.9.1 更新（合并 v1.1.7 的「标准 BOM 分析报表」能力）：
  【背景】两条线能力互斥 —— v2.9.0 有手工 BOM 与自动展平，却没有品类/总览；
    v1.1.7 专做标准 BOM，却有整套分析报表。本版把 v1.1.7 的那套挂到标准 BOM 路径上。
  【总览 sheet】新增一张「总览」：按成本口径 11 类汇总金额，并给出容量与单 WH 成本
    · 主表金额写成 SUMIF 活公式（引用数据表「品类」列 /「价税合计」列），
      在数据表里改一个品类，总览金额立刻联动，不用重跑
    · 底部给 wh成本 / 容量 两行；匹配不到品类的行单列「未分类清单」
    · 只在有异常时才输出提示块（字典没找到 / 没识别到电芯 / 电芯规格缺电压容量）
  【品类列】自动输出「品类」列并带 Excel 下拉（固定 11 类），人工复核直接选、不用手打
    · 取值三级优先：数据表自带品类列 > 表内值归一 > 品类字典最长前缀匹配 > 未分类
    · 源表本来就有品类列（ERP「分类」/人工表「品类」）时就地补齐，不另起一列
    · 新建列的字体/边框/对齐照抄左邻列，表头底纹一并抄，黄橙成本高亮不带过去
  【品类字典】读「品类映射-成本口径.xlsx」（sheet「品类映射」，表头第 3 行）
    · 查找顺序：cleaner_config.json 的 category_dict_path > 程序同目录 > 长期维护位置
      > 桌面 > 程序同目录的 _品类映射 > 打包内置副本（最后兜底）
    · 用户往字典里加行即可扩充品类，加完立刻生效，不用改代码
  【PCBA 标色】PCBA 本体行及其全部下级的「料品编码」「料品名称」涂浅蓝 BDD7EE
    · 只涂这两列：价格列上已有黄（取用替代料）/ 橙（整组无值）成本高亮，涂上去会盖掉
    · 顶层成品本身就是 PCBA 时不涂（它的全部下级就是整张表，涂了没有区分度）
  【容量 / 单 WH 成本】电芯行按「电压 × 容量Ah × 颗数」累加；只走「标准」路径
    （替代半成品相当于标准的备份，不参与容量计算）
  【列口径回到 12 列】删除名单去掉「采购时间」「币种」，改为删除「生效日期」
    —— 与 v1.1.6 / v1.1.7 的交付口径一致（采购时间替代了生效日期）
  【价税合计保留成本高亮】v2.9.0 把价税合计改成公式后，顺手把这两列的底色一起
    清成 NO_FILL —— 结果「取用替代料」行的黄底被自家公式擦掉，而同组标准行
    （没有公式）的黄底还留着，一黄一白看着像没取到价。v1.1.7 里价税合计是
    静态值 + 黄底、两个单元格都亮。本版只在「本行没有黄/橙高亮」时才清底色，
    把 v1.1.7 的观感还原回来（含税单价/价税合计 双双标黄）。
  【未纳入本版】v1.1.7 的独立入口 clean_single_excel / --selftest 未移植：
    本版走 process_excel_auto 的多 sheet 流程，自检请用「工具源码」里的 v1.1.7

v2.9.0 更新：
'''

# ----------------------------------------------------------------- 2. 依赖
OLD_IMPORTS = """import openpyxl
from openpyxl.styles import PatternFill, Alignment, Font
from openpyxl.utils import get_column_letter
from PIL import Image, ImageTk
"""
NEW_IMPORTS = """import openpyxl
from collections import OrderedDict
from copy import copy
import datetime
from openpyxl.styles import PatternFill, Alignment, Font, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation
from PIL import Image, ImageTk
"""

# ----------------------------------------------------------------- 3. is_pcba_part
NEW_PCBA = '''def is_pcba_part(code_val, name_val) -> bool:
    """
    判断是否为 PCBA 物料（【v2.9.1 移植自 v1.1.6】用于给 PCBA 及其下属物料做颜色标注）。

    判定口径（与真实报表核对过，22 份报表共 53 个 PCBA 行，两条口径完全一致）：
      - 料品编码含 PCBA（真实数据里都是 2PCBA01-xxxxx 这种以 2PCBA 开头的编码）
      - 或 料品名称含 PCBA（真实数据里名称就是 "PCBA"）
    只认编码与名称两列，不看规格 —— 避免规格里偶然出现 PCBA 字样造成误标。
    """
    code = str(code_val or "").strip().upper()
    name = str(name_val or "").strip().upper()
    return ("PCBA" in code) or ("PCBA" in name)


def get_subordinate_rows(start_row, max_row, level_map):'''

# ----------------------------------------------------------------- 4. v1.1.7 大块
B_DICT = slice_lines(L117, 351, 561)      # 品类字典常量 + 7 个字典函数 + 表内列归一
B_CAP = slice_lines(L117, 563, 732)       # 电芯识别 / 规格解析 / compute_capacity
B_FINDCOL = slice_lines(L117, 735, 739)   # _find_col
B_LASTROW = slice_lines(L117, 138, 159)   # sheet_real_last_row
B_HEADER = slice_lines(L117, 1073, 1104)  # 数据表识别（表头行不写死第 38 行）
B_OVERVIEW = slice_lines(L117, 742, 1070)  # build_overview_sheet

NEW_FORMULA_HELPER = '''# ---- 公式格求值：本程序把「价税合计」写成 `=数量*单价` / `=单价` 两种形状 ----
# openpyxl 不算公式，而这些结果文件刚生成、Excel 从没打开过 → 公式没有缓存值，
# `data_only=True` 读出来全是 None。所以这里只解析「本程序自己会写出的那两种形状」，
# 其余（SUMIF 之类）一律返回 None、由调用方按 0 处理 —— 绝不假装会算 Excel 公式。
_FORMULA_SIMPLE = re.compile(r"^=\\s*([A-Za-z]{1,3})(\\d+)\\s*(?:\\*\\s*([A-Za-z]{1,3})(\\d+)\\s*)?$")


def _cell_numeric(ws, row, col, _depth=0):
    """取单元格的数值；遇到 `=K2` / `=E2*K2` 这种本程序写出的公式时当场求值。"""
    if col is None or _depth > 3:
        return None
    v = ws.cell(row=row, column=col).value
    n = parse_number(v)
    if n is not None:
        return n
    m = _FORMULA_SIMPLE.match(str(v or "").strip())
    if not m:
        return None
    try:
        a = _cell_numeric(ws, int(m.group(2)),
                          column_index_from_string(m.group(1).upper()), _depth + 1)
        if m.group(3):
            b = _cell_numeric(ws, int(m.group(4)),
                              column_index_from_string(m.group(3).upper()), _depth + 1)
            if a is None or b is None:
                return None
            return a * b
        return a
    except Exception:
        return None


'''

OVERVIEW_OLD_SIG = '''def build_overview_sheet(wb, data_ws, category_map, source_name="", generated_at=None,
                         capacity_override=None, inline_categories=None, use_formulas=True):'''
OVERVIEW_NEW_SIG = '''def build_overview_sheet(wb, data_ws, category_map, source_name="", generated_at=None,
                         capacity_override=None, inline_categories=None, use_formulas=True,
                         sheet_title="总览"):'''

OVERVIEW_OLD_TITLE = '''    sheet_title = "总览"
    if sheet_title in wb.sheetnames:'''
OVERVIEW_NEW_TITLE = '''    if sheet_title in wb.sheetnames:'''

OVERVIEW_OLD_AMT = '''        amt = parse_number(data_ws.cell(row=r, column=amount_col).value) or 0.0'''
OVERVIEW_NEW_AMT = '''        amt = _cell_numeric(data_ws, r, amount_col) or 0.0'''

NEW_BLOCK_HEADER = '''# ================= 品类字典 / 容量 / 总览 sheet（v2.9.1 移植自 v1.1.7） =================
#
# 这一整块都是从 account_v1.1.7.py 原样搬过来的「标准 BOM 分析报表」能力，
# 只在标准 BOM 路径（clean_sheet_system_bom）里被调用，手工 BOM 路径完全不受影响。
# 原注释里的 v1.1.5 / v1.1.6 / v1.1.7 字样是这条能力自己的演进史，保留以便追溯。
#
'''

# ----------------------------------------------------------------- 5. 标准 BOM 清洗：列口径
DELETE_OLD = '''    header_before = [str(ws.cell(row=1, column=c).value or "").strip()
                     for c in range(1, ws.max_column + 1)]
    target_headers_to_delete = {
        "子项项次", "类型", "成品编码", "替代类型", "是否生效",
        "失效日期", "采购时间", "币种", "未税单价", "平均含税单价", "平均未税单价",
        "平均未税合计", "平均单价选取时间"
    }
    if "标准用量" in header_before and "实际用量" in header_before:
        target_headers_to_delete.add("标准用量")
        _log("  · 检测到标准用量和实际用量同时存在，删除标准用量列")

    cols_to_delete_idx = []
    for c in range(1, ws.max_column + 1):
        h_val = str(ws.cell(row=1, column=c).value or "").strip()
        if h_val in target_headers_to_delete:
            cols_to_delete_idx.append(c)
    for col_idx in sorted(cols_to_delete_idx, reverse=True):
        ws.delete_cols(col_idx, 1)
'''

DELETE_NEW = '''    header_before = [str(ws.cell(row=1, column=c).value or "").strip()
                     for c in range(1, ws.max_column + 1)]
    # ★ v2.9.1（回到 v1.1.6 / v1.1.7 的交付口径）：
    #   保留「采购时间」（原表里它就是最近一次采购时间）与「币种」，改为删除「生效日期」。
    target_headers_to_delete = {
        "子项项次", "类型", "成品编码", "替代类型", "是否生效",
        "生效日期", "失效日期", "未税单价", "平均含税单价", "平均未税单价",
        "平均未税合计", "平均单价选取时间"
    }
    # 「标准用量 / 基本用量」是相对直接父件的口径，只在「实际用量」也在时才删 ——
    # 否则会把这张表唯一的数量列删掉，价税合计就没法按 数量 × 单价 算。
    if "实际用量" in header_before or "实际耗用" in header_before:
        target_headers_to_delete.update({"标准用量", "基本用量"})
        _log("  · 检测到实际用量，删除标准用量 / 基本用量列")

    cols_to_delete_idx = []
    for c in range(1, ws.max_column + 1):
        h_val = str(ws.cell(row=1, column=c).value or "").strip()
        if "实际用量" in h_val or "实际耗用" in h_val:
            continue                      # 绝不误伤「实际用量」
        if h_val in target_headers_to_delete:
            cols_to_delete_idx.append(c)
    for col_idx in sorted(cols_to_delete_idx, reverse=True):
        ws.delete_cols(col_idx, 1)
'''

# ----------------------------------------------------------------- 6. 6.5 读表内品类列
STEP65_OLD = '''    if max_row < 2:
        return

    price_let = get_column_letter(price_col)
'''

STEP65_NEW = '''    if max_row < 2:
        return

    # 6.5 【v2.9.1 移植自 v1.1.7】把表内自带的品类列读成 {料品编码: 品类}
    #     ERP 的 13 列模板叫「分类」，人工维护的 BOM 表叫「品类」（工程师手填）。
    #     总览汇总时它优先于品类映射表 —— 见 build_overview_sheet 的 inline_categories。
    #     不删这一列：它是有用信息，删了反而看不出来源。
    inline_categories = {}
    inline_cat_col = find_inline_category_col(header)
    if inline_cat_col:
        for _r in range(2, max_row + 1):
            _code = ws.cell(row=_r, column=code_col).value
            if _code is None:
                continue
            _cat = normalize_category(ws.cell(row=_r, column=inline_cat_col).value)
            if _cat:
                inline_categories.setdefault(str(_code).strip(), _cat)
        if inline_categories:
            _log(f"  · 检测到表内品类列「{header[inline_cat_col - 1]}」，"
                 f"{len(inline_categories)} 个料品带品类（将优先于品类映射表）")

    price_let = get_column_letter(price_col)
'''

# ----------------------------------------------------------------- 7. 10.9 / 10.95 / 11.2
TAIL_OLD = '''    sum_row = max_row + 1
    amount_col_letter = get_column_letter(amount_col)
    ws.cell(row=sum_row, column=type_col).value = "合计"
    ws.cell(row=sum_row, column=amount_col).value = \\
        f"=SUM({amount_col_letter}2:{amount_col_letter}{max_row})"
    auto_fit_sheet(ws)
'''

TAIL_NEW = '''    # 10.9 【v2.9.1 移植自 v1.1.6】PCBA 及其下属物料颜色标注
    #      一块 PCBA 的成本是它下面一堆料件累加出来的，核查时要能一眼圈出「这块板子一共涉及哪些物料」，
    #      所以把 PCBA 本体行 + 其全部下级行的「料品编码」「料品名称」涂浅蓝。
    #      只涂这两列：含税单价 / 价税合计 上已有黄（取用替代料）橙（整组无值）成本高亮，涂上去会盖掉。
    #      例外：PCBA 本身就是这份 BOM 的顶层成品（第 1 行数据行，整份就是一块板子）时不涂 ——
    #            它的「全部下级」就是整张表，涂了等于全表变蓝、没有区分度。表内更深的 PCBA 照旧标注。
    pcba_fill = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
    pcba_rows = set()
    for r in range(2, max_row + 1):
        if not is_pcba_part(ws.cell(row=r, column=code_col).value,
                            ws.cell(row=r, column=name_col).value):
            continue
        if r == 2:
            continue
        pcba_rows.add(r)
        pcba_rows.update(get_subordinate_rows(r, max_row, level_map))
    for r in sorted(pcba_rows):
        ws.cell(row=r, column=code_col).fill = pcba_fill
        ws.cell(row=r, column=name_col).fill = pcba_fill

    # 10.95 【v2.9.1 移植自 v1.1.7】自动输出「品类」列 + 下拉可选
    #       目的：以前品类要靠人工在源表里填；现在程序按规则自己算一列写出来，
    #             并且做成下拉（Excel 数据验证），人工复核时直接选、不用手打，
    #             避免把「辅材」打成「辅材 」这类脏值让总览漏统计。
    #       取值顺序与总览一致：表内自带品类列（inline_categories） > 品类映射表前缀匹配。
    #       源表本来就有品类列时不搬家，就地补齐空值；没有就在末尾追加一列。
    #       新建列没有源表样式（没框线、字体也对不上），样式统一放到第 11.2 步照抄左邻列。
    category_entries = load_category_dict()
    category_col = find_inline_category_col(header)
    cat_col_created = category_col is None
    if cat_col_created:
        category_col = ws.max_column + 1
        ws.cell(row=1, column=category_col).value = CATEGORY_COL_HEADER
    cat_col_letter = get_column_letter(category_col)
    header = [str(ws.cell(row=1, column=c).value or "").strip()
              for c in range(1, ws.max_column + 1)]
    n_cat_written = 0
    for r in range(2, max_row + 1):
        code_val = ws.cell(row=r, column=code_col).value
        if code_val is None:
            continue
        code_s = str(code_val).strip()
        cat = inline_categories.get(code_s) or lookup_category(category_entries, code_s)
        if not cat:
            continue
        ws.cell(row=r, column=category_col).value = cat
        n_cat_written += 1
    try:
        dv = DataValidation(type="list",
                            formula1='"%s"' % ",".join(CATEGORY_FIXED_ORDER),
                            allow_blank=True, showDropDown=False)
        dv.promptTitle = "选择品类"
        dv.prompt = ("从下拉里选固定 11 类之一；改完这里，"
                     "「总览」sheet 的金额会自动跟着更新")
        dv.errorTitle = "品类不在清单里"
        dv.error = "只能选：%s" % " / ".join(CATEGORY_FIXED_ORDER)
        ws.add_data_validation(dv)
        dv.add(f"{cat_col_letter}2:{cat_col_letter}{max_row}")
    except Exception:
        pass          # 下拉只是便利功能，失败不影响数据表本身
    _log(f"  · 已写出「{CATEGORY_COL_HEADER}」列 {n_cat_written} 行"
         f"{'（新建列）' if cat_col_created else '（沿用源表列）'}")

    sum_row = max_row + 1
    amount_col_letter = get_column_letter(amount_col)
    ws.cell(row=sum_row, column=type_col).value = "合计"
    ws.cell(row=sum_row, column=amount_col).value = \\
        f"=SUM({amount_col_letter}2:{amount_col_letter}{max_row})"
    auto_fit_sheet(ws)

    # 11.2 【v2.9.1 移植自 v1.1.7】给自动新建的「品类」列补齐表格样式
    #      新建的列在源表里并不存在，不带任何样式 —— 表现是「没有框线、字体也对不上」，
    #      跟左边 12 列摆在一起很扎眼。
    #      做法：把**左邻列**（源表最后一列）的字体 / 边框 / 对齐照抄过来，这样无论源表用
    #            Calibri 还是微软雅黑、细线还是双线，新列都自动跟它一致，不必写死样式。
    #      只抄这三项 + 表头底纹，不抄价格列上的黄/橙成本高亮，也不抄数字格式 ——
    #            价格列带黄色（取用替代料）/ 橙色（整组无值）高亮，品类是文本，
    #            抄过来会变成花斑，还会把金额的显示格式串进来。
    #      为什么放在这里而不是第 10.95 步：auto_fit_sheet 会把全表对齐重刷一遍，
    #            提前设好的对齐会被它盖掉，抄到的也不是源表真实样式。
    #      源表本来就带品类列时整段跳过 —— 它有自己的样式。
    if cat_col_created:
        ref_col = category_col - 1 if category_col > 1 else category_col + 1
        cost_hl = {"00FFFF00", "FFFF00", "00FFA500", "FFA500"}    # 黄 / 橙 成本高亮
        for r in range(1, sum_row + 1):
            src = ws.cell(row=r, column=ref_col)
            dst = ws.cell(row=r, column=category_col)
            dst.font = copy(src.font)
            dst.border = copy(src.border)
            dst.alignment = copy(src.alignment)
            dst.number_format = "General"
            fill = src.fill
            fg = fill.start_color.rgb if (fill and fill.fill_type) else None
            if r != 1 and fg in cost_hl:
                dst.fill = PatternFill(fill_type=None)     # 成本高亮不带进新列
            else:
                dst.fill = copy(fill)                      # 表头底纹 / 源表斑马纹照抄

    # 把总览需要的东西回给 process_excel_auto（总览要动 wb，不在本函数职责内）
    return dict(category_entries=category_entries,
                inline_categories=inline_categories,
                category_col=category_col,
                cat_col_created=cat_col_created,
                n_cat_written=n_cat_written)
'''

# ----------------------------------------------------------------- 8. process_excel_auto
PROC_SIG_OLD = '''def process_excel_auto(file_path: str, output_path: str, selected_sheets: list = None,
                       multi_dbs: list = None, sheet_col_map: dict = None,
                       keep_all_prices: bool = False, keep_lowest: bool = False):'''
PROC_SIG_NEW = '''def process_excel_auto(file_path: str, output_path: str, selected_sheets: list = None,
                       multi_dbs: list = None, sheet_col_map: dict = None,
                       keep_all_prices: bool = False, keep_lowest: bool = False,
                       make_summary: bool = False):'''

PROC_LOOP_OLD = '''    for s_name in target_sheets:
        ws = wb[s_name]
        r1_texts = [str(cell.value or "").strip() for cell in ws[1]]'''
PROC_LOOP_NEW = '''    overview_jobs = []       # ★ v2.9.1：标准 BOM 表清洗完，稍后按它生成「总览」
    for s_name in target_sheets:
        ws = wb[s_name]
        r1_texts = [str(cell.value or "").strip() for cell in ws[1]]'''

PROC_CALL_OLD = '''        if is_system_bom:
            _log(f"  · [{s_name}] 识别为「系统 BOM」，走穿透清空")
            clean_sheet_system_bom(ws, multi_dbs, keep_all_prices, keep_lowest)'''
PROC_CALL_NEW = '''        if is_system_bom:
            _log(f"  · [{s_name}] 识别为「系统 BOM」，走穿透清空")
            _info = clean_sheet_system_bom(ws, multi_dbs, keep_all_prices, keep_lowest)
            if make_summary and _info:
                overview_jobs.append((ws, _info))'''

PROC_SAVE_OLD = '''    wb.save(output_path)'''
PROC_SAVE_NEW = '''    # 11.5 【v2.9.1 移植自 v1.1.7】总览 sheet：按「成本口径品类」汇总 + 容量 / 单 WH 成本
    #      只给「标准 BOM」表生成（手工 BOM 表口径不同，不在此列；用户实际只用标准 BOM）。
    #      主表金额写成 SUMIF 公式（引用数据表的「品类」列 / 「价税合计」列）——
    #      在数据表里改一个品类，「总览」的金额会自动跟着变，不用重新跑一遍。
    #      生成失败不影响数据表本身：异常写成总览里的提示行。
    for _ws, _info in overview_jobs:
        _title = "总览" if len(overview_jobs) == 1 else "总览-%s" % _ws.title
        try:
            build_overview_sheet(wb, _ws, _info["category_entries"],
                                 source_name=os.path.basename(str(output_path)),
                                 inline_categories=_info["inline_categories"],
                                 sheet_title=_title)
            _log(f"  · 已生成「{_title}」（品类汇总 + 容量 / 单 WH 成本）")
        except Exception as _e:
            _log(f"  ⚠ 「{_title}」生成失败：{_e}")
            try:
                if _title in wb.sheetnames:
                    del wb[_title]
                _err = wb.create_sheet(_title)
                _err.cell(row=1, column=1).value = f"总览生成失败：{_e}"
            except Exception:
                pass

    wb.save(output_path)'''

# ----------------------------------------------------------------- 9. 配置
CFG_OLD = '''        "keep_all_prices": False,       # ★ v1.1.5 移植
        "keep_lowest_price": False,     # ★ v1.1.5 移植
    }'''
CFG_NEW = '''        "keep_all_prices": False,       # ★ v1.1.5 移植
        "keep_lowest_price": False,     # ★ v1.1.5 移植
        "make_summary": False,          # ★ v2.9.1 移植自 v1.1.7：是否多出一张「总览」
    }'''

SAVE_SIG_OLD = '''def save_config(bom_dir, price_dir, output_dir, price_db_list, usd_rate,
                keep_all_prices=None, keep_lowest_price=None):'''
SAVE_SIG_NEW = '''def save_config(bom_dir, price_dir, output_dir, price_db_list, usd_rate,
                keep_all_prices=None, keep_lowest_price=None, make_summary=None):'''

SAVE_BODY_OLD = '''        if keep_lowest_price is not None:
            config["keep_lowest_price"] = bool(keep_lowest_price)
'''
SAVE_BODY_NEW = '''        if keep_lowest_price is not None:
            config["keep_lowest_price"] = bool(keep_lowest_price)
        if make_summary is not None:
            config["make_summary"] = bool(make_summary)
'''

# ----------------------------------------------------------------- 10. UI
UI_CB_OLD = '''        self.var_keep_lowest = tk.BooleanVar(value=bool(self.config.get("keep_lowest_price", False)))
        tk.Checkbutton(opt_row, text="按最低价核算", variable=self.var_keep_lowest,
                       font=font_text, bg="#FFFFFF", fg="#0F172A",
                       activebackground="#FFFFFF", activeforeground="#0F172A",
                       selectcolor="#FFFFFF", anchor="w", cursor="hand2",
                       command=self.on_toggle_options).pack(side="left")
'''
UI_CB_NEW = '''        self.var_keep_lowest = tk.BooleanVar(value=bool(self.config.get("keep_lowest_price", False)))
        tk.Checkbutton(opt_row, text="按最低价核算", variable=self.var_keep_lowest,
                       font=font_text, bg="#FFFFFF", fg="#0F172A",
                       activebackground="#FFFFFF", activeforeground="#0F172A",
                       selectcolor="#FFFFFF", anchor="w", cursor="hand2",
                       command=self.on_toggle_options).pack(side="left", padx=(0, 20))

        # ★ v2.9.1 移植自 v1.1.7：核算总览（在结果文件里多出一张「总览」sheet）
        self.var_make_summary = tk.BooleanVar(value=bool(self.config.get("make_summary", False)))
        tk.Checkbutton(opt_row, text="核算总览", variable=self.var_make_summary,
                       font=font_text, bg="#FFFFFF", fg="#0F172A",
                       activebackground="#FFFFFF", activeforeground="#0F172A",
                       selectcolor="#FFFFFF", anchor="w", cursor="hand2",
                       command=self.on_toggle_options).pack(side="left")
'''

UI_HINT_OLD = '''            tail = "被取用行的价税合计 = 数量 × 含税单价（公式）。"'''
UI_HINT_NEW = '''            if self.var_make_summary.get():
                parts.append("【核算总览】在结果文件里多出一张「总览」sheet：按 11 个成本口径品类"
                             "汇总金额，并给出容量与单 WH 成本。主表金额是活公式，"
                             "在数据表里改品类会立刻联动。未匹配到品类的行单列「未分类清单」。")
            tail = "被取用行的价税合计 = 数量 × 含税单价（公式）。"'''

UI_LOG_OLD = '''        self.log(f"  处理选项：{'保留所有含税单价' if self.var_keep_all_prices.get() else '默认价格清空'}"
                 f" / {'按最低价核算' if self.var_keep_lowest.get() else '标准优先'}")'''
UI_LOG_NEW = '''        self.log(f"  处理选项：{'保留所有含税单价' if self.var_keep_all_prices.get() else '默认价格清空'}"
                 f" / {'按最低价核算' if self.var_keep_lowest.get() else '标准优先'}"
                 f" / {'核算总览' if self.var_make_summary.get() else '不出总览'}")'''

UI_PERSIST_OLD = '''                keep_all_prices=self.var_keep_all_prices.get(),
                keep_lowest_price=self.var_keep_lowest.get())'''
UI_PERSIST_NEW = '''                keep_all_prices=self.var_keep_all_prices.get(),
                keep_lowest_price=self.var_keep_lowest.get(),
                make_summary=self.var_make_summary.get())'''

UI_RUN_OLD = '''        keep_all_prices = bool(self.var_keep_all_prices.get())
        keep_lowest = bool(self.var_keep_lowest.get())
'''
UI_RUN_NEW = '''        keep_all_prices = bool(self.var_keep_all_prices.get())
        keep_lowest = bool(self.var_keep_lowest.get())
        make_summary = bool(self.var_make_summary.get())
'''

UI_RUNLOG_OLD = '''        self.log(f"       处理选项：{'保留所有含税单价' if keep_all_prices else '默认价格清空'}"
                 f" / {'按最低价核算' if keep_lowest else '标准优先'}")'''
UI_RUNLOG_NEW = '''        self.log(f"       处理选项：{'保留所有含税单价' if keep_all_prices else '默认价格清空'}"
                 f" / {'按最低价核算' if keep_lowest else '标准优先'}"
                 f" / {'核算总览' if make_summary else '不出总览'}")'''

UI_THREAD_OLD = '''        threading.Thread(target=self._worker_process,
                         args=(output_dir, file_infos_snapshot, sheets_snapshot,
                               keep_all_prices, keep_lowest), daemon=True).start()'''
UI_THREAD_NEW = '''        threading.Thread(target=self._worker_process,
                         args=(output_dir, file_infos_snapshot, sheets_snapshot,
                               keep_all_prices, keep_lowest, make_summary),
                         daemon=True).start()'''

UI_WORKER_SIG_OLD = '''    def _worker_process(self, output_dir, file_infos, sheets_snapshot,
                        keep_all_prices=False, keep_lowest=False):'''
UI_WORKER_SIG_NEW = '''    def _worker_process(self, output_dir, file_infos, sheets_snapshot,
                        keep_all_prices=False, keep_lowest=False, make_summary=False):'''

UI_PROC_CALL_OLD = '''                process_excel_auto(file_path, output_path, own_sheets,
                                   multi_dbs, sheet_col_map,
                                   keep_all_prices, keep_lowest)'''
UI_PROC_CALL_NEW = '''                process_excel_auto(file_path, output_path, own_sheets,
                                   multi_dbs, sheet_col_map,
                                   keep_all_prices, keep_lowest, make_summary)'''

# ----------------------------------------------------------------- 11. 版本号
VER = [
    ('self.root.title("派能科技 · BOM 成本核算工作台 (v2.9.0)")',
     'self.root.title("派能科技 · BOM 成本核算工作台 (v2.9.1)")'),
    ('self.log("BOM 成本核算工作台 v2.9.0 启动")',
     'self.log("BOM 成本核算工作台 v2.9.1 启动")'),
    ('tk.Label(top_bar, text="● 企业版 v2.9.0"',
     'tk.Label(top_bar, text="● 企业版 v2.9.1"'),
]


# ----------------------------------------------------------------- 12. 价税合计保留成本高亮
# 【v2.9.1 移植自 v1.1.7】v2.9.0 重写价税合计公式时无条件 NO_FILL，把取用替代料的
# 黄底一起擦掉（同组标准行没公式，黄底反而还在）。v1.1.7 是静态值 + 黄底。这里只在
# 本行没有成本高亮时才清底色，还原「含税单价 / 价税合计 双双标黄」的观感。
AMOUNT_FILL_OLD = '''    for r in range(2, max_row + 1):
        code_val = str(ws.cell(row=r, column=code_col).value or "").strip()
        if not code_val or is_invalid_part_code(code_val):
            continue
        p_val = ws.cell(row=r, column=price_col).value
        if p_val is None:
            continue
        if isinstance(p_val, str) and p_val.startswith("="):
            continue
        try:
            float(p_val)
        except (ValueError, TypeError):
            continue

        row_usage_ok = False
        if usage_col:
            try:
                uv = ws.cell(row=r, column=usage_col).value
                if uv is not None and str(uv).strip() != "":
                    float(uv)
                    row_usage_ok = True
            except (ValueError, TypeError):
                row_usage_ok = False

        if usage_let and row_usage_ok:
            ws.cell(row=r, column=amount_col).value = f"={usage_let}{r}*{price_let}{r}"
            formula_mul_count += 1
        else:
            ws.cell(row=r, column=amount_col).value = f"={price_let}{r}"
        ws.cell(row=r, column=amount_col).fill = NO_FILL
        formula_count += 1
'''
AMOUNT_FILL_NEW = '''    for r in range(2, max_row + 1):
        code_val = str(ws.cell(row=r, column=code_col).value or "").strip()
        if not code_val or is_invalid_part_code(code_val):
            continue
        p_val = ws.cell(row=r, column=price_col).value
        if p_val is None:
            continue
        if isinstance(p_val, str) and p_val.startswith("="):
            continue
        try:
            float(p_val)
        except (ValueError, TypeError):
            continue

        row_usage_ok = False
        if usage_col:
            try:
                uv = ws.cell(row=r, column=usage_col).value
                if uv is not None and str(uv).strip() != "":
                    float(uv)
                    row_usage_ok = True
            except (ValueError, TypeError):
                row_usage_ok = False

        if usage_let and row_usage_ok:
            ws.cell(row=r, column=amount_col).value = f"={usage_let}{r}*{price_let}{r}"
            formula_mul_count += 1
        else:
            ws.cell(row=r, column=amount_col).value = f"={price_let}{r}"
        # 【v2.9.1 移植自 v1.1.7】重写公式时不再一律清掉底色：v2.9.0 原来无条件 NO_FILL，
        #   结果「取用替代料」行在价税合计上的黄底被自家改写擦掉，而同组标准行（没有公式）
        #   的黄底还留着 —— 一黄一白看着像没取到价。v1.1.7 里价税合计是静态值 + 黄底，
        #   两个单元格都亮。这里改成「本行没有黄/橙成本高亮时才清底色」。
        _amt_fill = ws.cell(row=r, column=amount_col).fill
        _amt_fg = None
        try:
            if _amt_fill is not None and _amt_fill.fill_type:
                _amt_fg = str(_amt_fill.start_color.rgb)[-6:].upper()
        except Exception:
            _amt_fg = None
        if _amt_fg not in ("FFFF00", "FFA500"):
            ws.cell(row=r, column=amount_col).fill = NO_FILL
        formula_count += 1
'''


def main():
    t = t290
    edits = []

    edits.append((t290.split("\n")[1] + "\n\nv2.9.0 更新：\n", NEW_DOC))
    edits.append((OLD_IMPORTS, NEW_IMPORTS))
    edits.append(("def get_subordinate_rows(start_row, max_row, level_map):", NEW_PCBA))
    edits.append((DELETE_OLD, DELETE_NEW))
    edits.append((STEP65_OLD, STEP65_NEW))
    edits.append((TAIL_OLD, TAIL_NEW))
    edits.append((PROC_SIG_OLD, PROC_SIG_NEW))
    edits.append((PROC_LOOP_OLD, PROC_LOOP_NEW))
    edits.append((PROC_CALL_OLD, PROC_CALL_NEW))
    edits.append((PROC_SAVE_OLD, PROC_SAVE_NEW))
    edits.append((CFG_OLD, CFG_NEW))
    edits.append((SAVE_SIG_OLD, SAVE_SIG_NEW))
    edits.append((SAVE_BODY_OLD, SAVE_BODY_NEW))
    edits.append((UI_CB_OLD, UI_CB_NEW))
    edits.append((UI_HINT_OLD, UI_HINT_NEW))
    edits.append((UI_LOG_OLD, UI_LOG_NEW))
    edits.append((UI_PERSIST_OLD, UI_PERSIST_NEW))
    edits.append((UI_RUN_OLD, UI_RUN_NEW))
    edits.append((UI_RUNLOG_OLD, UI_RUNLOG_NEW))
    edits.append((UI_THREAD_OLD, UI_THREAD_NEW))
    edits.append((UI_WORKER_SIG_OLD, UI_WORKER_SIG_NEW))
    edits.append((UI_PROC_CALL_OLD, UI_PROC_CALL_NEW))
    edits.append((AMOUNT_FILL_OLD, AMOUNT_FILL_NEW))
    for old, new in VER:
        edits.append((old, new))

    # 大块插入（在「系统 BOM 清洗」之前）
    big = (NEW_BLOCK_HEADER + B_DICT + "\n" + B_CAP + "\n" + B_FINDCOL + "\n"
           + B_LASTROW + "\n" + B_HEADER + "\n" + NEW_FORMULA_HELPER + B_OVERVIEW + "\n")
    edits.append(("# ================= 系统 BOM 清洗 =================\n"
                  "def clean_sheet_system_bom(ws, multi_dbs, keep_all_prices=False, keep_lowest=False):",
                  big + "# ================= 系统 BOM 清洗 =================\n"
                         "def clean_sheet_system_bom(ws, multi_dbs, keep_all_prices=False, keep_lowest=False):"))

    # 全部锚点必须唯一命中，否则整体不写（避免半套状态）
    bad = []
    for old, _new in edits:
        n = t.count(old)
        if n != 1:
            bad.append((n, old.split("\n")[0][:80]))
    if bad:
        print("[FAIL] 锚点命中数不为 1，未写任何文件：")
        for n, head in bad:
            print("   count=%d  %s" % (n, head))
        return 1

    for old, new in edits:
        t = t.replace(old, new, 1)

    # build_overview_sheet 的三处改写（在已成型的文本上做）
    for old, new in ((OVERVIEW_OLD_SIG, OVERVIEW_NEW_SIG),
                     (OVERVIEW_OLD_TITLE, OVERVIEW_NEW_TITLE),
                     (OVERVIEW_OLD_AMT, OVERVIEW_NEW_AMT)):
        n = t.count(old)
        if n != 1:
            print("[FAIL] 总览改写锚点命中 %d 次：%s" % (n, old.split("\n")[0][:70]))
            return 1
        t = t.replace(old, new, 1)

    # CRLF 归一（沿用 v1.1.x / v2.9.0 的换行风格）
    t = t.replace("\r\n", "\n").replace("\n", "\r\n")
    with io.open(OUT, "wb") as f:
        f.write(t.encode("utf-8"))

    # 语法自检
    try:
        import ast
        ast.parse(t)
        ok = "语法 OK"
    except SyntaxError as e:
        ok = "语法错误！ %s" % e
    print("已写出 %s" % OUT)
    print("  行数 %d / 字节 %d / %s"
          % (t.count("\r\n") + 1, len(t.encode("utf-8")), ok))
    return 0 if ok == "语法 OK" else 1


if __name__ == "__main__":
    sys.exit(main())
