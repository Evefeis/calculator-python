# -*- coding: utf-8 -*-
"""
手工 BOM 预处理程序  v1.0
======================================================================
把 ERP 导出的「手工 BOM」整理成「一行一料」的扁平结构：

  1. 全部取消合并（结果表零合并单元格）
  2. 把跨行合并块里的「替代料」拆出来，放到标准料行下面，
     并在「数量」列后新增一列标注「标准 / 替代」

口径（2026-09-21 与用户确认）：
  · 替代行「数量」  = 复制同组标准料的数量
  · 替代行「位号」  = 留空
  · 替代行「层次 / 图纸 / 备注」= 跟随同组标准料（组级信息）
  · 原替代列 Q~W（替代类型/替代料物料编码/品名/规格/品牌/MPN/用量）展开后整列删除
  · 输出 = 另存为新文件「<原名>-展开.xlsx」，源文件一个字节都不动
  · 末两列表头 = 「含税单价」「价税合计」
    **默认两列都留空**（不搬运原表价格）；
    勾选「搬运原表价格」时恢复 v1.0 原行为：单价原样搬、价税合计 =含税单价×数量
  · **输入支持多选**：一次选多个手工 BOM，逐个输出到同一个文件夹

用法：
  双击运行 → 界面操作
  或：python bom_flatten_v1.0.py "源1.xlsx" ["源2.xlsx" ...] [-o 输出文件夹] [--price]
======================================================================
"""

import os
import sys
import json
import shutil
import ctypes
import threading
import warnings

import tkinter as tk
from tkinter import filedialog, messagebox

import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

VERSION = "1.0"
APP_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(APP_DIR, 'bom_flatten_config.json')

# ==================== 界面配色（沿用 account_vX 那套浅色扁平） ====================
BG = "#F8FAFC"
CARD = "#FFFFFF"
BORDER = "#E2E8F0"
PRIMARY = "#0284C7"
PRIMARY_DOWN = "#0369A1"
TXT_MAIN = "#0F172A"
TXT_SUB = "#64748B"
TXT_HINT = "#94A3B8"
FONT = "微软雅黑"

# ==================== 表头/样式 ====================
HDR_FONT = Font(name="宋体", size=12, bold=True)
HDR_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
DATA_FONT = Font(name="宋体", size=11)
DATA_ALIGN = Alignment(vertical="center")
MARK_STD = "标准"
MARK_ALT = "替代"
OUT_SUFFIX = "-展开"

# 源表列位（表头识别失败时的兜底）
FALLBACK = dict(seq=1, level_first=2, level_last=9, code=10, name=11, spec=12, brand=13,
                mpn=14, ref=15, qty=16, alt_type=17, alt_code=18, alt_name=19,
                alt_spec=20, alt_brand=21, alt_mpn=22, alt_qty=23,
                drawing=24, remark=25, price=26, amount=27)

# 输出表表头（去掉 Q~W 后在「数量」后插入标记列）
OUT_HEADERS = [
    "序号", "零件层次", "", "", "", "", "", "", "",
    "物料编码", "品名", "规格", "品牌", "MPN", "位号", "数量",
    "标准/替代",
    "图纸（有无图件：2D图做区分）", "备注", "含税单价", "价税合计",
]
OUT_NCOL = len(OUT_HEADERS)          # 21
OUT_MARK_COL = 17                    # Q 列 —— 新增的标记列
OUT_PRICE_COL = 20                   # T 列 —— 含税单价
OUT_AMOUNT_COL = 21                  # U 列 —— 价税合计
OUT_MAP_TO_SRC = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16,
                  None, 24, 25, 26, 27]


class BomFlattenError(Exception):
    """可预期的处理错误（把原因原样给用户看）"""
    pass


# ==========================================================================
#                              工具函数
# ==========================================================================
def _norm(v):
    """表头/取值归一化：去掉换行、回车与所有空白"""
    if v is None:
        return ""
    return "".join(str(v).split())


def _is_blank(v):
    return v is None or str(v).strip() == ""


def _find_header_row(ws, max_scan=80):
    """找出含「物料编码」表头的那一行（不硬编码第 1 行，兼容旧版 37 行页头）"""
    for r in range(1, min(ws.max_row, max_scan) + 1):
        for c in range(1, ws.max_column + 1):
            if _norm(ws.cell(row=r, column=c).value) == "物料编码":
                return r
    raise BomFlattenError("没找到含「物料编码」表头的行，请确认这是 ERP 导出的手工 BOM。")


def _build_col_map(ws, hr):
    """按表头文字定位列，识别不到就报错并列出实际表头"""
    hdrs = []
    for c in range(1, ws.max_column + 1):
        hdrs.append((c, _norm(ws.cell(row=hr, column=c).value)))

    def pick(pred, label, occ=0):
        hits = [c for c, t in hdrs if t and pred(t)]
        if len(hits) > occ:
            return hits[occ]
        return None

    m = {}
    m['seq'] = pick(lambda t: t == "序号", "序号") or FALLBACK['seq']
    m['code'] = pick(lambda t: t == "物料编码", "物料编码")
    m['name'] = pick(lambda t: t == "品名", "品名")
    m['spec'] = pick(lambda t: t == "规格", "规格")
    m['ref'] = pick(lambda t: t == "位号", "位号")
    m['qty'] = pick(lambda t: t == "数量", "数量")
    # 单价 / 总价：兼容源表写成「含税单价」「价税合计」的情况（精确匹配，不会误吃「未税单价」）
    m['price'] = pick(lambda t: t in ("单价", "含税单价"), "单价")
    m['amount'] = pick(lambda t: t in ("总价", "价税合计"), "总价")
    m['drawing'] = pick(lambda t: "图纸" in t, "图纸")
    m['remark'] = pick(lambda t: "备注" in t, "备注")
    # 主料 品牌 / MPN 取第 1 个，替代料取第 2 个
    m['brand'] = pick(lambda t: t == "品牌", "品牌", 0)
    m['alt_brand'] = pick(lambda t: t == "品牌", "替代品牌", 1)
    m['mpn'] = pick(lambda t: t == "MPN", "MPN", 0)
    m['alt_mpn'] = pick(lambda t: t == "MPN", "替代MPN", 1)
    # 替代块
    m['alt_type'] = pick(lambda t: "替代" in t and "类型" in t, "替代类型")
    m['alt_code'] = pick(lambda t: "替代" in t and "编码" in t, "替代料物料编码")
    m['alt_name'] = pick(lambda t: "替代" in t and "品名" in t, "替代料品名")
    m['alt_spec'] = pick(lambda t: "替代" in t and "规格" in t, "替代料规格")
    m['alt_qty'] = pick(lambda t: "替代" in t and "用量" in t, "替代料用量")

    need = [('code', '物料编码'), ('name', '品名'), ('spec', '规格'), ('qty', '数量'),
            ('alt_code', '替代料物料编码'), ('alt_name', '替代料品名'),
            ('alt_spec', '替代料规格'), ('brand', '品牌'), ('alt_brand', '品牌(第2个)'),
            ('mpn', 'MPN'), ('alt_mpn', 'MPN(第2个)')]
    missing = [lab for k, lab in need if not m.get(k)]
    if missing:
        got = "、".join(sorted({t for _, t in hdrs if t}))
        raise BomFlattenError("表头没认全，缺少：%s\n\n实际读到的表头：\n%s" % ("、".join(missing), got))

    # 零件层次：位于「序号」与「物料编码」之间的一片窄列（表头整块合并，只有首列有字）
    lvl = None
    for c in range(m['seq'] + 1, m['code']):
        if _norm(ws.cell(row=hr, column=c).value):
            lvl = c
            break
    m['level_first'] = lvl if lvl else (m['seq'] + 1)
    m['level_last'] = m['code'] - 1
    # 兜底：主料列缺失时按已知版式补
    for k in ('drawing', 'remark', 'price', 'amount', 'ref', 'seq'):
        if not m.get(k):
            src_key = {'drawing': 'drawing', 'remark': 'remark', 'price': 'price',
                       'amount': 'amount', 'ref': 'ref', 'seq': 'seq'}[k]
            m[k] = FALLBACK[src_key]
    return m


def detect_groups(ws, hr, code_col):
    """
    用「物料编码列的纵向合并块」识别分组 —— 这是唯一可靠的信号。
    （序号列不可靠：它存在重复与跳号）
    返回 (groups, blocks, singles)；groups 为 [(起行, 止行), ...] 按行升序
    """
    blocks = []
    for rng in ws.merged_cells.ranges:
        if rng.min_col <= code_col <= rng.max_col and rng.max_row > rng.min_row \
                and rng.min_row > hr:
            blocks.append((rng.min_row, rng.max_row))
    blocks.sort()

    covered = set()
    for a, b in blocks:
        covered.update(range(a, b + 1))

    singles = [r for r in range(hr + 1, ws.max_row + 1)
               if r not in covered and not _is_blank(ws.cell(row=r, column=code_col).value)]
    groups = sorted(blocks + [(r, r) for r in singles])
    return groups, blocks, singles


# --------------------------------------------------------------------------
#                        输入 / 输出路径规划（多选支持）
# --------------------------------------------------------------------------
def plan_outputs(srcs, out_dir=""):
    """
    给一批源文件规划输出路径：<out_dir 或源文件所在目录>/<原名>-展开.xlsx
    · 源文件名若已带「-展开」后缀（用户拿结果再处理），先剥掉再拼，避免 -展开-展开
    · 多个同名源文件落在同一目录时自动加 (2)(3) 后缀，不会互相覆盖
    · 返回 [(src, dst), ...]
    """
    pairs = []
    used = set()
    for s in srcs:
        s = os.path.abspath(s)
        d = out_dir or os.path.dirname(s)
        base = os.path.splitext(os.path.basename(s))[0]
        if base.endswith(OUT_SUFFIX):
            base = base[:-len(OUT_SUFFIX)]
        t = os.path.join(d, base + OUT_SUFFIX + ".xlsx")
        n = 1
        while os.path.normcase(t) in used:
            n += 1
            t = os.path.join(d, "%s%s(%d).xlsx" % (base, OUT_SUFFIX, n))
        used.add(os.path.normcase(t))
        pairs.append((s, t))
    return pairs


def default_out_path(src, out_dir=""):
    return plan_outputs([src], out_dir)[0][1]


# ==========================================================================
#                              核心转换
# ==========================================================================
def flatten_bom(src, dst, *,
                sheet_hint="物料清单",
                out_sheet="物料清单-展开",
                fill_alt_qty=True,
                copy_group_cols=True,
                renumber=True,
                price_mode="none",
                keep_source_sheet=False,
                log=print):
    """
    核心转换。src -> dst（另存），返回处理报告 dict。

    price_mode: 'none'    含税单价 / 价税合计 **两列留空**（默认）
                'formula' 含税单价原样搬、价税合计保留 =单价*数量 公式（只更新行号）
                'value'   含税单价原样搬、价税合计写静态数值（读源文件缓存值，不重算）
    """
    if os.path.abspath(src) == os.path.abspath(dst):
        raise BomFlattenError("输出路径不能和源文件相同（源文件必须保持不动）。")
    if not os.path.isfile(src):
        raise BomFlattenError("源文件不存在：%s" % src)
    keep_price = price_mode != 'none'

    # ---------- 1. 读源表 ----------
    log("读取源文件 …")
    wb = openpyxl.load_workbook(src, data_only=False)
    if sheet_hint in wb.sheetnames:
        ws = wb[sheet_hint]
    else:
        ws = None
        for s in wb.worksheets:
            try:
                _find_header_row(s)
                ws = s
                break
            except BomFlattenError:
                continue
        if ws is None:
            raise BomFlattenError("工作簿里没有找到「物料清单」表。表名：%s" % "、".join(wb.sheetnames))
    sheet_src = ws.title

    hr = _find_header_row(ws)
    cm = _build_col_map(ws, hr)
    log("表头在第 %d 行；工作表「%s」，共 %d 行 × %d 列"
        % (hr, sheet_src, ws.max_row, ws.max_column))

    groups, blocks, singles = detect_groups(ws, hr, cm['code'])
    last_row = max(b for _, b in groups)
    log("识别到 %d 个组（%d 个多行合并块 + %d 个单行组），数据止于第 %d 行"
        % (len(groups), len(blocks), len(singles), last_row))

    # ---------- 2. 安全带断言 ----------
    warn = []
    odd_blocks = []
    for a, b in blocks:
        for r in range(a + 1, b + 1):
            for key in ('code', 'name', 'spec', 'brand', 'mpn', 'ref', 'qty'):
                if not _is_blank(ws.cell(row=r, column=cm[key]).value):
                    odd_blocks.append((r, key, ws.cell(row=r, column=cm[key]).value))
    if odd_blocks:
        warn.append("有 %d 处「合并块内非首行」出现了标准料列内容，已按标准料只取首行处理：%s"
                    % (len(odd_blocks), odd_blocks[:5]))

    empty_alt = []
    for a, b in blocks:
        for r in range(a, b + 1):
            if _is_blank(ws.cell(row=r, column=cm['alt_code']).value):
                empty_alt.append(r)
    if empty_alt:
        warn.append("合并块内有 %d 行的「替代料物料编码」为空，已跳过：%s"
                    % (len(empty_alt), empty_alt[:10]))

    # 层次列合并块 vs 物料编码合并块（仅提示，不做硬约束）
    lvl_blocks = set()
    for rng in ws.merged_cells.ranges:
        if rng.min_col <= cm['level_first'] <= rng.max_col and rng.max_row > rng.min_row:
            lvl_blocks.add((rng.min_row, rng.max_row))
    if lvl_blocks and lvl_blocks != set(blocks):
        warn.append("「零件层次」的合并块与「物料编码」的合并块不完全一致，层次一律取块首行。")

    # ---------- 3. 组织输出行 ----------
    rows = []          # 每项 = dict(src_row=..., kind=..., values=[21 个值])
    for a, b in groups:
        # 组级信息（层次、数量、图纸、备注）
        level_vals = [ws.cell(row=a, column=c).value for c in range(cm['level_first'],
                                                                   cm['level_last'] + 1)]
        std_qty = ws.cell(row=a, column=cm['qty']).value
        grp_drawing = ws.cell(row=a, column=cm['drawing']).value
        grp_remark = ws.cell(row=a, column=cm['remark']).value

        # 3.1 标准料行
        vals = [None] * OUT_NCOL
        vals[0] = ws.cell(row=a, column=cm['seq']).value
        for i, v in enumerate(level_vals):
            vals[1 + i] = v
        vals[9] = ws.cell(row=a, column=cm['code']).value
        vals[10] = ws.cell(row=a, column=cm['name']).value
        vals[11] = ws.cell(row=a, column=cm['spec']).value
        vals[12] = ws.cell(row=a, column=cm['brand']).value
        vals[13] = ws.cell(row=a, column=cm['mpn']).value
        vals[14] = ws.cell(row=a, column=cm['ref']).value
        vals[15] = std_qty
        vals[16] = MARK_STD
        vals[17] = grp_drawing
        vals[18] = grp_remark
        vals[19] = ws.cell(row=a, column=cm['price']).value if keep_price else None
        rows.append(dict(src_row=a, kind=MARK_STD, values=vals,
                         amount_src=ws.cell(row=a, column=cm['amount']).value))

        # 3.2 替代料行：块内每一行（含首行）都是一条替代
        for r in range(a, b + 1):
            alt_code = ws.cell(row=r, column=cm['alt_code']).value
            if _is_blank(alt_code):
                continue
            vals = [None] * OUT_NCOL
            vals[0] = ws.cell(row=r, column=cm['seq']).value
            if copy_group_cols:
                for i, v in enumerate(level_vals):
                    vals[1 + i] = v
            vals[9] = alt_code
            vals[10] = ws.cell(row=r, column=cm['alt_name']).value
            vals[11] = ws.cell(row=r, column=cm['alt_spec']).value
            vals[12] = ws.cell(row=r, column=cm['alt_brand']).value
            vals[13] = ws.cell(row=r, column=cm['alt_mpn']).value
            vals[14] = None                                   # 位号留空
            vals[15] = std_qty if fill_alt_qty else None      # 数量跟随标准料
            vals[16] = MARK_ALT
            if copy_group_cols:
                vals[17] = grp_drawing
                vals[18] = grp_remark
            # 单价不搬家：只有原本就落在这一行的价才跟着走
            if keep_price:
                vals[19] = ws.cell(row=r, column=cm['price']).value if r != a else None
            rows.append(dict(src_row=r, kind=MARK_ALT, values=vals,
                             amount_src=ws.cell(row=r, column=cm['amount']).value))

    n_std = sum(1 for x in rows if x['kind'] == MARK_STD)
    n_alt = len(rows) - n_std
    log("展开完成：%d 个标准料 + %d 条替代料 = %d 行" % (n_std, n_alt, len(rows)))

    # 序号重排
    if renumber:
        for i, x in enumerate(rows, 1):
            x['values'][0] = i

    # 静态值模式：读一次缓存值
    ws2 = None
    if price_mode == 'value':
        log("读取源文件缓存金额值 …")
        wb2 = openpyxl.load_workbook(src, data_only=True)
        ws2 = wb2[sheet_src]

    # ---------- 4. 写出 ----------
    log("写出结果文件 …")
    shutil.copy2(src, dst)
    wb_out = openpyxl.load_workbook(dst)
    if sheet_src not in wb_out.sheetnames:
        raise BomFlattenError("副本里找不到工作表「%s」。" % sheet_src)
    ws_old = wb_out[sheet_src]

    # 4.1 列宽（先记下来）
    widths = {}
    for oc in range(1, OUT_NCOL + 1):
        sc = OUT_MAP_TO_SRC[oc - 1]
        if sc is None:
            widths[oc] = 12.0
        else:
            d = ws_old.column_dimensions.get(get_column_letter(sc))
            widths[oc] = d.width if (d and d.width) else None
    # 序号列要装得下三位数；数量列别太挤
    widths[1] = max(widths.get(1) or 0, 6.0)
    widths[16] = max(widths.get(16) or 0, 7.0)
    # 行高 + 单元格对齐（逐源行）
    row_heights = {}
    for x in rows:
        rf = ws_old.row_dimensions.get(x['src_row'])
        row_heights.setdefault(x['src_row'], rf.height if rf else None)

    # 4.2 建新表（放在 封面 之后）
    if out_sheet in wb_out.sheetnames:
        del wb_out[out_sheet]
    idx = 1 if wb_out.sheetnames and wb_out.sheetnames[0] != sheet_src else 0
    ws_new = wb_out.create_sheet(out_sheet, index=idx)

    # 4.3 表头
    for c, text in enumerate(OUT_HEADERS, 1):
        cell = ws_new.cell(row=1, column=c, value=text)
        cell.font = HDR_FONT
        cell.alignment = HDR_ALIGN
    ws_new.row_dimensions[1].height = 45.0

    # 4.4 数据
    total_rows = len(rows)
    for i, x in enumerate(rows):
        r = i + 2
        vals = x['values']
        for c in range(1, OUT_NCOL + 1):
            cell = ws_new.cell(row=r, column=c)
            if c == OUT_AMOUNT_COL:
                if price_mode == 'formula':
                    cell.value = "=%s%d*P%d" % (get_column_letter(OUT_PRICE_COL), r, r)
                elif price_mode == 'value':
                    cell.value = ws2.cell(row=x['src_row'], column=cm['amount']).value
                else:
                    cell.value = None            # 默认：价税合计留空
            else:
                cell.value = vals[c - 1]
            cell.font = DATA_FONT
            if c in (1, 16, 17):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c == 12:
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            else:
                cell.alignment = DATA_ALIGN
        h = row_heights.get(x['src_row'])
        if h:
            ws_new.row_dimensions[r].height = h

    # 4.5 列宽
    for oc, w in widths.items():
        if w:
            ws_new.column_dimensions[get_column_letter(oc)].width = w

    # 4.6 冻结表头 + 自动筛选
    ws_new.freeze_panes = "A2"
    ws_new.auto_filter.ref = "A1:%s%d" % (get_column_letter(OUT_NCOL), total_rows + 1)

    # 4.7 原表去留
    if not keep_source_sheet:
        del wb_out[sheet_src]

    # 4.8 零合并自检
    n_merge = len(ws_new.merged_cells.ranges)
    if n_merge:
        raise BomFlattenError("结果表里还剩 %d 处合并单元格，不符合「全部取消合并」。" % n_merge)

    wb_out.save(dst)
    log("已保存：%s" % dst)

    # ---------- 5. 报告 ----------
    report = dict(src=src, dst=dst, sheet_src=sheet_src, sheet_out=out_sheet,
                  header_row=hr, groups=len(groups), blocks=len(blocks), singles=len(singles),
                  rows_std=n_std, rows_alt=n_alt, rows_total=total_rows,
                  merges_out=n_merge, price_mode=price_mode, warnings=warn, col_map=cm)
    return report


def process_many(srcs, out_dir="", *, log=print, on_progress=None, **opts):
    """
    批量处理：逐个 flatten_bom，**单个文件失败不中断整批**。
    返回 (reports, errors)；errors = [(src, 错误信息), ...]
    """
    pairs = plan_outputs(srcs, out_dir)
    reports, errors = [], []
    n = len(pairs)
    for i, (s, t) in enumerate(pairs, 1):
        if on_progress:
            on_progress(i, n, s, "开始")
        if os.path.abspath(s) == os.path.abspath(t):
            errors.append((s, "输出文件与源文件同名，请改选输出文件夹：%s" % t))
            continue
        try:
            rep = flatten_bom(s, t, log=log, **opts)
            reports.append(rep)
            if on_progress:
                on_progress(i, n, s, "完成 %d 行" % rep['rows_total'])
        except Exception as e:
            errors.append((s, str(e)))
            if on_progress:
                on_progress(i, n, s, "失败")
    return reports, errors


# ==========================================================================
#                                  界面
# ==========================================================================
def load_config():
    default = dict(last_src_dir="", last_out_dir="",
                   fill_alt_qty=True, copy_group_cols=True, renumber=True,
                   keep_price=False, keep_source_sheet=False)
    if os.path.isfile(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
                old = json.load(f)
            default = {**default, **old}
        except Exception:
            pass
    return default


def save_config(cfg):
    """必须先 load 再合并写回，别把别的脚本的字段冲掉"""
    old = {}
    if os.path.isfile(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
                old = json.load(f)
        except Exception:
            old = {}
    old.update(cfg)
    try:
        with open(CONFIG_PATH, 'w', encoding='utf-8') as f:
            json.dump(old, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


class App:
    def __init__(self, root):
        self.root = root
        self.cfg = load_config()
        self.srcs = []            # 多选：源文件清单
        self.out_dir = ""         # "" = 与源文件同目录
        self.busy = False
        self._list_shown = False

        root.title("手工 BOM 预处理程序  v%s" % VERSION)
        root.configure(bg=BG)
        root.resizable(False, False)

        self.var_src = tk.StringVar(value="（尚未选择文件）")
        self.var_out = tk.StringVar()
        self.var_fill_qty = tk.BooleanVar(value=self.cfg.get('fill_alt_qty', True))
        self.var_group_cols = tk.BooleanVar(value=self.cfg.get('copy_group_cols', True))
        self.var_renumber = tk.BooleanVar(value=self.cfg.get('renumber', True))
        self.var_keep_price = tk.BooleanVar(value=self.cfg.get('keep_price', False))
        self.var_keep_src = tk.BooleanVar(value=self.cfg.get('keep_source_sheet', False))
        self.var_status = tk.StringVar(value="准备就绪")

        self._build()
        self._refresh_out_text()
        self._fit()

    # ---------------- 布局 ----------------
    def _card(self, parent, title, hint=""):
        outer = tk.Frame(parent, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        outer.pack(fill="x", padx=14, pady=(0, 10))
        head = tk.Frame(outer, bg=CARD)
        head.pack(fill="x", padx=14, pady=(12, 6))
        tk.Label(head, text=title, font=(FONT, 10, "bold"),
                 bg=CARD, fg=TXT_MAIN).pack(side="left")
        if hint:
            tk.Label(head, text=hint, font=(FONT, 8), bg=CARD, fg=TXT_HINT).pack(side="right")
        body = tk.Frame(outer, bg=CARD)
        body.pack(fill="x", padx=14, pady=(0, 14))
        return body

    def _build(self):
        # 顶栏
        top = tk.Frame(self.root, bg=CARD, height=52,
                       highlightbackground=BORDER, highlightthickness=1)
        top.pack(fill="x")
        tk.Label(top, text="PYLONTECH", font=("Arial", 13, "bold"),
                 bg=CARD, fg=TXT_MAIN).pack(side="left", padx=(16, 8), pady=12)
        tk.Label(top, text="|  手工 BOM 预处理程序", font=(FONT, 11, "bold"),
                 bg=CARD, fg="#1E293B").pack(side="left")
        tk.Label(top, text="取消合并 · 替代料下移 · 标准/替代标记 · 可批量",
                 font=(FONT, 8), bg=CARD, fg=TXT_HINT).pack(side="right", padx=16)

        body = tk.Frame(self.root, bg=BG)
        body.pack(fill="both", expand=True, padx=0, pady=(12, 0))

        # 1. 源文件（可多选）
        b1 = self._card(body, "1.  原始手工 BOM", "支持 .xlsx，可多选批量处理")
        r1 = tk.Frame(b1, bg=CARD)
        r1.pack(fill="x")
        self.entry_src = tk.Entry(r1, textvariable=self.var_src, font=(FONT, 9),
                                  bg=BG, fg=TXT_MAIN, relief="flat", state="readonly",
                                  readonlybackground=BG,
                                  highlightbackground=BORDER, highlightthickness=1)
        self.entry_src.pack(side="left", fill="x", expand=True, ipady=6)
        tk.Button(r1, text="选择文件（可多选）", font=(FONT, 9), bg=CARD, fg=TXT_MAIN,
                  relief="flat", padx=12, cursor="hand2",
                  highlightbackground=BORDER, highlightthickness=1,
                  command=self.choose_src).pack(side="left", padx=(8, 0), ipady=4)
        tk.Button(r1, text="清空", font=(FONT, 9), bg=CARD, fg=TXT_SUB,
                  relief="flat", padx=12, cursor="hand2",
                  highlightbackground=BORDER, highlightthickness=1,
                  command=self.clear_src).pack(side="left", padx=(6, 0), ipady=4)

        # 多选时列出文件清单（单选时隐藏）
        self.lst_wrap = tk.Frame(b1, bg=CARD)
        self.lstbox = tk.Listbox(self.lst_wrap, height=3, font=(FONT, 8),
                                 bg=BG, fg=TXT_MAIN, relief="flat", activestyle="none",
                                 selectmode="extended", highlightthickness=1,
                                 highlightbackground=BORDER, bd=0)
        self.lstbox.pack(fill="x")

        # 2. 输出位置（文件夹）
        b2 = self._card(body, "2.  输出位置", "留空 = 与源文件同目录")
        r2 = tk.Frame(b2, bg=CARD)
        r2.pack(fill="x")
        self.entry_out = tk.Entry(r2, textvariable=self.var_out, font=(FONT, 9),
                                  bg=BG, fg=TXT_MAIN, relief="flat", state="readonly",
                                  readonlybackground=BG,
                                  highlightbackground=BORDER, highlightthickness=1)
        self.entry_out.pack(side="left", fill="x", expand=True, ipady=6)
        tk.Button(r2, text="选择文件夹", font=(FONT, 9), bg=CARD, fg=TXT_MAIN,
                  relief="flat", padx=12, cursor="hand2",
                  highlightbackground=BORDER, highlightthickness=1,
                  command=self.choose_out_dir).pack(side="left", padx=(8, 0), ipady=4)
        tk.Button(r2, text="用源目录", font=(FONT, 9), bg=CARD, fg=TXT_SUB,
                  relief="flat", padx=12, cursor="hand2",
                  highlightbackground=BORDER, highlightthickness=1,
                  command=self.use_src_dir).pack(side="left", padx=(6, 0), ipady=4)
        tk.Label(b2, text="每个源文件输出为「原名%s.xlsx」，文件名自动生成，不覆盖源文件。"
                 % OUT_SUFFIX,
                 font=(FONT, 8), bg=CARD, fg=TXT_HINT,
                 anchor="w").pack(fill="x", pady=(8, 0))

        # 3. 处理选项
        b3 = self._card(body, "3.  处理选项")
        opt = tk.Frame(b3, bg=CARD)
        opt.pack(fill="x")
        opts = [("替代行「数量」复制标准料数量", self.var_fill_qty),
                ("替代行跟随组级信息（层次/图纸/备注）", self.var_group_cols),
                ("序号重排为连续编号", self.var_renumber),
                ("搬运原表价格到结果表", self.var_keep_price),
                ("结果文件保留原始工作表作对照", self.var_keep_src)]
        for i, (text, var) in enumerate(opts):
            tk.Checkbutton(opt, text=text, variable=var, font=(FONT, 9), bg=CARD,
                           fg="#334155", activebackground=CARD, selectcolor=CARD,
                           cursor="hand2", bd=0, anchor="w",
                           command=self.on_toggle_options
                           ).grid(row=i // 2, column=i % 2, sticky="w", padx=(0, 18), pady=2)
        opt.columnconfigure(0, weight=1)
        opt.columnconfigure(1, weight=1)
        self.lbl_hint = tk.Label(b3, text="", font=(FONT, 8), bg=CARD, fg=TXT_SUB,
                                 justify="left", anchor="w")
        self.lbl_hint.pack(fill="x", pady=(8, 0))
        self.refresh_option_hint()

        # 底栏
        dock = tk.Frame(self.root, bg=CARD, height=76,
                        highlightbackground=BORDER, highlightthickness=1)
        dock.pack(fill="x", side="bottom")
        inner = tk.Frame(dock, bg=CARD)
        inner.pack(fill="x", padx=14, pady=12)
        left = tk.Frame(inner, bg=CARD)
        left.pack(side="left", fill="x", expand=True)
        tk.Label(left, textvariable=self.var_status, font=(FONT, 9),
                 bg=CARD, fg=TXT_SUB, anchor="w").pack(fill="x")
        self.pb = tk.Canvas(left, height=6, bg=CARD, highlightthickness=0)
        self.pb.pack(fill="x", pady=(8, 0))
        self.pb.bind("<Configure>", lambda e: self._draw_pb(0))
        self.btn_run = tk.Button(inner, text="开始处理", font=(FONT, 10, "bold"),
                                 bg=PRIMARY, fg="#FFFFFF", activebackground=PRIMARY_DOWN,
                                 activeforeground="#FFFFFF", relief="flat", padx=26,
                                 cursor="hand2", command=self.run)
        self.btn_run.pack(side="right", ipady=6)

    def _fit(self):
        """窗口高度/宽度都别写死：按内容自适应（高 DPI 缩放下字体变大也不会裁切）"""
        self.root.update_idletasks()
        w = max(780, self.root.winfo_reqwidth() + 4)
        h = self.root.winfo_reqheight()
        scr_w = self.root.winfo_screenwidth()
        if w > scr_w - 40:
            w = scr_w - 40
        self.root.geometry("%dx%d" % (w, h))

    def _draw_pb(self, pct):
        self.pb.delete("all")
        w = self.pb.winfo_width()
        h = self.pb.winfo_height()
        self.pb.create_rectangle(0, 0, w, h, fill="#E2E8F0", width=0)
        self.pb.create_rectangle(0, 0, max(0, int(w * pct)), h, fill=PRIMARY, width=0)

    def refresh_option_hint(self):
        parts = []
        parts.append("【替代行数量】%s" % ("复制同组标准料的数量"
                                       if self.var_fill_qty.get() else "留空"))
        parts.append("【组级信息】%s" % ("替代行也带层次/图纸/备注" if self.var_group_cols.get()
                                      else "替代行只带层次"))
        parts.append("【价格列】%s" % ("含税单价原样搬运，价税合计 = 含税单价×数量"
                                    if self.var_keep_price.get()
                                    else "含税单价 / 价税合计 两列留空（不搬运原表价格）"))
        self.lbl_hint.config(text="\n".join(parts))
        self._fit()

    def on_toggle_options(self):
        self.cfg.update(dict(fill_alt_qty=self.var_fill_qty.get(),
                             copy_group_cols=self.var_group_cols.get(),
                             renumber=self.var_renumber.get(),
                             keep_price=self.var_keep_price.get(),
                             keep_source_sheet=self.var_keep_src.get()))
        save_config(self.cfg)
        self.refresh_option_hint()

    # ---------------- 源文件清单 ----------------
    def _refresh_out_text(self):
        if self.out_dir:
            self.var_out.set(self.out_dir)
        else:
            if len(self.srcs) == 1:
                self.var_out.set("（与源文件同目录：%s）" % os.path.dirname(self.srcs[0]))
            else:
                self.var_out.set("（与源文件同目录）")

    def _set_srcs(self, paths):
        self.srcs = [os.path.abspath(p) for p in paths]
        n = len(self.srcs)
        if n == 0:
            self.var_src.set("（尚未选择文件）")
            self.var_status.set("准备就绪")
        elif n == 1:
            self.var_src.set(self.srcs[0])
            self.var_status.set("已选择 1 个文件：%s" % os.path.basename(self.srcs[0]))
        else:
            self.var_src.set("已选择 %d 个文件（可批量处理）" % n)
            self.var_status.set("已选择 %d 个文件，点「开始处理」逐个展开" % n)

        self.lstbox.delete(0, "end")
        if n > 1:
            for i, p in enumerate(self.srcs, 1):
                self.lstbox.insert("end", "%2d. %s      （%s）"
                                   % (i, os.path.basename(p), os.path.dirname(p)))
            self.lstbox.configure(height=min(n, 4))
            if not self._list_shown:
                self.lst_wrap.pack(fill="x", pady=(8, 0))
                self._list_shown = True
        else:
            if self._list_shown:
                self.lst_wrap.pack_forget()
                self._list_shown = False
        self._refresh_out_text()
        self._fit()

    def choose_src(self):
        ps = filedialog.askopenfilenames(
            title="选择原始手工 BOM（按住 Ctrl / Shift 可多选）",
            initialdir=self.cfg.get('last_src_dir') or "",
            filetypes=[("Excel 工作簿", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
        if not ps:
            return
        self._set_srcs(list(ps))
        self.cfg['last_src_dir'] = os.path.dirname(self.srcs[0])
        save_config(self.cfg)

    def clear_src(self):
        self._set_srcs([])

    def choose_out_dir(self):
        d = filedialog.askdirectory(
            title="选择输出文件夹（所有结果都放这里）",
            initialdir=self.out_dir or self.cfg.get('last_out_dir')
            or (os.path.dirname(self.srcs[0]) if self.srcs else ""))
        if not d:
            return
        self.out_dir = os.path.normpath(d)
        self.cfg['last_out_dir'] = self.out_dir
        save_config(self.cfg)
        self._refresh_out_text()

    def use_src_dir(self):
        self.out_dir = ""
        self._refresh_out_text()

    # ---------------- 运行 ----------------
    def run(self):
        if self.busy:
            return
        srcs = list(self.srcs)
        if not srcs:
            messagebox.showwarning("提示", "请先选择原始手工 BOM 文件（可多选）。")
            return
        miss = [s for s in srcs if not os.path.isfile(s)]
        if miss:
            messagebox.showerror("错误", "以下文件不存在：\n%s" % "\n".join(miss[:8]))
            return
        pairs = plan_outputs(srcs, self.out_dir)
        for s, t in pairs:
            if os.path.abspath(s) == os.path.abspath(t):
                messagebox.showerror("错误", "输出文件与源文件同名，请改选输出文件夹：\n%s" % t)
                return
        exists = [t for _, t in pairs if os.path.exists(t)]
        if exists:
            msg = "以下 %d 个输出文件已存在，覆盖它们吗？\n\n%s" % (
                len(exists), "\n".join(os.path.basename(x) for x in exists[:8]))
            if len(exists) > 8:
                msg += "\n…（共 %d 个）" % len(exists)
            if not messagebox.askyesno("确认", msg):
                return
        # 选项在主线程快照，避免子线程读 Tk 变量
        opts = dict(fill_alt_qty=self.var_fill_qty.get(),
                    copy_group_cols=self.var_group_cols.get(),
                    renumber=self.var_renumber.get(),
                    keep_source_sheet=self.var_keep_src.get(),
                    price_mode='formula' if self.var_keep_price.get() else 'none')
        self.busy = True
        self.btn_run.config(state="disabled", text="处理中…")
        self.var_status.set("开始处理 …")
        self._draw_pb(0.02)
        threading.Thread(target=self._worker, args=(srcs, opts), daemon=True).start()

    def _worker(self, srcs, opts):
        try:
            def log(msg):
                self.root.after(0, lambda: self.var_status.set(msg))

            def prog(i, n, s, phase):
                self.root.after(0, lambda: self._on_progress(i, n, s, phase))
            reps, errs = process_many(srcs, self.out_dir, log=log,
                                      on_progress=prog, **opts)
            self.root.after(0, lambda: self._done(reps, errs))
        except Exception as e:
            err = str(e)
            self.root.after(0, lambda: self._fail(err))

    def _on_progress(self, i, n, s, phase):
        self.var_status.set("（%d/%d）%s  %s" % (i, n, os.path.basename(s), phase))
        self._draw_pb(min(0.98, (i - 1 + 0.5) / float(n)))

    def _done(self, reps, errs):
        self.busy = False
        self.btn_run.config(state="normal", text="开始处理")
        self._draw_pb(1.0 if not errs else 0.6)
        tot = sum(r['rows_total'] for r in reps)
        std = sum(r['rows_std'] for r in reps)
        alt = sum(r['rows_alt'] for r in reps)
        mode = reps[0]['price_mode'] if reps else 'none'
        lines = ["处理完成：成功 %d 个 / 失败 %d 个" % (len(reps), len(errs)),
                 "",
                 "合计 %d 行（标准 %d + 替代 %d）" % (tot, std, alt),
                 "含税单价 / 价税合计：%s" % ("已搬运原表价格" if mode != 'none' else "两列留空"),
                 "",
                 "输出："]
        for r in reps:
            lines.append("  · %s  →  %d 行" % (os.path.basename(r['dst']), r['rows_total']))
        if errs:
            lines += ["", "失败："] + ["  · %s：%s" % (os.path.basename(s), m)
                                    for s, m in errs[:6]]
        warn_all = []
        for r in reps:
            for w in r['warnings']:
                if w not in warn_all:
                    warn_all.append(w)
        if warn_all:
            lines += ["", "提示："] + ["· " + w for w in warn_all[:4]]
        self.var_status.set("处理完成：%d 个文件 / %d 行（标准 %d / 替代 %d）"
                            % (len(reps), tot, std, alt))
        if errs:
            messagebox.showwarning("处理完成（有失败）", "\n".join(lines))
        else:
            messagebox.showinfo("处理完成", "\n".join(lines))
        if reps and messagebox.askyesno("处理完成", "要打开结果文件所在文件夹吗？"):
            try:
                os.startfile(os.path.dirname(reps[0]['dst']))
            except Exception:
                pass

    def _fail(self, err):
        self.busy = False
        self.btn_run.config(state="normal", text="开始处理")
        self._draw_pb(0)
        self.var_status.set("处理失败")
        messagebox.showerror("处理失败", err)


def main():
    # Windows 高清 DPI
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass

    # 命令行：python bom_flatten_v1.0.py 源1 源2 ... [-o 输出文件夹] [--price]
    argv = sys.argv[1:]
    srcs, out_dir, keep_price = [], "", False
    i = 0
    while i < len(argv):
        a = argv[i]
        if a in ('-o', '--out') and i + 1 < len(argv):
            out_dir = argv[i + 1]
            i += 2
            continue
        if a in ('--price', '-p'):
            keep_price = True
            i += 1
            continue
        if not a.startswith('-'):
            srcs.append(a)
        i += 1

    if srcs:
        def say(m):
            print(m)
        mode = 'formula' if keep_price else 'none'
        reps, errs = process_many(srcs, out_dir, log=say, price_mode=mode)
        for r in reps:
            print("完成：%d 行（标准 %d / 替代 %d） -> %s"
                  % (r['rows_total'], r['rows_std'], r['rows_alt'], r['dst']))
            for w in r['warnings']:
                print("提示：%s" % w)
        for s, m in errs:
            print("失败：%s -> %s" % (s, m))
        print("合计：成功 %d 个 / 失败 %d 个" % (len(reps), len(errs)))
        sys.exit(1 if errs else 0)

    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
