# -*- coding: utf-8 -*-
"""BOM 成本核算工作台 v3.0.0

v3.0.0 更新：
  【代码质量与可维护性】
  · 修复 reveal_window() 末尾多出的 return 死代码
  · 修复 _FALLBACK_CHAR_RE 正则中 \uFE0F 多余的反斜杠
  · 提取魔法数 38 为常量 SYSTEM_BOM_CHECK_ROW，改一处即全局生效
  · 合并 clean_sheet_system_bom 中 6 段独立的 rows_to_clear 扫描循环为单次遍历
  · select_retained_row() 每组只调一次，第二次复用第一次结果（原调两次）
  · 提取共享 helper：_write_amount_formulas() / _clear_and_recolor_rows() / _restore_keep_all_prices()
  · 核心函数补充类型注解
  · save_config() 改为 dict 参数，调用方不再依赖位置参数顺序
  · 关键 try/except 块加日志，不再完全静默吞错
v2.9.0 更新：
  【整合「手工BOM预处理」为自动的预处理步骤】
  · 读到 ERP 原始「缩进式」手工 BOM（替代料塞在跨行合并块里）时**自动**先展开成
    「一行一料」：取消全部合并 + 替代料下移到标准料下面 + 在「数量」后插入「子项类型」列
  · 展开口径与独立的「手工BOM预处理 v1.0」逐条一致，所以「两步走」与「一步走」结果等价
  · 展开后「含税单价 / 价税合计」两列留空，仍由价格参考库补价（与两步走时的做法一致）
  · 不会重复展开：表头已有「子项类型」的表一律按原样处理
  · 展开失败不影响出结果：自动回退到原来的匹配补价路径
  · 「数量」列的合并块告警收紧：块内非首行的数量与同组标准料相同时不再刷屏
  【去除重复确认】
  · 每次运行只弹「一个」结果窗，且这一个自带「是否立即打开结果保存文件夹？」
  · 原来全部成功时会连弹「处理成功」+「核算完成 / 是否打开目标文件夹？」两次；
    部分失败时会先弹失败详情、紧接着再弹一次确认 —— 现已合并为一个窗
  · 失败详情与询问合并在同一窗（带警告图标）；一个都没成功时只报告、不问
  · 不再调用 ask_open_output_folder()（函数本体保留，便于复用）
  【修复启动观感：空白窗 / 位置跳变 / 卡顿】
  · 老表现：双击后先冒出一个**全白、且在左上角**的窗，卡约 0.7s，然后界面才出现、
    窗口再"跳"到中间。用户反馈为「先跳出一个框且不在屏幕正中，然后才是详细界面」。
  · 成因（实测钉住）：center_window() 里的 update_idletasks() 在 create_layout() 之前
    就触发了绘制 → 把「零控件」的空窗推上屏幕；此时窗口只有尺寸没有位置，
    Windows 按默认层叠位（实测 76,76）摆在左上角；随后 create_layout() 跑约 0.7s，
    空窗就冻在那儿；直到 mainloop 起才把 +640+230 的位置生效 → 于是"跳"了一下。
  · 现在：入口 root.withdraw() 藏起来 → 全部控件 + 参考库 + 启动日志建完 →
    reveal_window() 一次性「定位 → 显示 → 首帧画完」。全程只出现一个已经建好、
    已经在正中的窗；不再有空白窗，也不再有位置跳变。
  · 居中基准由「整屏」改为「工作区」（扣掉任务栏），并做夹紧：
    本机整屏 2560x1440 / 工作区 2560x1380，按工作区居中 y=200（原来 y=230，偏下半个任务栏高）；
    窗口比工作区还高时把标题栏顶到上边，绝不让标题栏跑出屏幕。
  【顺手把开窗速度提上来 ~0.3s】
  · 实测：Tk 第一次给 emoji 排版要枚举系统字体找回退字体，本机耗时 280~360ms
    （换 Segoe UI Emoji 也一样），之后同类字符只要 6~21ms。主界面第一个 emoji 是
    底部图例的 📋，这 0.3s 原本落在"建界面"阶段，等于让开窗白白多等 0.3s。
  · 现在：该 Label 先用等宽全角空格占位建出来（行宽几乎不变），窗口显示之后
    再补上真 emoji（_emoji_label / _apply_late_emoji）。实测开窗 1.43s → 1.10s。
v2.8.7 更新：
  【新增处理选项（来自 v1.1.5）】
  · 保留所有含税单价：含税单价列不做删减（整组无价者除外）
  · 按最低价核算：同组内取含税单价最低的一行作为取用行
  · 替代料数量对齐：取用替代料时数量自动对齐同组标准料
  【新增工具函数】
  · parse_number / decimals_of / round_like_price / is_same_number / get_display_width
  · open_folder_dialog / ask_open_output_folder
  【手工 BOM 独立处理】
  · 不再转交给系统 BOM 逻辑，改为内联"替代组保留"
  · 修复层级列识别错误导致后续所有行被误清空的 Bug
  【公式按行判断】
  · 数量有效 → =数量*单价；数量为空 → =单价
  【系统 BOM 关键字补全】
  · 数量列补上"数量"，层级列补上"零件层次"、"层次"
"""
import os
import sys
import re
import json
import time
import queue
import ctypes
import warnings
import threading
import traceback
import subprocess
from contextlib import contextmanager
from decimal import Decimal, ROUND_HALF_UP
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import openpyxl
from openpyxl.styles import PatternFill, Alignment, Font
from openpyxl.utils import get_column_letter
from PIL import Image, ImageTk

# ================= tkinterdnd2 拖放支持 =================
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    HAS_TKDND = True
except Exception:
    HAS_TKDND = False
    TkinterDnD = None
    DND_FILES = None


def parse_tkdnd_paths(data):
    """从拖放数据中提取所有 Excel 文件路径"""
    if not data:
        return []
    s = str(data)
    pattern = re.compile(
        r'[A-Za-z]:[\\/](?:(?![A-Za-z]:[\\/])[^<>:"|?*{}\r\n])+?\.(?:xlsx|xls|xlsm|xlsb)',
        re.IGNORECASE
    )
    results = []
    seen = set()
    for m in pattern.finditer(s):
        p = m.group(0).rstrip()
        key = p.lower()
        if key not in seen:
            seen.add(key)
            results.append(p)
    return results


# ================= Windows 高清 DPI =================
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

# ================= 窗口显示策略（v2.9.0：消除启动时的空白窗与位置跳变） =================
# 老问题（用户实测反馈）：双击后先冒出一个**全白、且不在屏幕正中**的窗，卡一下，再变成完整界面。
# 成因（已逐项实测）：
#   1) 原写法在 create_layout() 之前就调用了 root.update_idletasks()，
#      它把「一个控件都还没建」的空窗**提前推上屏幕**；
#   2) 此时窗口只有尺寸、没有位置（geometry("1280x980") 不带 +x+y），
#      Windows 就按默认层叠位置（实测 76,76）把它摆在左上角 —— 所以看着"没居中"；
#   3) 紧接着 create_layout() 要跑约 0.7s，空窗就这么冻在那儿 —— 这就是"卡顿"；
#   4) 等 mainloop 起来、位置才真正生效，于是窗口又"跳"到中间。
# 现在：入口先 root.withdraw() 把根窗口藏起来 → 控件全部建完 → 一次性 reveal：
#       定位 → 显示 → 把首帧画完。全程只出现「一个已经建好、而且已经在正中」的窗。
WIN_W, WIN_H = 1280, 980          # 窗口尺寸（逻辑像素）
SYSTEM_BOM_CHECK_ROW = 38          # 系统 BOM 元数据行数（第 SYSTEM_BOM_CHECK_ROW 行含「子项类型」表头，来源：ERP 导出格式）
_SPI_GETWORKAREA = 0x0030

# 需要 Windows「字体回退」的字符（emoji 等）：Tk 第一次给这类字符排版时，
# 会去枚举系统字体找能画它的那一个。本机实测**第一次约 280~360ms**，
# 之后同类字符只要 6~21ms —— 且与具体是哪个 emoji、指定什么字体都无关。
_FALLBACK_CHAR_RE = re.compile("[\U0001F000-\U0001FAFF\u2600-\u27BF\u2B00-\u2BFF️]")
_PLACEHOLDER = "\u3000"           # 全角空格：等宽占位，替换后行宽基本不变


def defer_emoji_text(text):
    """把文本里需要字体回退的字符换成等宽占位，返回 (占位文本, 是否被替换)。"""
    if _FALLBACK_CHAR_RE.search(text):
        return _FALLBACK_CHAR_RE.sub(_PLACEHOLDER, text), True
    return text, False


class _WorkAreaRect(ctypes.Structure):
    _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long),
                ("right", ctypes.c_long), ("bottom", ctypes.c_long)]


def get_work_area(screen_w: int, screen_h: int):
    """取「工作区」（扣掉任务栏）的 (left, top, right, bottom)。

    与 Tk 用同一坐标口径：本进程在导入时已设 DPI 感知，win32 与 Tk 都是物理像素；
    万一将来在不设 DPI 感知的宿主里跑，两边会同时被系统虚拟化，仍然自洽。
    取不到就退回整屏。
    """
    try:
        r = _WorkAreaRect()
        if ctypes.windll.user32.SystemParametersInfoW(_SPI_GETWORKAREA, 0, ctypes.byref(r), 0):
            if r.right > r.left and r.bottom > r.top:
                return r.left, r.top, r.right, r.bottom
    except Exception:
        pass
    return 0, 0, screen_w, screen_h


warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

# ================= 日志转发 =================
_LOG_CALLBACK = {'fn': None}


def _log(msg):
    fn = _LOG_CALLBACK.get('fn')
    if fn is not None:
        try:
            fn(msg)
        except Exception:
            pass
    try:
        print(msg)
    except Exception:
        pass


# ================= 企业物料编码规则 =================
CORP_PART_PREFIXES = [
    '1ACAD', '1ACBM', '1ACCR', '1ACDE', '1ACDG', '1ACGE', '1ACGT', '1ACMC',
    '1ACME', '1ACMS', '1ACPM', '1ACSC', '1ACSE', '1ACSP', '1ACTR',
    '1PACA', '1PACE', '1PACN', '1PALC', '1PAMA', '1PAPC', '1PAQT', '1PARE',
    '1PARF', '1PARY', '1PASW', '1PATM',
    '2PCBO', '2PCBA',
    '3EQAB', '3EQAC', '3EQAS', '3EQCA', '3EQCC', '3EQCD', '3EQCM', '3EQCT',
    '3EQEM', '3EQET', '3EQEW', '3EQFS', '3EQHC', '3EQPW', '3EQTG',
    '3SYBU', '3SYEE', '3SYFA', '3SYQF', '3SYSE', '3SYSF', '3SYSG', '3SYSP', '3SYSS',
    '4CACL',
    '5PMAS', '5PMPA',
    '5STFA', '5STMD', '5STPA', '5STPT', '5STTM',
    '5WRPY', '5WRWM'
]
PART_PREFIX_SET = set(CORP_PART_PREFIXES)
PART_CODE_PATTERN = re.compile(r'^[1-5][A-Z]{4}')
NO_FILL = PatternFill(fill_type=None)


def is_corporate_material_code(val) -> bool:
    if val is None:
        return False
    s = str(val).strip().upper()
    if not s:
        return False
    if any(s.startswith(p) for p in PART_PREFIX_SET):
        return True
    if PART_CODE_PATTERN.match(s):
        return True
    return False


def normalize_text(text: str) -> str:
    if not text:
        return ""
    s = str(text).lower().replace("（", "(").replace("）", ")")
    return re.sub(r"[\s\._\-]+", "", s)


def parse_price_with_currency_and_format(val, num_format="", usd_rate=7.2):
    if val is None:
        return None
    if isinstance(val, str) and val.strip().startswith("="):
        return None
    val_str = str(val).strip()
    if not val_str:
        return None
    fmt_str = str(num_format or "").upper()
    is_usd = ("USD" in val_str.upper()) or ("$" in val_str) or ("USD" in fmt_str) or ("$" in fmt_str)
    cleaned = (val_str.upper().replace("CNY", "").replace("USD", "")
               .replace("RMB", "").replace("$", "").replace("¥", "")
               .replace(",", "").strip())
    match = re.search(r"[-+]?\d*\.?\d+", cleaned)
    if match:
        try:
            num = float(match.group())
            return round(num * usd_rate, 4) if is_usd else round(num, 4)
        except ValueError:
            return None
    return None


# ================= v1.1.5 移植的工具函数 =================
def parse_number(val):
    """把单元格值解析成 float；解析不出来返回 None（空、文本、异常都返回 None）。"""
    if val is None:
        return None
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "").replace("¥", "").replace("￥", "")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def decimals_of(value) -> int:
    """取一个数值"看起来"有几位小数"""
    if value is None or isinstance(value, bool):
        return 0
    if isinstance(value, int):
        return 0
    if isinstance(value, float):
        s = repr(value)
        if "e" in s or "E" in s:
            try:
                return max(0, -Decimal(s).as_tuple().exponent)
            except Exception:
                return 0
        return len(s.split(".")[1]) if "." in s else 0
    s = str(value).strip().replace(",", "").replace("¥", "").replace("￥", "")
    if "." in s and s.lstrip("+-").replace(".", "", 1).isdigit():
        return len(s.split(".")[1])
    return 0


def round_like_price(product, price_value, min_decimals: int = 2):
    """把乘积修约到与含税单价相同的小数位数；四舍五入（Excel 口径）"""
    nd = max(decimals_of(price_value), min_decimals)
    quant = Decimal(1).scaleb(-nd)
    return float(Decimal(repr(product)).quantize(quant, rounding=ROUND_HALF_UP))


def is_same_number(a, b) -> bool:
    """比较两个单元格的值是否数值上相同；数值转不成时退回字符串比较"""
    na, nb = parse_number(a), parse_number(b)
    if na is not None and nb is not None:
        return abs(na - nb) < 1e-9
    return str(a if a is not None else "").strip() == str(b if b is not None else "").strip()


def has_value(p_val, a_val) -> bool:
    """判断单价 / 金额单元格是否算作"有取值" """
    p_str = str(p_val).strip() if p_val is not None else ""
    a_str = str(a_val).strip() if a_val is not None else ""
    return (p_str not in ("", "0", "0.0", "0.00")) or (a_str not in ("", "0", "0.0", "0.00"))


def select_retained_row(group, ws, price_col, amount_col, keep_lowest=False):
    """
    选出组内被取用的行号（None 表示整组都没取到价格）。
    keep_lowest=False —— 原规则：组内第一个"有取值"的行（标准优先）
    keep_lowest=True  —— 组内"有取值"的行里，取含税单价最低的一行
    """
    valued_rows = []
    for r in group:
        p_val = ws.cell(row=r, column=price_col).value
        a_val = ws.cell(row=r, column=amount_col).value
        if has_value(p_val, a_val):
            valued_rows.append(r)

    if not valued_rows:
        return None
    if not keep_lowest:
        return valued_rows[0]

    def price_key(r):
        num = parse_number(ws.cell(row=r, column=price_col).value)
        return num if (num is not None and num > 0) else float("inf")

    best = min(valued_rows, key=price_key)
    return best if price_key(best) != float("inf") else valued_rows[0]


def get_display_width(text: str) -> int:
    """中文按 2 字符、其他按 1 字符，计算显示宽度"""
    width = 0
    for char in str(text):
        if ord(char) > 127:
            width += 2
        else:
            width += 1
    return width


def open_folder_dialog(folder):
    """在系统文件管理器中打开指定文件夹"""
    folder = os.path.abspath(folder)
    if not os.path.isdir(folder):
        messagebox.showwarning("提示", f"文件夹不存在，无法打开：\n{folder}")
        return False
    try:
        if os.name == "nt":
            os.startfile(folder)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", folder])
        else:
            subprocess.Popen(["xdg-open", folder])
        return True
    except Exception as e:
        messagebox.showwarning("提示", f"无法打开目标文件夹：\n{e}")
        return False


def ask_open_output_folder(folder):
    """核算完成后询问是否打开目标文件夹"""
    if messagebox.askyesno(
        "核算完成",
        f"是否打开目标文件夹？\n\n{folder}",
        default=messagebox.YES,
    ):
        open_folder_dialog(folder)


# ================= 列分析 =================
def _trim_trailing_empty(raw_rows):
    if not raw_rows:
        return raw_rows, 0
    max_cols = max((len(r) for r in raw_rows), default=0)
    padded = [list(r) + [None] * (max_cols - len(r)) for r in raw_rows]
    last_valid = -1
    for c in range(max_cols - 1, -1, -1):
        for r in padded:
            v = r[c]
            if v is not None and str(v).strip() != "":
                last_valid = c
                break
        if last_valid >= 0:
            break
    if last_valid < 0:
        return [], 0
    keep = last_valid + 1
    return [r[:keep] for r in padded], keep


def _analyze_rows(raw_rows, cell_objects, max_cols):
    if not raw_rows or max_cols <= 0:
        return [], [], [], "", ""
    col_letters = [get_column_letter(i) for i in range(1, max_cols + 1)]
    keywords = ["料", "编码", "价", "单价", "数量", "规格", "名称", "单位", "订单", "供应商", "税", "金额", "单据"]
    actual_h_idx = 0
    max_h_score = -1
    for r_i, r_data in enumerate(raw_rows[:min(5, len(raw_rows))]):
        score = sum(1 for v in r_data if v and any(k in str(v) for k in keywords))
        if score > max_h_score:
            max_h_score = score
            actual_h_idx = r_i

    header_row = raw_rows[actual_h_idx]
    sample_row = raw_rows[actual_h_idx + 1] if len(raw_rows) > actual_h_idx + 1 else [None] * max_cols

    dropdown_options = []
    for idx, col_let in enumerate(col_letters):
        h_val = str(header_row[idx] or "").strip()
        s_val = str(sample_row[idx] or "").strip()
        if len(s_val) > 12:
            s_val = s_val[:12] + ".."
        label = f"[{col_let}]"
        if h_val:
            label += f" {h_val}"
        elif s_val:
            label += f" (例:{s_val})"
        dropdown_options.append(label)

    code_scores = {}
    for c_i in range(max_cols):
        h_text = str(header_row[c_i] or "").strip()
        if "替代" in h_text:
            continue
        cnt = 0
        for r_data in raw_rows[actual_h_idx + 1:]:
            if c_i < len(r_data) and is_corporate_material_code(r_data[c_i]):
                cnt += 1
        code_scores[c_i] = cnt

    detected_code_let = ""
    if code_scores:
        best_c_idx, best_c_score = max(code_scores.items(), key=lambda x: x[1])
        if best_c_score > 0:
            detected_code_let = col_letters[best_c_idx]

    exclude_kws = ["单位", "数量", "条款", "日期", "时间", "币种", "税额", "金额", "合计", "备注", "部门", "员",
                   "组织", "方式", "类型"]
    priority_keywords = [
        ("最终价(原币)", 100), ("采购订单行最终价(原币)", 100), ("最终价", 90),
        ("原币含税单价", 85), ("含税单价", 80), ("原币单价", 70),
        ("采购单价", 65), ("单价", 50),
    ]
    price_scores = {}
    r1_row = raw_rows[0] if raw_rows else [None] * max_cols
    for c_i in range(max_cols):
        h_curr = str(header_row[c_i] or "").strip()
        h_r1 = str(r1_row[c_i] or "").strip()
        comb_h = f"{h_r1} {h_curr}".strip()
        if any(ex in h_curr for ex in exclude_kws):
            continue
        norm_comb = normalize_text(comb_h)
        base_pts = 0
        for kw, pts in priority_keywords:
            if normalize_text(kw) in norm_comb:
                base_pts = max(base_pts, pts)
        if base_pts > 0:
            num_cnt = 0
            for r_obj in cell_objects[actual_h_idx + 1:]:
                if c_i < len(r_obj):
                    c_obj = r_obj[c_i]
                    try:
                        nf = getattr(c_obj, 'number_format', '')
                        if parse_price_with_currency_and_format(c_obj.value, nf) is not None:
                            num_cnt += 1
                    except Exception:
                        pass
            if num_cnt > 0:
                price_scores[c_i] = base_pts + (num_cnt * 10)

    detected_price_let = ""
    if price_scores:
        best_p_idx = max(price_scores.items(), key=lambda x: x[1])[0]
        detected_price_let = col_letters[best_p_idx]

    preview_rows = raw_rows[actual_h_idx: actual_h_idx + 8]
    return col_letters, preview_rows, dropdown_options, detected_code_let, detected_price_let


def _guess_amount_from_options(dropdown_options):
    for opt in dropdown_options:
        up = str(opt).upper()
        if any(k in up for k in ["价税合计", "原币价税合计", "金额", "总价", "总金额"]):
            return parse_col_letter(opt)
    return ""


def parse_col_letter(option_str: str) -> str:
    if not option_str:
        return ""
    s = str(option_str).strip()
    if s.startswith("[") and "]" in s:
        return s[1:s.index("]")].strip().upper()
    parts = s.replace("列", " ").split()
    return parts[0].upper() if parts else ""


def find_actual_header_row(ws, max_scan_rows=5) -> int:
    keywords = ["料", "编码", "价", "单价", "数量", "规格", "名称", "单位", "订单", "供应商", "税", "金额", "单据"]
    best_row = 1
    max_score = -1
    limit_row = min(ws.max_row, max_scan_rows)
    for r in range(1, limit_row + 1):
        row_vals = [str(ws.cell(row=r, column=c).value or "").strip() for c in range(1, min(ws.max_column + 1, 40))]
        score = sum(1 for v in row_vals if v and any(k in v for k in keywords))
        if score > max_score:
            max_score = score
            best_row = r
    return best_row


def find_code_column_by_rules(ws, header_row=1, max_scan_rows=60) -> int:
    max_row = min(ws.max_row, max_scan_rows)
    if max_row <= header_row:
        return 1
    col_scores = {}
    for c in range(1, ws.max_column + 1):
        h_val = str(ws.cell(row=header_row, column=c).value or "").strip()
        if "替代" in h_val:
            continue
        score = 0
        for r in range(header_row + 1, max_row + 1):
            val = ws.cell(row=r, column=c).value
            if is_corporate_material_code(val):
                score += 1
        col_scores[c] = score
    if not col_scores:
        return None
    best_col, best_score = max(col_scores.items(), key=lambda x: x[1])
    return best_col if best_score > 0 else None


# ================= 快速透视（价格库用） =================
def fast_inspect_and_detect_excel(excel_path: str, max_rows: int = 25):
    if not excel_path or not os.path.exists(excel_path):
        return [], [], [], "", ""
    wb = None
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        ws = wb.active
        raw_rows = []
        cell_objects = []
        for row in ws.iter_rows(min_row=1, max_row=max_rows, values_only=False):
            cell_objects.append(list(row))
            raw_rows.append([c.value for c in row])
        if not raw_rows:
            return [], [], [], "", ""
        max_cols_raw = max(len(r) for r in raw_rows)
        padded = [list(r) + [None] * (max_cols_raw - len(r)) for r in raw_rows]
        trimmed, keep = _trim_trailing_empty(padded)
        if not trimmed or keep <= 0:
            return [], [], [], "", ""
        trimmed_cells = [list(r[:keep]) for r in cell_objects]
        return _analyze_rows(trimmed, trimmed_cells, keep)
    except Exception as e:
        _log(f"快速解析失败: {e}")
        return [], [], [], "", ""
    finally:
        if wb:
            try:
                wb.close()
            except Exception:
                pass


_INSPECT_CACHE = {}
_INSPECT_CACHE_MAX = 24


def cached_fast_inspect(excel_path: str, max_rows: int = 25):
    key = None
    try:
        st = os.stat(excel_path)
        key = (os.path.abspath(excel_path), int(st.st_mtime), int(st.st_size), int(max_rows))
    except Exception:
        key = None
    if key is not None:
        cached = _INSPECT_CACHE.get(key)
        if cached is not None:
            return cached
    result = fast_inspect_and_detect_excel(excel_path, max_rows=max_rows)
    if key is not None and result and result[0]:
        if len(_INSPECT_CACHE) >= _INSPECT_CACHE_MAX:
            try:
                _INSPECT_CACHE.pop(next(iter(_INSPECT_CACHE)), None)
            except Exception:
                _INSPECT_CACHE.clear()
        _INSPECT_CACHE[key] = result
    return result


def clear_inspect_cache():
    try:
        _INSPECT_CACHE.clear()
    except Exception:
        pass


# ================= 多 Sheet 一次性透视（BOM 用） =================
def _build_sheet_info(raw_rows, cell_objects, bom_check_row=38):
    r1_texts = [str(v or "").strip() for v in (raw_rows[0] if raw_rows else [])]
    r_check_texts = []
    if len(raw_rows) >= bom_check_row:
        r_check_texts = [str(v or "").strip() for v in raw_rows[bom_check_row - 1]]
    bom_type = 'system' if (r_check_texts and "子项类型" in r_check_texts and "子项类型" not in r1_texts) else 'manual'

    trimmed, keep = _trim_trailing_empty(raw_rows)
    if not trimmed or keep <= 0:
        return {
            "col_letters": [], "raw_rows": [], "dropdown_options": [],
            "auto_code": "", "auto_price": "", "auto_amount": "",
            "code_col": "", "price_col": "", "amount_col": "",
            "bom_type": bom_type,
        }
    trimmed_cells = [list(r[:keep]) for r in cell_objects]
    col_letters, preview_rows, dropdown_options, auto_code, auto_price = _analyze_rows(trimmed, trimmed_cells, keep)
    auto_amount = _guess_amount_from_options(dropdown_options)
    return {
        "col_letters": col_letters,
        "raw_rows": preview_rows,
        "dropdown_options": dropdown_options,
        "auto_code": auto_code,
        "auto_price": auto_price,
        "auto_amount": auto_amount,
        "code_col": auto_code,
        "price_col": auto_price,
        "amount_col": auto_amount,
        "bom_type": bom_type,
    }


def inspect_excel_all_sheets(excel_path, max_rows=25, bom_check_row=38):
    result = {"sheet_order": [], "sheets": {}}
    if not excel_path or not os.path.exists(excel_path):
        return result
    wb = None
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        read_until = max(max_rows, bom_check_row)
        for sn in wb.sheetnames:
            result["sheet_order"].append(sn)
            try:
                ws = wb[sn]
                raw_rows = []
                cell_objects = []
                for row in ws.iter_rows(min_row=1, max_row=read_until, values_only=False):
                    cell_objects.append(list(row))
                    raw_rows.append([c.value for c in row])
                max_cols_raw = max((len(r) for r in raw_rows), default=0)
                padded = [list(r) + [None] * (max_cols_raw - len(r)) for r in raw_rows]
                info = _build_sheet_info(padded, cell_objects, bom_check_row)
                result["sheets"][sn] = info
            except Exception as e:
                _log(f"Sheet [{sn}] 解析失败: {e}")
                result["sheets"][sn] = {
                    "col_letters": [], "raw_rows": [], "dropdown_options": [],
                    "auto_code": "", "auto_price": "", "auto_amount": "",
                    "code_col": "", "price_col": "", "amount_col": "",
                    "bom_type": "manual",
                }
    except Exception as e:
        _log(f"打开文件失败: {e}")
    finally:
        if wb:
            try:
                wb.close()
            except Exception:
                pass
    return result


# ================= 路径与配置 =================
if getattr(sys, 'frozen', False):
    RESOURCE_DIR = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(sys.executable)))
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    RESOURCE_DIR = os.path.dirname(os.path.abspath(__file__))
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_FILE = os.path.join(BASE_DIR, "cleaner_config.json")


def load_config():
    default_config = {
        "last_bom_input_dir": r"D:\工作\成本核算-脚本版\原始数据",
        "last_price_db_dir": r"D:\工作\采购请购单",
        "last_output_dir": r"D:\工作\成本核算-脚本版\核算后数据",
        "usd_exchange_rate": "7.20",
        "price_db_list": [],
        "keep_all_prices": False,       # ★ v1.1.5 移植
        "keep_lowest_price": False,     # ★ v1.1.5 移植
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
                return {**default_config, **saved}
        except Exception:
            return default_config
    return default_config


def save_config(bom_dir, price_dir, output_dir, price_db_list, usd_rate,
                keep_all_prices=None, keep_lowest_price=None):
    try:
        config = {
            "last_bom_input_dir": bom_dir,
            "last_price_db_dir": price_dir,
            "last_output_dir": output_dir,
            "usd_exchange_rate": usd_rate,
            "price_db_list": price_db_list,
        }
        if keep_all_prices is not None:
            config["keep_all_prices"] = bool(keep_all_prices)
        if keep_lowest_price is not None:
            config["keep_lowest_price"] = bool(keep_lowest_price)
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=4)
    except Exception as e:
        print(f"[save_config] 保存配置失败: {e}", file=sys.stderr)


def inspect_file_sheet_names(excel_path: str):
    if not excel_path or not os.path.exists(excel_path):
        return []
    wb = None
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True)
        return wb.sheetnames
    except Exception as e:
        print(f"[inspect_file_sheet_names] 读取失败 {excel_path}: {e}", file=sys.stderr)
        return []
    finally:
        if wb:
            try:
                wb.close()
            except Exception:
                pass


def load_multi_price_dicts(db_config_list: list, usd_rate: float = 7.2) -> list:
    loaded_dbs = []
    for db in db_config_list:
        path = db.get("path", "").strip()
        code_let = parse_col_letter(db.get("code_col", ""))
        price_let = parse_col_letter(db.get("price_col", ""))
        if not path or not os.path.exists(path):
            continue
        c_idx = openpyxl.utils.column_index_from_string(code_let) if code_let else 0
        p_idx = openpyxl.utils.column_index_from_string(price_let) if price_let else 0
        if c_idx <= 0 or p_idx <= 0:
            continue
        wb = None
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.active
            actual_header_row = find_actual_header_row(ws, max_scan_rows=5)
            p_map = {}
            max_idx = max(c_idx - 1, p_idx - 1)
            for row in ws.iter_rows(min_row=actual_header_row + 1, values_only=False):
                if len(row) <= max_idx:
                    continue
                c_code = row[c_idx - 1]
                c_price = row[p_idx - 1]
                if c_code.value is not None and c_price.value is not None:
                    code = str(c_code.value).strip()
                    if not code:
                        continue
                    p_val = parse_price_with_currency_and_format(
                        c_price.value, num_format=c_price.number_format, usd_rate=usd_rate)
                    if p_val is not None:
                        if code not in p_map or (p_map[code] == 0 and p_val > 0):
                            p_map[code] = p_val
            loaded_dbs.append({"name": os.path.basename(path), "map": p_map})
        except Exception as e:
            _log(f"加载价格库失败: {e}")
        finally:
            if wb:
                try:
                    wb.close()
                except Exception:
                    pass
    return loaded_dbs


# ================= 业务规则 =================
def is_invalid_part_code(code_val) -> bool:
    if code_val is None:
        return False
    code = str(code_val).strip()
    if not code:
        return False
    if code.startswith('4'):
        return True
    if '-' in code:
        prefix = code.split('-')[0]
        if len(prefix) > 7:
            return True
    return False


def is_battery_cell(code_val, name_val) -> bool:
    name_str = str(name_val or "").strip()
    code_str = str(code_val or "").strip()
    return ("电芯" in name_str) or code_str.startswith("4CACL")


def get_subordinate_rows(start_row, max_row, level_map):
    sub_rows = []
    parent_level = level_map.get(start_row, None)
    if parent_level is None or parent_level == 999:
        return sub_rows
    for r in range(start_row + 1, max_row + 1):
        r_level = level_map.get(r, None)
        if r_level is not None and r_level > parent_level:
            sub_rows.append(r)
        else:
            break
    return sub_rows


# ★ v3.0.0 性能：复用 Alignment 对象（原代码每个单元格都 new 一个，800×21 = 16800 个临时对象）
_ALIGN_CV = Alignment(vertical="center", wrap_text=False)

def auto_fit_sheet(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            cell.alignment = _ALIGN_CV
            if cell.value is not None:
                val_str = str(cell.value)
                if not val_str.startswith("="):
                    for line in val_str.split("\n"):
                        w = get_display_width(line)
                        if w > max_len:
                            max_len = w
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 60)
    for row_idx in range(1, ws.max_row + 1):
        ws.row_dimensions[row_idx].height = 26 if row_idx == 1 else 22


# ================= 共享 Helper（v3.0.0：消除 system/manual BOM 的重复代码） =================

def _write_amount_formulas(ws, start_row: int, max_row: int,
                            code_col: int, price_col: int, amount_col: int,
                            usage_col: int | None, price_let: str, usage_let: str | None,
                            name_col: int | None = None,
                            _code_cache: dict | None = None,
                            _name_cache: dict | None = None) -> tuple[int, int]:
    """对指定行范围逐行写价税合计公式。

    逻辑：
      · 跳过编码为空 / 无效编码的行
      · 跳过电芯行（若 name_col 已提供）
      · 跳过含税单价为空或已是公式的行
      · 数量有效 → =数量*单价；数量无效 → =单价

    返回 (总公式数, 其中数量×价格数)
    """
    formula_count = 0
    formula_mul_count = 0
    for r in range(start_row, max_row + 1):
        code_val = str(_code_vals.get(r) or "").strip()
        if not code_val or is_invalid_part_code(code_val):
            continue
        if name_col is not None:
            name_val = ws.cell(row=r, column=name_col).value
            if is_battery_cell(code_val, name_val):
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

    return formula_count, formula_mul_count


def _clear_row(ws, r: int, price_col: int, amount_col: int, keep_all_prices: bool) -> None:
    """清空单行的含税单价和价税合计（keep_all_prices 时只清价税合计）。"""
    if not keep_all_prices:
        ws.cell(row=r, column=price_col).value = None
        ws.cell(row=r, column=price_col).fill = NO_FILL
    ws.cell(row=r, column=amount_col).value = None
    ws.cell(row=r, column=amount_col).fill = NO_FILL


def _restore_keep_all_prices(ws, orig_price_values: dict, groups: list,
                              group_has_value: list, price_col: int,
                              start_row: int, max_row: int) -> None:
    """keep_all_prices 模式：还原含税单价为原值，整组无价的清空。"""
    clear_price_rows: set[int] = set()
    for g_idx, group in enumerate(groups):
        if not group_has_value[g_idx]:
            clear_price_rows.update(group)
    for r in range(start_row, max_row + 1):
        if r in clear_price_rows:
            ws.cell(row=r, column=price_col).value = None
        else:
            ws.cell(row=r, column=price_col).value = orig_price_values.get(r)


# ================= 系统 BOM 清洗 =================

def clean_sheet_system_bom(ws: openpyxl.worksheet.worksheet.Worksheet, multi_dbs: list | None,
                          keep_all_prices: bool = False, keep_lowest: bool = False) -> None:
    r1_vals = [str(ws.cell(row=1, column=c).value or "").strip()
               for c in range(1, min(ws.max_column, 20) + 1)]
    already_flat = ("子项类型" in r1_vals) or ("料品编码" in r1_vals) or ("料品名称" in r1_vals)

    if not already_flat:
        if hasattr(ws, '_images'):
            ws._images.clear()
        for merged_cell in list(ws.merged_cells.ranges):
            if merged_cell.min_row <= SYSTEM_BOM_CHECK_ROW - 1:
                ws.unmerge_cells(str(merged_cell))
        ws.delete_rows(1, SYSTEM_BOM_CHECK_ROW - 1)
        for merged_cell in list(ws.merged_cells.ranges):
            if merged_cell.min_row == 1:
                ws.unmerge_cells(str(merged_cell))
        _log("  · 已删除前 SYSTEM_BOM_CHECK_ROW - 1 行元数据（系统 BOM 标准格式）")
    else:
        _log("  · 检测到第 1 行已是表头，跳过删除前 SYSTEM_BOM_CHECK_ROW - 1 行（防止表头丢失）")

    header_before = [str(ws.cell(row=1, column=c).value or "").strip()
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

    header = [str(ws.cell(row=1, column=c).value or "").strip()
              for c in range(1, ws.max_column + 1)]
    type_col = header.index("子项类型") + 1 if "子项类型" in header else 2

    price_col = None
    for kw in ["含税单价", "原币含税单价", "单价", "价格", "最终价"]:
        if kw in header:
            price_col = header.index(kw) + 1
            break

    amount_col = None
    for kw in ["价税合计", "原币价税合计", "总价", "金额", "总金额", "合计金额"]:
        if kw in header:
            amount_col = header.index(kw) + 1
            break

    max_c = ws.max_column
    if not price_col:
        max_c += 1
        price_col = max_c
        ws.cell(row=1, column=price_col).value = "含税单价"
    else:
        ws.cell(row=1, column=price_col).value = "含税单价"

    if not amount_col:
        max_c += 1
        amount_col = max_c
        ws.cell(row=1, column=amount_col).value = "价税合计"
    else:
        ws.cell(row=1, column=amount_col).value = "价税合计"

    code_col = find_code_column_by_rules(ws, header_row=1)
    if not code_col:
        code_col = 3
        for kw in ["料品编码", "子项编码", "物料编码", "物料代码", "料号"]:
            for idx, h in enumerate(header, start=1):
                if kw in h and "替代" not in h:
                    code_col = idx
                    break
    name_col = 5
    for kw in ["料品名称", "子项名称", "物料名称", "品名"]:
        if kw in header:
            name_col = header.index(kw) + 1
            break

    level_col = 1
    for kw in ["展开级别", "层级", "级别", "BOM层级", "零件层次", "层次"]:
        if kw in header:
            level_col = header.index(kw) + 1
            break

    usage_col = None
    for kw in ["实际用量", "标准用量", "用量", "数量", "基本用量", "单位用量"]:
        if kw in header:
            usage_col = header.index(kw) + 1
            break

    max_row = ws.max_row
    real_max_row = max_row
    for r in range(max_row, 1, -1):
        if any(ws.cell(row=r, column=c).value is not None for c in range(1, ws.max_column + 1)):
            real_max_row = r
            break
    max_row = real_max_row

    if max_row < 2:
        return

    # ★ v3.0.0 性能：一次性把 code/name 列的值 + 判断结果读入内存，
    #   避免后续循环中反复 ws.cell() + str() + is_invalid_part_code() 等调用
    _code_vals: dict = {}
    _name_vals: dict = {}
    _is_invalid: dict = {}   # 预计算 is_invalid_part_code 结果
    _is_battery: dict = {}   # 预计算 is_battery_cell 结果
    for r in range(2, max_row + 1):
        cv = ws.cell(row=r, column=code_col).value
        nv = ws.cell(row=r, column=name_col).value
        _code_vals[r] = cv
        _name_vals[r] = nv
        _is_invalid[r] = is_invalid_part_code(cv)
        _is_battery[r] = is_battery_cell(cv, nv)

    price_let = get_column_letter(price_col)
    usage_let = get_column_letter(usage_col) if usage_col else None

    level_map = {}
    for r in range(2, max_row + 1):
        lvl_val = ws.cell(row=r, column=level_col).value
        parsed_lvl = None
        if lvl_val is not None:
            raw_str = str(lvl_val).strip()
            digits = "".join(filter(str.isdigit, raw_str))
            if digits and len(digits) <= 3:
                parsed_lvl = int(digits)
        level_map[r] = parsed_lvl if parsed_lvl is not None else 999

    groups = []
    current_group = []
    for r in range(2, max_row + 1):
        item_type = str(ws.cell(row=r, column=type_col).value or "").strip()
        if item_type == "标准":
            if current_group:
                groups.append(current_group)
            current_group = [r]
        elif item_type == "替代":
            if current_group:
                current_group.append(r)
            else:
                current_group = [r]
        else:
            if current_group:
                groups.append(current_group)
                current_group = []
    if current_group:
        groups.append(current_group)

    # ★ v1.1.5 移植：备份含税单价（当 keep_all_prices）
    orig_price_values = {}
    if keep_all_prices:
        for r in range(2, max_row + 1):
            orig_price_values[r] = ws.cell(row=r, column=price_col).value

    # 未保留的替代行收集
    discarded_substitute_rows = []
    # ★ v3.0.0：每组只调一次 select_retained_row，结果存 dict 供后续复用
    group_retained_rows: dict[int, int | None] = {}
    for group in groups:
        retained_row = select_retained_row(group, ws, price_col, amount_col, keep_lowest)
        group_retained_rows[group[0]] = retained_row
        for r in group:
            t_val = str(ws.cell(row=r, column=type_col).value or "").strip()
            if t_val == "替代" and r != retained_row:
                discarded_substitute_rows.append(r)

    # ★ v3.0.0：合并 6 段独立扫描为单次遍历（原扫 6 遍 → 现扫 1 遍）
    rows_to_clear = set()
    rows_to_clear.update(discarded_substitute_rows)
    for dis_r in discarded_substitute_rows:
        rows_to_clear.update(get_subordinate_rows(dis_r, max_row, level_map))

    for r in range(2, max_row + 1):
        c_val = _code_vals.get(r)
        n_val = _name_vals.get(r)
        c_str = str(c_val or "").strip()

        # 检查自身是否应清除
        should_clear = False
        if _is_battery.get(r):
            should_clear = True
        elif _is_invalid.get(r):
            should_clear = True
        elif not c_str:
            should_clear = True

        if should_clear:
            rows_to_clear.add(r)
            rows_to_clear.update(get_subordinate_rows(r, max_row, level_map))
        elif c_str.startswith('4'):
            sub_rows = get_subordinate_rows(r, max_row, level_map)
            if sub_rows:
                for sub_r in sub_rows:
                    sub_c = str(ws.cell(row=sub_r, column=code_col).value or "").strip()
                    if not (sub_c and sub_c[0].isdigit()):
                        rows_to_clear.add(sub_r)

    # ★ v3.0.0：使用共享 helper
    for r in rows_to_clear:
        _clear_row(ws, r, price_col, amount_col, keep_all_prices)

    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    orange_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

    group_has_value = []
    for g_idx, group in enumerate(groups):
        standard_rows = [r for r in group
                         if str(ws.cell(row=r, column=type_col).value or "").strip() == "标准"]

        # ★ v3.0.0：复用第一次的 select_retained_row 结果
        actual_retained_row = group_retained_rows.get(group[0])
        group_has_value.append(actual_retained_row is not None)

        for r in group:
            if r != actual_retained_row:
                _clear_row(ws, r, price_col, amount_col, keep_all_prices)

        if actual_retained_row is not None:
            retained_type = str(ws.cell(row=actual_retained_row, column=type_col).value or "").strip()
            if retained_type != "标准":
                # ★ v1.1.5 移植：取替代料时数量对齐同组标准料
                if usage_col is not None and standard_rows:
                    std_qty = ws.cell(row=standard_rows[0], column=usage_col).value
                    if std_qty is not None and str(std_qty).strip() != "":
                        sub_qty = ws.cell(row=actual_retained_row, column=usage_col).value
                        if not is_same_number(sub_qty, std_qty):
                            ws.cell(row=actual_retained_row, column=usage_col).value = std_qty

                if not is_invalid_part_code(_code_vals.get(actual_retained_row)):
                    if not keep_all_prices:
                        ws.cell(row=actual_retained_row, column=price_col).fill = yellow_fill
                    ws.cell(row=actual_retained_row, column=amount_col).fill = yellow_fill
                for s_row in standard_rows:
                    if not is_invalid_part_code(_code_vals.get(s_row)):
                        if not keep_all_prices:
                            ws.cell(row=s_row, column=price_col).fill = yellow_fill
                        ws.cell(row=s_row, column=amount_col).fill = yellow_fill
        else:
            for s_row in standard_rows:
                if s_row in rows_to_clear:
                    continue
                code_val = str(_code_vals.get(s_row) or "").strip()
                if not code_val:
                    continue
                if is_invalid_part_code(code_val):
                    continue
                found_price = None
                if multi_dbs:
                    for db in multi_dbs:
                        price_map = db.get("map", {})
                        if code_val in price_map:
                            found_price = price_map[code_val]
                            break
                if found_price is not None:
                    ws.cell(row=s_row, column=price_col).value = found_price
                    ws.cell(row=s_row, column=price_col).fill = NO_FILL
                    ws.cell(row=s_row, column=amount_col).fill = NO_FILL
                else:
                    ws.cell(row=s_row, column=price_col).fill = orange_fill
                    ws.cell(row=s_row, column=amount_col).fill = orange_fill

    # ★ v3.0.0：提取为共享 helper
    if keep_all_prices:
        _restore_keep_all_prices(ws, orig_price_values, groups,
                                  group_has_value, price_col, 2, max_row)

    # 写公式（★ v3.0.0：提取为共享 helper，系统/手工 BOM 共用）
    formula_count, formula_mul_count = _write_amount_formulas(
        ws, 2, max_row, code_col, price_col, amount_col, usage_col,
        price_let, usage_let, name_col=name_col,
        _code_cache=_code_vals, _name_cache=_name_vals)

    _log(f"  · 已重写 {formula_count} 行价税合计公式"
         f"（{formula_mul_count} 行为 数量×价格，"
         f"{formula_count - formula_mul_count} 行为仅价格）")

    sum_row = max_row + 1
    amount_col_letter = get_column_letter(amount_col)
    ws.cell(row=sum_row, column=type_col).value = "合计"
    ws.cell(row=sum_row, column=amount_col).value = \
        f"=SUM({amount_col_letter}2:{amount_col_letter}{max_row})"
    auto_fit_sheet(ws)


# ================= 手工 BOM 展开（v2.9.0：整合「手工BOM预处理 v1.0」） =================
# 背景：ERP 导出的原始「手工 BOM」是**缩进式**的——一个标准料占一个跨行合并块，
#       第 1 条替代料藏在标准行自己的「替代料物料编码」列里，其余替代在块内后续行。
#       而下面 clean_sheet_manual_bom 需要「一行一料 + 子项类型列」才能做替代组保留。
#       以前必须先用独立的「手工BOM预处理.exe」展开成「-展开.xlsx」再拿进来核算，两步走。
#       v2.9.0 把展开内联成**自动的预处理步骤**：读到缩进式 BOM 就地展开，接着补价，一次跑完。
#
# 口径与「手工BOM预处理 v1.0」逐条一致（这样才能保证 v2.9.0 ≡「先跑 v1.0 再跑 v2.8.7」）：
#   · 替代行「数量」 = 复制同组标准料的数量
#   · 替代行「位号」 = 留空（位号属于标准料）
#   · 替代行「层次 / 图纸 / 备注」 = 跟随同组标准料
#   · 原替代列（替代类型 / 替代料编码 / 品名 / 规格 / 品牌 / MPN / 用量）整段删除，
#     在「数量」之后插入「子项类型」列，取值 标准 / 替代
#   · 序号重排为 1..N 连续；展开结果**零合并单元格**
#   · 「含税单价」「价税合计」两列**留空**——交回 clean_sheet_manual_bom 用价格参考库补价
#     （独立程序那一步用户用的也是留空口径，所以两步走的效果不变）

FLAT_MARK_STD = "标准"
FLAT_MARK_ALT = "替代"

# 源表列位（表头识别失败时的兜底），与 v1.0 的 FALLBACK 一致
FLAT_FALLBACK = dict(seq=1, level_first=2, level_last=9, code=10, name=11, spec=12,
                     brand=13, mpn=14, ref=15, qty=16, alt_type=17, alt_code=18,
                     alt_name=19, alt_spec=20, alt_brand=21, alt_mpn=22, alt_qty=23,
                     drawing=24, remark=25, price=26, amount=27)

# 展开后的表头（21 列）
FLAT_OUT_HEADERS = [
    "序号", "零件层次", "", "", "", "", "", "", "",
    "物料编码", "品名", "规格", "品牌", "MPN", "位号", "数量",
    "子项类型",
    "图纸（有无图件：2D图做区分）", "备注", "含税单价", "价税合计",
]
FLAT_NCOL = len(FLAT_OUT_HEADERS)          # 21
FLAT_MARK_COL = 17                         # 新增的标记列
FLAT_PRICE_COL = 20
FLAT_AMOUNT_COL = 21

FLAT_HDR_FONT = Font(name="宋体", size=12, bold=True)
FLAT_HDR_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
FLAT_DATA_FONT = Font(name="宋体", size=11)


class BomFlattenError(Exception):
    """展开阶段的预期错误（原因原样打日志，不中断整批）"""
    pass


def _flat_norm(v):
    """表头/取值归一化：去掉换行、回车与所有空白"""
    if v is None:
        return ""
    return "".join(str(v).split())


def _flat_blank(v):
    return v is None or str(v).strip() == ""


def find_flatten_header_row(ws, max_scan=80):
    """找出含「物料编码」表头的那一行（不写死第 1 行，兼容旧版 37 行页头）"""
    for r in range(1, min(ws.max_row, max_scan) + 1):
        for c in range(1, ws.max_column + 1):
            if _flat_norm(ws.cell(row=r, column=c).value) == "物料编码":
                return r
    raise BomFlattenError("没找到含「物料编码」表头的行")


def build_flatten_col_map(ws, hr):
    """按表头文字定位列；缺关键列就抛 BomFlattenError 并附上实际读到的表头"""
    hdrs = [(c, _flat_norm(ws.cell(row=hr, column=c).value))
            for c in range(1, ws.max_column + 1)]

    def pick(pred, occ=0):
        hits = [c for c, t in hdrs if t and pred(t)]
        return hits[occ] if len(hits) > occ else None

    m = {}
    m['seq'] = pick(lambda t: t == "序号") or FLAT_FALLBACK['seq']
    m['code'] = pick(lambda t: t == "物料编码")
    m['name'] = pick(lambda t: t == "品名")
    m['spec'] = pick(lambda t: t == "规格")
    m['ref'] = pick(lambda t: t == "位号")
    m['qty'] = pick(lambda t: t == "数量")
    # 单价/总价兼容源表写成「含税单价」「价税合计」（精确匹配，不会误吃「未税单价」）
    m['price'] = pick(lambda t: t in ("单价", "含税单价"))
    m['amount'] = pick(lambda t: t in ("总价", "价税合计"))
    m['drawing'] = pick(lambda t: "图纸" in t)
    m['remark'] = pick(lambda t: "备注" in t)
    # 主料的 品牌/MPN 取第 1 个，替代料取第 2 个
    m['brand'] = pick(lambda t: t == "品牌", 0)
    m['alt_brand'] = pick(lambda t: t == "品牌", 1)
    m['mpn'] = pick(lambda t: t == "MPN", 0)
    m['alt_mpn'] = pick(lambda t: t == "MPN", 1)
    # 替代块
    m['alt_type'] = pick(lambda t: "替代" in t and "类型" in t)
    m['alt_code'] = pick(lambda t: "替代" in t and "编码" in t)
    m['alt_name'] = pick(lambda t: "替代" in t and "品名" in t)
    m['alt_spec'] = pick(lambda t: "替代" in t and "规格" in t)
    m['alt_qty'] = pick(lambda t: "替代" in t and "用量" in t)

    need = [('code', '物料编码'), ('name', '品名'), ('spec', '规格'), ('qty', '数量'),
            ('alt_code', '替代料物料编码'), ('alt_name', '替代料品名'),
            ('alt_spec', '替代料规格'), ('brand', '品牌'), ('alt_brand', '品牌(第2个)'),
            ('mpn', 'MPN'), ('alt_mpn', 'MPN(第2个)')]
    missing = [lab for k, lab in need if not m.get(k)]
    if missing:
        got = "、".join(sorted({t for _, t in hdrs if t}))
        raise BomFlattenError("表头没认全，缺少：%s；实际读到：%s" % ("、".join(missing), got))

    # 零件层次：位于「序号」与「物料编码」之间的一片窄列（表头整块合并，只有首列有字）
    lvl = None
    for c in range(m['seq'] + 1, m['code']):
        if _flat_norm(ws.cell(row=hr, column=c).value):
            lvl = c
            break
    m['level_first'] = lvl if lvl else (m['seq'] + 1)
    m['level_last'] = m['code'] - 1
    # 兜底：主料列缺失时按已知版式补（层次是按列位算的，不在兜底表里）
    for k in ('drawing', 'remark', 'price', 'amount', 'ref', 'seq'):
        if not m.get(k):
            m[k] = FLAT_FALLBACK[k]
    return m


def detect_flatten_groups(ws, hr, code_col):
    """用「物料编码列的纵向合并块」分组——这是唯一可靠的信号（序号列有重复跳号）。
    返回 (groups, blocks, singles)"""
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
               if r not in covered and not _flat_blank(ws.cell(row=r, column=code_col).value)]
    return sorted(blocks + [(r, r) for r in singles]), blocks, singles


def looks_like_indented_manual_bom(ws):
    """判定是否为需要先展开的 ERP 原始「缩进式」手工 BOM。

    三条同时满足才算，避免误伤已经展开过的表 / 普通手工表：
      ① 前 80 行内找得到「物料编码」表头
      ② 该表头行**没有**「子项类型」列（有 = 已经是一行一料，别重复展开）
      ③ 「物料编码」列上有跨行合并块，或该表头行存在「替代料物料编码」列

    返回 (bool, 原因文字)
    """
    try:
        hr = find_flatten_header_row(ws, max_scan=80)
    except BomFlattenError:
        return False, "无「物料编码」表头"

    hdrs = [_flat_norm(ws.cell(row=hr, column=c).value)
            for c in range(1, ws.max_column + 1)]
    if "子项类型" in hdrs:
        return False, "表头已有「子项类型」，已是一行一料"
    code_col = None
    for i, t in enumerate(hdrs, 1):
        if t == "物料编码":
            code_col = i
            break
    if code_col is None:
        return False, "未定位到「物料编码」列"

    n_block = 0
    for rng in ws.merged_cells.ranges:
        if rng.min_col <= code_col <= rng.max_col and rng.max_row > rng.min_row \
                and rng.min_row > hr:
            n_block += 1
    if n_block:
        return True, "「物料编码」列有 %d 个跨行合并块" % n_block
    if any(("替代" in t and "编码" in t) for t in hdrs):
        return True, "存在「替代料物料编码」列"
    return False, "既无跨行合并块也无替代列"


def _rewrite_sheet_flat(ws, rows):
    """把 ws **就地**改造成展开后的扁平表：取消全部合并、只留 21 列、写表头与数据。"""
    old_max_row = ws.max_row
    old_max_col = ws.max_column

    # 1) 全部取消合并（源表那 800 多处合并必须先清掉）
    # ★ v3.0.0 性能：一次性提取所有 merge range 的字符串列表，避免逐个 str(rng)
    _merge_strs = [str(rng) for rng in list(ws.merged_cells.ranges)]
    for _ms in _merge_strs:
        ws.unmerge_cells(_ms)

    # 2) 砍掉多余列：源 27 列 -> 21 列（丢掉的正是原替代列等中间列）
    if old_max_col > FLAT_NCOL:
        ws.delete_cols(FLAT_NCOL + 1, old_max_col - FLAT_NCOL)

    # 3) 清空内容 + 清底色：源表的合并填充不能残留，否则底部图例会骗人
    n_new = len(rows) + 1
    for r in range(1, max(old_max_row, n_new) + 1):
        for c in range(1, FLAT_NCOL + 1):
            cell = ws.cell(row=r, column=c)
            cell.value = None
            cell.fill = NO_FILL
            cell.font = FLAT_DATA_FONT

    # 4) 表头
    for c, text in enumerate(FLAT_OUT_HEADERS, 1):
        cell = ws.cell(row=1, column=c)
        cell.value = text
        cell.font = FLAT_HDR_FONT
        cell.alignment = FLAT_HDR_ALIGN
    ws.row_dimensions[1].height = 45.0

    # 5) 数据
    for i, vals in enumerate(rows):
        r = i + 2
        for c in range(1, FLAT_NCOL + 1):
            cell = ws.cell(row=r, column=c)
            cell.value = vals[c - 1]
            cell.font = FLAT_DATA_FONT
            if c in (1, 16, 17):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(vertical="center")

    # 6) 行数比源表少时删掉多余尾行
    if old_max_row > n_new:
        ws.delete_rows(n_new + 1, old_max_row - n_new)

    # 7) 冻结表头 + 自动筛选
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(FLAT_NCOL), n_new)

    # 8) 零合并自检：这条失败就说明展开没做干净，宁可不给结果
    n_merge = len(ws.merged_cells.ranges)
    if n_merge:
        raise BomFlattenError("展开后工作表里还剩 %d 处合并单元格" % n_merge)


def flatten_worksheet_inplace(ws, log=_log):
    """缩进式手工 BOM -> 一行一料（就地改造）。返回报告 dict。

    口径见本节顶部注释；与「手工BOM预处理 v1.0」的 flatten_bom 等价。
    """
    hr = find_flatten_header_row(ws)
    cm = build_flatten_col_map(ws, hr)
    groups, blocks, singles = detect_flatten_groups(ws, hr, cm['code'])
    if not groups:
        raise BomFlattenError("没有识别到任何物料分组")
    log("  · 展开：表头在第 %d 行，识别到 %d 个组（%d 个多行合并块 + %d 个单行组）"
        % (hr, len(groups), len(blocks), len(singles)))

    # ---- 安全带（与 v1.0 一致：只报出来，不静默改数据） ----
    #   「数量」单独判：用户在 Excel 里把标准料数量下填到每个替代行是很常见的预处理动作
    #   （为此他们甚至会把「数量」列的合并整列拆掉）。值与同组标准料相同时属**良性** ——
    #   展开时本来就要把标准料数量复制过去；只有**不同**才值得报（v1.0 里一视同仁地报，
    #   遇到这种源表会一次刷出 239 条提示，把真告警淹掉）。
    odd_blocks = []
    for a, b in blocks:
        std_qty_blk = ws.cell(row=a, column=cm['qty']).value
        for r in range(a + 1, b + 1):
            for key in ('code', 'name', 'spec', 'brand', 'mpn', 'ref'):
                v = ws.cell(row=r, column=cm[key]).value
                if not _flat_blank(v):
                    odd_blocks.append((r, key, v))
            qv = ws.cell(row=r, column=cm['qty']).value
            if not _flat_blank(qv) and not is_same_number(qv, std_qty_blk):
                odd_blocks.append((r, 'qty与标准料不同', qv))
    if odd_blocks:
        log("  · ⚠ 有 %d 处「合并块内非首行」出现标准料列内容（或数量与标准料不同），"
            "已按标准料只取首行/标准料数量处理：%s"
            % (len(odd_blocks), odd_blocks[:5]))

    covered_rows = set()
    for a, b in blocks:
        covered_rows.update(range(a, b + 1))
    orphan = [r for r in range(hr + 1, ws.max_row + 1)
              if r not in covered_rows
              and _flat_blank(ws.cell(row=r, column=cm['code']).value)
              and not _flat_blank(ws.cell(row=r, column=cm['alt_code']).value)]
    if orphan:
        log("  · ⚠ 有 %d 行「有替代料编码但无归属」（不在物料编码合并块内、本行又没有物料编码），"
            "这些替代料会被丢弃：行 %s（替代料 %s）。"
            "通常是源表的「物料编码」列合并被破坏了，建议回源表修复。"
            % (len(orphan), orphan[:10],
               [ws.cell(row=r, column=cm['alt_code']).value for r in orphan[:10]]))

    # ---- 组织输出行：标准行在前，它的替代紧随其后 ----
    rows = []
    for a, b in groups:
        level_vals = [ws.cell(row=a, column=c).value
                      for c in range(cm['level_first'], cm['level_last'] + 1)]
        std_qty = ws.cell(row=a, column=cm['qty']).value
        grp_drawing = ws.cell(row=a, column=cm['drawing']).value
        grp_remark = ws.cell(row=a, column=cm['remark']).value

        vals = [None] * FLAT_NCOL
        vals[0] = len(rows) + 1                       # 序号最后统一重排为 1..N
        for i, v in enumerate(level_vals):
            vals[1 + i] = v
        vals[9] = ws.cell(row=a, column=cm['code']).value
        vals[10] = ws.cell(row=a, column=cm['name']).value
        vals[11] = ws.cell(row=a, column=cm['spec']).value
        vals[12] = ws.cell(row=a, column=cm['brand']).value
        vals[13] = ws.cell(row=a, column=cm['mpn']).value
        vals[14] = ws.cell(row=a, column=cm['ref']).value
        vals[15] = std_qty
        vals[16] = FLAT_MARK_STD
        vals[17] = grp_drawing
        vals[18] = grp_remark
        rows.append(vals)

        # ⚠️ 合并块内**每一行**（含标准行自己）都是一条替代，替代数 = 块高，不是块高-1
        for r in range(a, b + 1):
            alt_code = ws.cell(row=r, column=cm['alt_code']).value
            if _flat_blank(alt_code):
                continue
            vals = [None] * FLAT_NCOL
            vals[0] = len(rows) + 1
            for i, v in enumerate(level_vals):
                vals[1 + i] = v
            vals[9] = alt_code
            vals[10] = ws.cell(row=r, column=cm['alt_name']).value
            vals[11] = ws.cell(row=r, column=cm['alt_spec']).value
            vals[12] = ws.cell(row=r, column=cm['alt_brand']).value
            vals[13] = ws.cell(row=r, column=cm['alt_mpn']).value
            vals[14] = None                                   # 位号留空
            vals[15] = std_qty                                # 数量跟随标准料
            vals[16] = FLAT_MARK_ALT
            vals[17] = grp_drawing
            vals[18] = grp_remark
            rows.append(vals)

    n_std = sum(1 for v in rows if v[16] == FLAT_MARK_STD)
    n_alt = len(rows) - n_std

    _rewrite_sheet_flat(ws, rows)
    return dict(header_row=hr, groups=len(groups), blocks=len(blocks), singles=len(singles),
                rows_std=n_std, rows_alt=n_alt, rows_total=len(rows), orphans=orphan)


def flatten_if_indented(ws, sheet_name):
    """缩进式手工 BOM -> 就地展开。返回 (是否已展开, 报告 or None)。

    任何一步不成立都**回退**到原来的匹配补价路径 —— 绝不能因为展开失败就不给结果。
    """
    try:
        ok, why = looks_like_indented_manual_bom(ws)
    except Exception as e:
        _log(f"  · [{sheet_name}] 缩进式判定异常，按原样处理：{e}")
        return False, None
    if not ok:
        return False, None

    _log(f"  · [{sheet_name}] 识别为「ERP 缩进式手工 BOM」（{why}）→ 先展开成一行一料")
    try:
        rep = flatten_worksheet_inplace(ws, log=_log)
    except Exception as e:
        _log(f"  · [{sheet_name}] ⚠ 展开失败，改按原样处理：{e}")
        return False, None

    _log(f"      展开完成：{rep['rows_std']} 个标准料 + {rep['rows_alt']} 条替代料 "
         f"= {rep['rows_total']} 行，零合并（原替代列已删除，「子项类型」列已插入）")
    return True, rep


# ================= 手工 BOM 清洗 =================
def clean_sheet_manual_bom(ws: openpyxl.worksheet.worksheet.Worksheet, multi_dbs: list | None,
                          manual_col_cfg: dict | None, keep_all_prices: bool = False, keep_lowest: bool = False) -> None:
    actual_header_row = find_actual_header_row(ws, max_scan_rows=5)
    header = [str(ws.cell(row=actual_header_row, column=c).value or "").strip()
              for c in range(1, ws.max_column + 1)]

    max_row = ws.max_row
    real_max_row = max_row
    for r in range(max_row, actual_header_row, -1):
        if any(ws.cell(row=r, column=c).value is not None for c in range(1, ws.max_column + 1)):
            real_max_row = r
            break
    max_row = real_max_row

    if max_row <= actual_header_row:
        return

    type_col_manual = None
    for idx, h in enumerate(header, start=1):
        if "子项类型" in h:
            type_col_manual = idx
            break

    if "标准用量" in header and "实际用量" in header:
        try:
            c_std = header.index("标准用量") + 1
            ws.delete_cols(c_std, 1)
            _log("  · 检测到标准用量和实际用量同时存在，删除标准用量列")
            header = [str(ws.cell(row=actual_header_row, column=c).value or "").strip()
                      for c in range(1, ws.max_column + 1)]
            type_col_manual = None
            for idx, h in enumerate(header, start=1):
                if "子项类型" in h:
                    type_col_manual = idx
                    break
        except Exception as e:
            _log(f"  · 删除标准用量列失败：{e}")

    code_col = None
    if manual_col_cfg and manual_col_cfg.get("code_let"):
        try:
            code_col = openpyxl.utils.column_index_from_string(manual_col_cfg["code_let"])
        except Exception:
            code_col = None
    if not code_col:
        code_col = find_code_column_by_rules(ws, header_row=actual_header_row)
    if not code_col:
        for idx, h in enumerate(header, start=1):
            if "替代" in h:
                continue
            if any(k in h for k in ["料号", "物料编码", "存货编码", "料品编码", "编码", "U9", "代码"]):
                code_col = idx
                break
    if not code_col:
        code_col = 1

    name_col = None
    for idx, h in enumerate(header, start=1):
        if any(k in h for k in ["料品名称", "子项名称", "物料名称", "品名", "物料描述", "料品描述"]):
            name_col = idx
            break

    usage_col = None
    for idx, h in enumerate(header, start=1):
        if any(k in h for k in ["实际用量", "标准用量", "用量", "数量", "用量/台", "基本用量", "单位用量"]):
            usage_col = idx
            break

    price_col = None
    if manual_col_cfg and manual_col_cfg.get("price_let"):
        try:
            price_col = openpyxl.utils.column_index_from_string(manual_col_cfg["price_let"])
        except Exception:
            price_col = None
    if not price_col:
        for idx, h in enumerate(header, start=1):
            if any(k in h for k in ["价税合计", "原币价税合计", "总金额", "总价", "合计金额", "金额"]):
                continue
            if any(k in h for k in ["含税单价", "原币含税单价", "单价", "单价值", "价格", "最终价"]):
                price_col = idx
                break

    amount_col = None
    if manual_col_cfg and manual_col_cfg.get("amount_let"):
        try:
            amount_col = openpyxl.utils.column_index_from_string(manual_col_cfg["amount_let"])
        except Exception:
            amount_col = None
    if not amount_col:
        for idx, h in enumerate(header, start=1):
            if any(k in h for k in ["价税合计", "原币价税合计", "金额", "总金额", "总价", "合计金额"]):
                amount_col = idx
                break

    need_recalc_code = False
    need_recalc_usage = False
    need_recalc_name = False
    need_recalc_type = False

    if price_col and amount_col:
        ws.cell(row=actual_header_row, column=price_col).value = "含税单价"
        ws.cell(row=actual_header_row, column=amount_col).value = "价税合计"
    elif price_col and not amount_col:
        ws.cell(row=actual_header_row, column=price_col).value = "含税单价"
        insert_at = price_col + 1
        ws.insert_cols(insert_at, 1)
        cell_a = ws.cell(row=actual_header_row, column=insert_at, value="价税合计")
        cell_a.font = Font(bold=True)
        cell_a.alignment = Alignment(horizontal="center", vertical="center")
        amount_col = insert_at
        need_recalc_code = (code_col >= insert_at)
        need_recalc_usage = (usage_col is not None and usage_col >= insert_at)
        need_recalc_name = (name_col is not None and name_col >= insert_at)
        need_recalc_type = (type_col_manual is not None and type_col_manual >= insert_at)
    elif amount_col and not price_col:
        ws.cell(row=actual_header_row, column=amount_col).value = "价税合计"
        insert_at = amount_col
        ws.insert_cols(insert_at, 1)
        cell_p = ws.cell(row=actual_header_row, column=insert_at, value="含税单价")
        cell_p.font = Font(bold=True)
        cell_p.alignment = Alignment(horizontal="center", vertical="center")
        price_col = insert_at
        amount_col = amount_col + 1
        need_recalc_code = (code_col >= insert_at)
        need_recalc_usage = (usage_col is not None and usage_col >= insert_at)
        need_recalc_name = (name_col is not None and name_col >= insert_at)
        need_recalc_type = (type_col_manual is not None and type_col_manual >= insert_at)
    else:
        max_c = ws.max_column
        max_c += 1
        price_col = max_c
        cell_p = ws.cell(row=actual_header_row, column=price_col, value="含税单价")
        cell_p.font = Font(bold=True)
        cell_p.alignment = Alignment(horizontal="center", vertical="center")
        max_c += 1
        amount_col = max_c
        cell_a = ws.cell(row=actual_header_row, column=amount_col, value="价税合计")
        cell_a.font = Font(bold=True)
        cell_a.alignment = Alignment(horizontal="center", vertical="center")

    if need_recalc_code:
        code_col += 1
    if need_recalc_usage:
        usage_col += 1
    if need_recalc_name:
        name_col += 1
    if need_recalc_type:
        type_col_manual += 1

    for col in (price_col, amount_col):
        c = ws.cell(row=actual_header_row, column=col)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center")

    price_let = get_column_letter(price_col)
    usage_let = get_column_letter(usage_col) if usage_col else None

    orange_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

    # ★ v3.0.0 性能：一次性把 code/name 列的值读入内存，避免循环中反复 ws.cell()
    _code_vals: dict = {}
    _name_vals: dict = {}
    for r in range(actual_header_row + 1, max_row + 1):
        _code_vals[r] = ws.cell(row=r, column=code_col).value
        if name_col:
            _name_vals[r] = ws.cell(row=r, column=name_col).value

    # ★ v1.1.5 移植：备份含税单价
    orig_price_values = {}
    if keep_all_prices:
        for r in range(actual_header_row + 1, max_row + 1):
            orig_price_values[r] = ws.cell(row=r, column=price_col).value

    # 逐行匹配价格
    for r in range(actual_header_row + 1, max_row + 1):
        raw_code_val = _code_vals.get(r)
        code_val = str(raw_code_val or "").strip()

        if not code_val:
            _clear_row(ws, r, price_col, amount_col, keep_all_prices)
            continue

        if is_invalid_part_code(code_val):
            _clear_row(ws, r, price_col, amount_col, keep_all_prices)
            continue

        name_val = _name_vals.get(r) if name_col else None
        if is_battery_cell(code_val, name_val):
            _clear_row(ws, r, price_col, amount_col, keep_all_prices)
            continue

        found_price = None
        if multi_dbs:
            for db in multi_dbs:
                price_map = db.get("map", {})
                if code_val in price_map:
                    found_price = price_map[code_val]
                    break

        existing_p = ws.cell(row=r, column=price_col).value
        existing_p_float = None
        if existing_p is not None and not (isinstance(existing_p, str) and existing_p.startswith("=")):
            try:
                existing_p_float = float(existing_p)
            except (ValueError, TypeError):
                existing_p_float = None

        if found_price is not None:
            ws.cell(row=r, column=price_col).value = found_price
            ws.cell(row=r, column=price_col).fill = NO_FILL
            ws.cell(row=r, column=amount_col).fill = NO_FILL
        elif existing_p_float is not None and existing_p_float > 0:
            pass
        else:
            if not keep_all_prices:
                ws.cell(row=r, column=price_col).fill = orange_fill
            ws.cell(row=r, column=amount_col).fill = orange_fill
            ws.cell(row=r, column=amount_col).value = None
            continue

    # 替代组保留
    if type_col_manual is not None:
        _log("  · 手工 BOM 含「子项类型」列，执行替代组保留（组内去重）")
        yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

        groups = []
        current_group = []
        for r in range(actual_header_row + 1, max_row + 1):
            item_type = str(ws.cell(row=r, column=type_col_manual).value or "").strip()
            if item_type == "标准":
                if current_group:
                    groups.append(current_group)
                current_group = [r]
            elif item_type == "替代":
                if current_group:
                    current_group.append(r)
                else:
                    current_group = [r]
            else:
                if current_group:
                    groups.append(current_group)
                    current_group = []
        if current_group:
            groups.append(current_group)

        group_has_value = []
        for group in groups:
            standard_rows = [r for r in group
                             if str(ws.cell(row=r, column=type_col_manual).value or "").strip() == "标准"]

            actual_retained_row = select_retained_row(group, ws, price_col, amount_col, keep_lowest)
            if actual_retained_row is None:
                # 无价时保留第一个标准行（若全替代则保留第一行）
                for r in group:
                    t_val = str(ws.cell(row=r, column=type_col_manual).value or "").strip()
                    if t_val == "标准":
                        actual_retained_row = r
                        break
                if actual_retained_row is None and group:
                    actual_retained_row = group[0]

            group_has_value.append(actual_retained_row is not None and has_value(
                ws.cell(row=actual_retained_row, column=price_col).value,
                ws.cell(row=actual_retained_row, column=amount_col).value))

            for r in group:
                if r != actual_retained_row:
                    _clear_row(ws, r, price_col, amount_col, keep_all_prices)

            if actual_retained_row is not None:
                retained_type = str(ws.cell(row=actual_retained_row, column=type_col_manual).value or "").strip()
                if retained_type != "标准":
                    # ★ v1.1.5 移植：替代料数量对齐同组标准料
                    if usage_col is not None and standard_rows:
                        std_qty = ws.cell(row=standard_rows[0], column=usage_col).value
                        if std_qty is not None and str(std_qty).strip() != "":
                            sub_qty = ws.cell(row=actual_retained_row, column=usage_col).value
                            if not is_same_number(sub_qty, std_qty):
                                ws.cell(row=actual_retained_row, column=usage_col).value = std_qty

                    if not keep_all_prices:
                        ws.cell(row=actual_retained_row, column=price_col).fill = yellow_fill
                    ws.cell(row=actual_retained_row, column=amount_col).fill = yellow_fill
                    for r in group:
                        t_val = str(ws.cell(row=r, column=type_col_manual).value or "").strip()
                        if t_val == "标准":
                            if not keep_all_prices:
                                ws.cell(row=r, column=price_col).fill = yellow_fill
                            ws.cell(row=r, column=amount_col).fill = yellow_fill

        # ★ v3.0.0：提取为共享 helper
        if keep_all_prices:
            _restore_keep_all_prices(ws, orig_price_values, groups,
                                      group_has_value, price_col,
                                      actual_header_row + 1, max_row)

    # 写公式（★ v3.0.0：提取为共享 helper，系统/手工 BOM 共用）
    formula_count, formula_mul_count = _write_amount_formulas(
        ws, actual_header_row + 1, max_row, code_col, price_col, amount_col, usage_col,
        price_let, usage_let, name_col=name_col)

    _log(f"  · 已重写 {formula_count} 行价税合计公式"
         f"（{formula_mul_count} 行为 数量×价格，"
         f"{formula_count - formula_mul_count} 行为仅价格）")

    sum_row = max_row + 1
    amount_col_letter = get_column_letter(amount_col)
    ws.cell(row=sum_row, column=code_col).value = "合计"
    ws.cell(row=sum_row,
            column=amount_col).value = \
        f"=SUM({amount_col_letter}{actual_header_row + 1}:{amount_col_letter}{max_row})"
    auto_fit_sheet(ws)


def process_excel_auto(file_path: str, output_path: str, selected_sheets: list | None = None,
                       multi_dbs: list | None = None, sheet_col_map: dict | None = None,
                       keep_all_prices: bool = False, keep_lowest: bool = False) -> None:
    wb = openpyxl.load_workbook(file_path)
    all_sheetnames = wb.sheetnames
    target_sheets = [s for s in selected_sheets if s in all_sheetnames] if selected_sheets else [all_sheetnames[0]]

    for s_name in target_sheets:
        ws = wb[s_name]
        r1_texts = [str(cell.value or "").strip() for cell in ws[1]]
        if "子项类型" in r1_texts:
            is_system_bom = False
        else:
            is_system_bom = False
            if ws.max_row >= SYSTEM_BOM_CHECK_ROW:
                r_check_texts = [str(cell.value or "").strip() for cell in ws[SYSTEM_BOM_CHECK_ROW]]
                if ("子项类型" in r_check_texts) and ("子项类型" not in r1_texts):
                    is_system_bom = True

        if is_system_bom:
            _log(f"  · [{s_name}] 识别为「系统 BOM」，走穿透清空")
            clean_sheet_system_bom(ws, multi_dbs, keep_all_prices, keep_lowest)
        else:
            col_cfg = (sheet_col_map or {}).get(s_name, {})
            # ★ v2.9.0：ERP 原始「缩进式」手工 BOM 先自动展开成「一行一料」
            #   （替代料从跨行合并块里拆出来 + 补上「子项类型」列），再走匹配补价。
            #   展开成功后列位已变，源表时期记下的列映射必须丢弃，改为按表头自动识别。
            flattened, _rep = flatten_if_indented(ws, s_name)
            if flattened:
                col_cfg = {}
                _log(f"  · [{s_name}] 展开后按「一行一料」走匹配补价")
            else:
                _log(f"  · [{s_name}] 识别为「手工/常规 BOM」，走匹配补价")
            clean_sheet_manual_bom(ws, multi_dbs, col_cfg, keep_all_prices, keep_lowest)

    wb.save(output_path)


# ================= UI =================
class ModernCostCleanerApp:
    def __init__(self, root):
        self.root = root

        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('pylontech.costcleaner.app.v300s')
        except Exception:
            pass

        self.root.title("派能科技 · BOM 成本核算工作台 (v3.0.0_s)")
        self.root.geometry(f"{WIN_W}x{WIN_H}")      # 只定尺寸；位置留到 reveal 时一次定好
        self.root.minsize(1100, 820)
        self.root.configure(bg="#F8FAFC")

        png_candidates = [
            os.path.join(RESOURCE_DIR, "calculator_hd.png"),
            os.path.join(BASE_DIR, "calculator_hd.png"),
            os.path.join(RESOURCE_DIR, "calculator_9292643.png"),
            os.path.join(BASE_DIR, "calculator_9292643.png")
        ]
        for p in png_candidates:
            if os.path.exists(p):
                try:
                    raw = Image.open(p).convert("RGBA")
                    self._icon_16 = ImageTk.PhotoImage(raw.resize((16, 16), Image.Resampling.LANCZOS))
                    self._icon_32 = ImageTk.PhotoImage(raw.resize((32, 32), Image.Resampling.LANCZOS))
                    self.root.iconphoto(True, self._icon_32, self._icon_16)
                    break
                except Exception:
                    pass

        # ★ v2.9.0：这里不再调 center_window()。定位统一放到 reveal_window()，
        #   在窗口显示之前一次做完，避免"先在角落冒出来、再跳到中间"。

        self.config = load_config()
        self.selected_files = []
        self.price_db_list = self.config.get("price_db_list", [])
        # ★ v2.9.0：延迟补 emoji 的 (控件, 完整文本) 队列，见 _emoji_label() 说明
        self._late_emoji = []

        self.sheet_checkbox_vars = {}
        self.current_file_path = None
        self.sheet_ui_widgets = {}
        self.bom_file_infos = {}
        self.sheet_infos = {}
        self.current_preview_sheet = None
        self.manual_preview_visible = False
        self.logo_img = None

        self._sync_pending = False
        self._sync_after_id = None
        self._last_set_width = -1
        self._last_scrollregion = None
        self._scroll_frozen = 0
        self._sb_visible = True
        self._preview_sig = None
        self._manual_preview_sig = None

        self._log_queue = queue.Queue()
        self._ui_queue = queue.Queue()
        self._pump_after_id = None
        self.LOG_MAX_LINES = 2000
        self.LOG_TRIM_TO = 1500

        self.setup_styles()
        self.create_layout()
        self._start_message_pump()
        self._setup_mousewheel_router()

        _LOG_CALLBACK['fn'] = self.log

        self.refresh_db_tree()
        self.setup_drag_and_drop()

        self.log("=" * 50)
        self.log("BOM 成本核算工作台 v2.9.0 启动")
        self.log(f"  手工 BOM：独立处理（不转交系统 BOM 逻辑）")
        self.log(f"  处理选项：{'保留所有含税单价' if self.var_keep_all_prices.get() else '默认价格清空'}"
                 f" / {'按最低价核算' if self.var_keep_lowest.get() else '标准优先'}")
        self.log(f"  工作目录：{BASE_DIR}")
        self.log(f"  参考库数量：{len(self.price_db_list)}")
        self.log(f"  拖放支持：{'tkinterdnd2 (已启用)' if HAS_TKDND else '未安装 (pip install tkinterdnd2)'}")
        self.log("=" * 50)

        # ★ v2.9.0：到此为止界面已 100% 建完（控件 / 参考库列表 / 启动日志全部就绪），
        #   现在才把窗口亮出来 —— 用户看到的第一帧就是完整界面，且已在屏幕正中。
        self.reveal_window()

    def center_window(self):
        """把窗口摆到「工作区」正中（扣掉任务栏），空间不够时夹紧到屏幕内。

        v2.9.0 两处关键改动：
          · **不再调用 update_idletasks()** —— 老写法就是它在 create_layout() 之前
            触发绘制，把还没建控件的空窗推上了屏幕。尺寸这里有常量，不需要测量。
          · 居中基准从「整屏」换成「工作区」：本机整屏 2560x1440、工作区 2560x1380，
            按整屏算 y=230、按工作区算是 200 —— 差了半个任务栏高，看着就是"偏下"。
        """
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        left, top, right, bottom = get_work_area(sw, sh)
        avail_w, avail_h = right - left, bottom - top

        x = left + (avail_w - WIN_W) // 2
        y = top + (avail_h - WIN_H) // 2
        # 夹紧：放得下就夹在工作区内；放不下（小屏）就把标题栏顶到上边，宁可下边溢出
        x = max(left, min(x, right - WIN_W)) if avail_w >= WIN_W else left
        y = max(top, min(y, bottom - WIN_H)) if avail_h >= WIN_H else top

        self.root.geometry(f"{WIN_W}x{WIN_H}+{x}+{y}")
        return x, y, avail_w, avail_h

    def _emoji_label(self, parent, text, **kw):
        """建一个带 emoji 的 Label，但先按**等宽占位**建，等窗口显示后再补真字符。

        为什么这么做（本机实测数据）：
          Tk 第一次给一个需要「字体回退」的字符（emoji）排版时，要去枚举系统字体
          找能画它的那一个 —— 第一个 emoji 要 **280~360ms**，之后同类字符只要 6~21ms；
          换字体（如指定 Segoe UI Emoji）也一样慢，说明是字体回退的一次性开销。
        主界面里第一个 emoji 就是底部图例的 📋。这 0.3s 若落在建界面阶段，
        就等于让用户开窗白等 0.3s（实测开窗从 1.43s → 1.1s）。
        所以：先用全角空格占位（宽度几乎不变），窗口露脸之后再补上真 emoji。
        代价仅是图例里 📋 晚 0.3s 出现，且位置基本不动。
        """
        text = str(text)
        plain, deferred = defer_emoji_text(text)
        lbl = tk.Label(parent, text=plain, **kw)
        if deferred:
            self._late_emoji.append((lbl, text))
        return lbl

    def _apply_late_emoji(self):
        """窗口显示后补上真 emoji（这一次调用会触发字体回退，约 0.3s）"""
        items, self._late_emoji = self._late_emoji, []
        for lbl, text in items:
            try:
                lbl.configure(text=text)
            except Exception:
                pass

    def reveal_window(self):
        """控件全部建好之后，一次性把窗口显示出来：定位 → 显示 → 首帧画完。

        顺序很要紧：先 center_window() 把位置定好，再 deiconify()，
        这样窗口第一次出现在屏幕上时就已经在正中间，不会出现"先角落、后跳中间"。
        先 _flush_logs() 是为了让启动横幅进入同一个首帧，避免日志区短暂空白。
        """
        self._flush_logs()
        x, y, aw, ah = self.center_window()
        self.root.deiconify()
        try:
            self.root.lift()
        except Exception:
            pass
        self.root.update_idletasks()
        # 首帧画完之后，再补上延迟的 emoji（详见 _emoji_label()）。
        # 放在 after 里是为了让「窗口出现」这一步不被这 ~0.3s 的字体回退拖住。
        if self._late_emoji:
            try:
                self.root.after(1, self._apply_late_emoji)
            except Exception:
                self._apply_late_emoji()
        return x, y

    def setup_styles(self):
        self.style = ttk.Style()
        self.style.theme_use("clam")
        self.style.configure("Custom.Horizontal.TProgressbar",
                             troughcolor="#E2E8F0", background="#0284C7", thickness=6)
        self.style.configure("Treeview", background="#FFFFFF", fieldbackground="#FFFFFF",
                             font=("微软雅黑", 8), rowheight=22)
        self.style.configure("Treeview.Heading", font=("微软雅黑", 8, "bold"), background="#F1F5F9")
        self.style.configure("Thin.Vertical.TScrollbar",
                             background="#C7D2DE", troughcolor="#EEF2F7",
                             bordercolor="#EEF2F7", arrowcolor="#64748B",
                             arrowsize=12, relief="flat")
        self.style.map("Thin.Vertical.TScrollbar", background=[("active", "#A9B7C6")])

    def log(self, msg):
        try:
            self._log_queue.put_nowait(str(msg))
        except Exception:
            pass

    def _post(self, fn, *args):
        try:
            self._ui_queue.put_nowait((fn, args))
        except Exception:
            pass

    def _start_message_pump(self):
        self._pump_tick()

    def _pump_tick(self):
        try:
            for _ in range(50):
                try:
                    fn, args = self._ui_queue.get_nowait()
                except queue.Empty:
                    break
                try:
                    fn(*args)
                except Exception:
                    self.log(traceback.format_exc())
            self._flush_logs()
        except Exception:
            pass
        finally:
            try:
                self._pump_after_id = self.root.after(60, self._pump_tick)
            except Exception:
                self._pump_after_id = None

    def _flush_logs(self):
        items = []
        try:
            for _ in range(600):
                try:
                    items.append(self._log_queue.get_nowait())
                except queue.Empty:
                    break
        except Exception:
            pass
        if not items:
            return
        w = getattr(self, 'log_text', None)
        if w is None:
            return
        try:
            at_bottom = True
            try:
                at_bottom = w.yview()[1] >= 0.999
            except Exception:
                at_bottom = True
            ts = time.strftime('[%H:%M:%S] ')
            w.insert('end', ''.join(ts + it + '\n' for it in items))
            try:
                total_lines = int(str(w.index('end-1c')).split('.')[0])
                if total_lines > self.LOG_MAX_LINES:
                    w.delete('1.0', f'{self.LOG_TRIM_TO}.0')
            except Exception:
                pass
            if at_bottom:
                w.see('end')
        except Exception:
            pass

    def _log_impl(self, msg):
        try:
            w = getattr(self, 'log_text', None)
            if w is None:
                return
            w.insert('end', time.strftime('[%H:%M:%S] ') + str(msg) + '\n')
            w.see('end')
        except Exception:
            pass

    def _clear_log(self):
        try:
            while True:
                try:
                    self._log_queue.get_nowait()
                except queue.Empty:
                    break
            self.log_text.delete('1.0', 'end')
        except Exception:
            pass
    # ================= 滚动同步 =================
    def _schedule_frame_sync(self, delay=16):
        if self._sync_after_id is not None:
            return
        try:
            self._sync_after_id = self.root.after(delay, self._do_frame_sync)
        except Exception:
            self._sync_after_id = None

    def _do_frame_sync(self):
        self._sync_after_id = None
        self._sync_pending = False
        self._update_scrollregion()

    def _do_sync(self):
        self._do_frame_sync()

    def _content_height(self):
        try:
            f = self.main_frame
            return max(int(f.winfo_height()), int(f.winfo_reqheight()), 1)
        except Exception:
            return 1

    def _update_scrollregion(self, force=False):
        if self._scroll_frozen and not force:
            return
        try:
            ch = self._content_height()
            cw = max(int(self.main_canvas.winfo_width()), 1)
            vh = max(int(self.main_canvas.winfo_height()), 1)
            try:
                if ch <= vh:
                    need_sb = False
                elif ch > vh + 24:
                    need_sb = True
                else:
                    need_sb = self._sb_visible
                if need_sb != self._sb_visible:
                    self._sb_visible = need_sb
                    if need_sb:
                        self.main_vsb.pack(side="right", fill="y", before=self.main_canvas)
                    else:
                        self.main_vsb.pack_forget()
            except Exception:
                pass
            region = (0, 0, cw, ch)
            if region != self._last_scrollregion:
                self._last_scrollregion = region
                self.main_canvas.configure(scrollregion=region)
                try:
                    span = ch - vh
                    if span <= 0:
                        self.main_canvas.yview_moveto(0)
                    elif self.main_canvas.canvasy(0) > span:
                        self.main_canvas.yview_moveto(span / float(ch))
                except Exception:
                    pass
        except Exception:
            pass

    @contextmanager
    def _suspend_scroll_sync(self):
        self._scroll_frozen += 1
        try:
            yield
        finally:
            try:
                self._scroll_frozen = max(0, self._scroll_frozen - 1)
                if self._scroll_frozen == 0:
                    self._schedule_frame_sync(1)
            except Exception:
                pass

    def _on_canvas_configure(self, event):
        try:
            cw = max(int(event.width), 1)
            if cw != self._last_set_width:
                self._last_set_width = cw
                self.main_canvas.itemconfig(self._main_win, width=cw)
            self._schedule_frame_sync(1)
        except Exception:
            pass

    def _on_frame_configure(self, event=None):
        self._schedule_frame_sync(16)

    def _begin_scroll_drag(self, event=None):
        self._scroll_frozen += 1
        if self._sync_after_id is not None:
            try:
                self.root.after_cancel(self._sync_after_id)
            except Exception:
                pass
            self._sync_after_id = None
        try:
            self.root.after(4000, self._drag_watchdog)
        except Exception:
            pass

    def _drag_watchdog(self):
        if self._scroll_frozen > 0:
            self._scroll_frozen = 0
            self._schedule_frame_sync(1)

    def _end_scroll_drag(self, event=None):
        try:
            self._scroll_frozen = max(0, self._scroll_frozen - 1)
        except Exception:
            self._scroll_frozen = 0
        if self._scroll_frozen == 0:
            self._schedule_frame_sync(20)

    def _setup_mousewheel_router(self):
        try:
            for cls in ("Treeview", "TtkTreeview", "Text", "TkText", "Listbox", "TkListbox"):
                try:
                    self.root.unbind_class(cls, "<MouseWheel>")
                except Exception:
                    pass
            self.root.bind_all("<MouseWheel>", self._on_global_wheel, add="+")
        except Exception:
            pass

    def _on_global_wheel(self, event):
        try:
            w = None
            try:
                w = self.root.winfo_containing(event.x_root, event.y_root)
            except Exception:
                w = None
            if w is None:
                w = getattr(event, "widget", None)
            delta = int(getattr(event, "delta", 0) or 0)
            step = -1 if delta > 0 else 1
            node = w
            guard = 0
            while node is not None and guard < 24:
                guard += 1
                if node is self.main_canvas:
                    break
                try:
                    cls = node.winfo_class()
                except Exception:
                    cls = ""
                if cls in ("Treeview", "Text", "Listbox"):
                    try:
                        node.yview_scroll(step * 3, "units")
                    except Exception:
                        pass
                    return "break"
                try:
                    node = node.master
                except Exception:
                    node = None
            self._scroll_main_by_pixels(-int(delta * 0.5))
            return "break"
        except Exception:
            return None

    def _scroll_main_by_pixels(self, dy):
        try:
            canvas = self.main_canvas
            ch = self._content_height()
            vh = max(int(canvas.winfo_height()), 1)
            span = ch - vh
            if span <= 0:
                canvas.yview_moveto(0)
                return
            cur = canvas.canvasy(0)
            new = max(0, min(cur + dy, span))
            canvas.yview_moveto(new / float(ch))
        except Exception:
            pass
    # ================= 拖放挂载 =================
    def setup_drag_and_drop(self):
        if not HAS_TKDND:
            self.log("[拖放] 未安装 tkinterdnd2，拖放功能已禁用（可用浏览按钮）")
            return
        try:
            for w in (self.card_bom, self.entry_input):
                w.drop_target_register(DND_FILES)
                w.dnd_bind('<<Drop>>', self._on_drop_bom_tkdnd)
            for w in (self.card_db, self.tree_dbs):
                w.drop_target_register(DND_FILES)
                w.dnd_bind('<<Drop>>', self._on_drop_price_db_tkdnd)
            self.log("[拖放] 已启用 tkinterdnd2（主线程回调）")
        except Exception as e:
            self.log(f"[拖放] 挂载失败：{e}")
            self.log(traceback.format_exc())



    def create_layout(self):
        font_title = ("微软雅黑", 10, "bold")
        font_text = ("微软雅黑", 9)
        font_btn = ("微软雅黑", 9)

        top_bar = tk.Frame(self.root, bg="#FFFFFF", height=54,
                           highlightbackground="#E2E8F0", highlightthickness=1)
        top_bar.pack(fill="x", side="top")
        top_bar.pack_propagate(False)
        logo_loaded = False
        for p in [os.path.join(RESOURCE_DIR, "派能科技LOGO英文彩横.png"),
                  os.path.join(BASE_DIR, "派能科技LOGO英文彩横.png"),
                  os.path.join(RESOURCE_DIR, "pylontech_logo.png"),
                  os.path.join(BASE_DIR, "pylontech_logo.png")]:
            if os.path.exists(p):
                try:
                    raw_logo = Image.open(p).convert("RGBA")
                    target_h = 32
                    target_w = int(raw_logo.width * (target_h / raw_logo.height))
                    smooth = raw_logo.resize((target_w, target_h), Image.Resampling.LANCZOS)
                    self.logo_img = ImageTk.PhotoImage(smooth)
                    tk.Label(top_bar, image=self.logo_img, bg="#FFFFFF").pack(
                        side="left", padx=(16, 12), pady=11)
                    logo_loaded = True
                    break
                except Exception:
                    pass
        if not logo_loaded:
            tk.Label(top_bar, text="PYLONTECH", font=("Arial", 14, "bold"),
                     bg="#FFFFFF", fg="#0F172A").pack(side="left", padx=(16, 10))
        tk.Label(top_bar, text="|  BOM 智能成本核算工作台", font=("微软雅黑", 11, "bold"),
                 bg="#FFFFFF", fg="#1E293B").pack(side="left")
        tk.Label(top_bar, text="● 企业版 v2.9.0", font=("微软雅黑", 8, "bold"),
                 bg="#EFF6FF", fg="#0284C7", padx=10, pady=3).pack(side="right", padx=16)

        bottom_dock = tk.Frame(self.root, bg="#FFFFFF", height=86,
                               highlightbackground="#E2E8F0", highlightthickness=1)
        bottom_dock.pack(side="bottom", fill="x")
        bottom_dock.pack_propagate(False)
        b_content = tk.Frame(bottom_dock, bg="#FFFFFF")
        b_content.pack(fill="both", expand=True, padx=20, pady=(6, 8))
        left_status = tk.Frame(b_content, bg="#FFFFFF")
        left_status.pack(side="left", fill="both", expand=True, padx=(0, 20))

        legend_row = tk.Frame(left_status, bg="#FFFFFF")
        legend_row.pack(fill="x", pady=(0, 3))
        # ★ 这里是全程序**第一个**带 emoji 的控件。用 _emoji_label() 建，
        #   把「第一次 emoji 排版」的那 ~0.3s 挪到窗口显示之后（详见该方法注释）。
        self.label_legend = self._emoji_label(legend_row, "📋 标记图例:",
                                              font=("微软雅黑", 8, "bold"),
                                              bg="#FFFFFF", fg="#475569")
        self.label_legend.pack(side="left", padx=(0, 4))
        for color, txt in [("#FFFF00", "已取用替代料/关联标准料"),
                           ("#FFA500", "全库未匹配价格(待核准)"),
                           ("#FFFFFF", "已补价/原价保留(不标绿)")]:
            tk.Label(legend_row, text="  ", bg=color, relief="solid", bd=1).pack(side="left", padx=(2, 2))
            tk.Label(legend_row, text=txt, font=("微软雅黑", 8),
                     bg="#FFFFFF", fg="#475569").pack(side="left", padx=(0, 10))

        s_labels = tk.Frame(left_status, bg="#FFFFFF")
        s_labels.pack(fill="x", pady=(2, 2))
        self.label_status = tk.Label(s_labels, text="准备就绪 (支持将文件直接拖入卡片区域)",
                                     font=font_text, bg="#FFFFFF", fg="#64748B")
        self.label_status.pack(side="left")
        self.label_percent = tk.Label(s_labels, text="0%", font=font_text, bg="#FFFFFF", fg="#0284C7")
        self.label_percent.pack(side="right")

        self.progress = ttk.Progressbar(left_status, orient="horizontal", mode="determinate",
                                        style="Custom.Horizontal.TProgressbar")
        self.progress.pack(fill="x")

        self.btn_run = tk.Button(b_content, text="▶  开始成本核算", command=self.run_process,
                                 bg="#0284C7", fg="#FFFFFF",
                                 activebackground="#0369A1", activeforeground="#FFFFFF",
                                 font=("微软雅黑", 10, "bold"), relief="flat",
                                 cursor="hand2", padx=26)
        self.btn_run.pack(side="right", fill="y", ipady=2, pady=4)

        main_outer = tk.Frame(self.root, bg="#F8FAFC")
        main_outer.pack(fill="both", expand=True)

        self.main_canvas = tk.Canvas(main_outer, bg="#F8FAFC", highlightthickness=0, bd=0)
        self.main_vsb = ttk.Scrollbar(main_outer, orient="vertical",
                                      command=self.main_canvas.yview,
                                      style="Thin.Vertical.TScrollbar")
        self.main_canvas.configure(yscrollcommand=self.main_vsb.set)
        self.main_vsb.pack(side="right", fill="y")
        self.main_canvas.pack(side="left", fill="both", expand=True)

        self.main_frame = tk.Frame(self.main_canvas, bg="#F8FAFC")
        self._main_win = self.main_canvas.create_window((0, 0), window=self.main_frame, anchor="nw")

        self.main_canvas.bind("<Configure>", self._on_canvas_configure)
        self.main_frame.bind("<Configure>", self._on_frame_configure)

        self.main_vsb.bind("<ButtonPress-1>", self._begin_scroll_drag, add="+")
        self.main_vsb.bind("<ButtonRelease-1>", self._end_scroll_drag, add="+")
        self.main_vsb.bind("<ButtonPress-3>", self._begin_scroll_drag, add="+")
        self.main_vsb.bind("<ButtonRelease-3>", self._end_scroll_drag, add="+")

        main_content = tk.Frame(self.main_frame, bg="#F8FAFC")
        main_content.pack(fill="both", expand=True, padx=16, pady=8)

        # ============ 卡片 1 ============
        self.card_bom = tk.Frame(main_content, bg="#FFFFFF",
                                 highlightbackground="#E2E8F0", highlightthickness=1)
        self.card_bom.pack(fill="x", pady=(0, 6))

        c1_head = tk.Frame(self.card_bom, bg="#FFFFFF")
        c1_head.pack(fill="x", padx=12, pady=(6, 2))
        tk.Label(c1_head, text="1. 待核算 BOM 任务中心 (支持将文件拖入此区域)",
                 font=font_title, bg="#FFFFFF", fg="#0F172A").pack(side="left")
        tk.Label(c1_head, text="缩进式手工 BOM 自动展开 · 电池模组标准子物料全保留 · 非数字子级穿透清空",
                 font=("微软雅黑", 8), bg="#FFFFFF", fg="#94A3B8").pack(side="right")

        r1 = tk.Frame(self.card_bom, bg="#FFFFFF")
        r1.pack(fill="x", padx=12, pady=(0, 4))
        self.var_input_text = tk.StringVar(value="尚未选择文件 (点击浏览或直接拖放 Excel/文件夹至此)")
        self.entry_input = tk.Entry(r1, textvariable=self.var_input_text, state="readonly",
                                    font=font_text, bg="#F8FAFC", fg="#64748B", relief="flat",
                                    highlightbackground="#E2E8F0", highlightthickness=1)
        self.entry_input.pack(side="left", fill="x", expand=True, ipady=4, padx=(0, 8))

        tk.Button(r1, text="🗑️ 清空", font=font_btn, bg="#FEF2F2", fg="#B91C1C",
                  activebackground="#FEE2E2", activeforeground="#991B1B",
                  relief="flat", highlightbackground="#FCA5A5",
                  highlightthickness=1, cursor="hand2", padx=10,
                  command=self.clear_all_files).pack(side="right", padx=(0, 6))

        tk.Button(r1, text="📁 浏览文件...", font=font_btn, bg="#F1F5F9", relief="flat",
                  highlightbackground="#CBD5E1", highlightthickness=1, cursor="hand2",
                  padx=10, command=self.choose_files).pack(side="right", padx=(0, 6))

        self.sheet_frame = tk.Frame(self.card_bom, bg="#F8FAFC",
                                    highlightbackground="#E2E8F0", highlightthickness=1)
        self.sheet_frame.pack(fill="x", padx=12, pady=(1, 3))

        file_row = tk.Frame(self.sheet_frame, bg="#F8FAFC")
        file_row.pack(fill="x", padx=6, pady=(4, 1))
        tk.Label(file_row, text="当前文件:", font=("微软雅黑", 8, "bold"),
                 bg="#F8FAFC", fg="#334155").pack(side="left")
        self.file_combo = ttk.Combobox(file_row, font=("微软雅黑", 8),
                                       state="readonly", width=42)
        self.file_combo.pack(side="left", padx=(4, 10))
        self.file_combo.bind("<<ComboboxSelected>>", self._on_file_changed)
        tk.Button(file_row, text="全选", font=("微软雅黑", 8), bg="#FFFFFF", relief="flat",
                  padx=6, cursor="hand2", command=self.select_all_sheets).pack(side="left", padx=2)
        tk.Button(file_row, text="清空", font=("微软雅黑", 8), bg="#FFFFFF", relief="flat",
                  padx=6, cursor="hand2", command=self.clear_all_sheets).pack(side="left", padx=2)
        tk.Label(file_row, text="*切换文件可分别勾选各文件的 Sheet",
                 font=("微软雅黑", 8), bg="#F8FAFC", fg="#94A3B8").pack(side="left", padx=8)

        sh_top = tk.Frame(self.sheet_frame, bg="#F8FAFC")
        sh_top.pack(fill="x", padx=6, pady=(2, 1))
        tk.Label(sh_top, text="核算工作表 (点击名称预览 / 勾选决定核算):",
                 font=("微软雅黑", 8, "bold"), bg="#F8FAFC", fg="#334155").pack(side="left")

        self.sheet_checks_box = tk.Frame(self.sheet_frame, bg="#F8FAFC")
        self.sheet_checks_box.pack(fill="x", padx=6, pady=(1, 4))
        self.render_sheet_checkboxes(None, ["(选择 Excel 后在此处勾选 Sheet)"])

        m_bar = tk.Frame(self.card_bom, bg="#FFFFFF")
        m_bar.pack(fill="x", padx=12, pady=(1, 4))
        tk.Label(m_bar, text="当前 Sheet 映射 (只读，修改请用下方下拉框):",
                 font=("微软雅黑", 8, "bold"), bg="#FFFFFF", fg="#475569").pack(side="left", padx=(0, 4))
        tk.Label(m_bar, text="料号列:", font=("微软雅黑", 8), bg="#FFFFFF", fg="#64748B").pack(side="left")
        self.var_m_code = tk.StringVar(value="")
        tk.Entry(m_bar, textvariable=self.var_m_code, width=4, font=font_text, justify="center",
                 bg="#F1F5F9", state="readonly", readonlybackground="#F1F5F9",
                 highlightbackground="#E2E8F0", highlightthickness=1, relief="flat").pack(side="left", padx=(2, 6))
        tk.Label(m_bar, text="单价列:", font=("微软雅黑", 8), bg="#FFFFFF", fg="#64748B").pack(side="left")
        self.var_m_price = tk.StringVar(value="")
        tk.Entry(m_bar, textvariable=self.var_m_price, width=4, font=font_text, justify="center",
                 bg="#F1F5F9", state="readonly", readonlybackground="#F1F5F9",
                 highlightbackground="#E2E8F0", highlightthickness=1, relief="flat").pack(side="left", padx=(2, 6))
        tk.Label(m_bar, text="金额列:", font=("微软雅黑", 8), bg="#FFFFFF", fg="#64748B").pack(side="left")
        self.var_m_amount = tk.StringVar(value="")
        tk.Entry(m_bar, textvariable=self.var_m_amount, width=4, font=font_text, justify="center",
                 bg="#F1F5F9", state="readonly", readonlybackground="#F1F5F9",
                 highlightbackground="#E2E8F0", highlightthickness=1, relief="flat").pack(side="left", padx=(2, 6))

        self.manual_preview_card = tk.Frame(self.card_bom, bg="#F8FAFC",
                                            highlightbackground="#E2E8F0", highlightthickness=1)
        mp_head = tk.Frame(self.manual_preview_card, bg="#F8FAFC")
        mp_head.pack(fill="x", padx=8, pady=(4, 2))
        self.mp_title = tk.Label(mp_head, text="▼ 手工 BOM 识别预览",
                                 font=("微软雅黑", 8, "bold"), bg="#F8FAFC", fg="#334155")
        self.mp_title.pack(side="left")
        tk.Label(mp_head, text="修改下拉即可保存当前 Sheet 的列映射",
                 font=("微软雅黑", 8), bg="#F8FAFC", fg="#94A3B8").pack(side="left", padx=6)

        mp_row = tk.Frame(self.manual_preview_card, bg="#F8FAFC")
        mp_row.pack(fill="x", padx=8, pady=(0, 2))
        tk.Label(mp_row, text="料号列:", font=("微软雅黑", 8), bg="#F8FAFC", fg="#64748B").pack(side="left")
        self.manual_combo_code = ttk.Combobox(mp_row, font=("微软雅黑", 8), state="readonly", width=22)
        self.manual_combo_code.pack(side="left", padx=(2, 10))
        self.manual_combo_code.bind("<<ComboboxSelected>>", self._on_manual_col_changed)
        tk.Label(mp_row, text="单价列:", font=("微软雅黑", 8), bg="#F8FAFC", fg="#64748B").pack(side="left")
        self.manual_combo_price = ttk.Combobox(mp_row, font=("微软雅黑", 8), state="readonly", width=22)
        self.manual_combo_price.pack(side="left", padx=(2, 10))
        self.manual_combo_price.bind("<<ComboboxSelected>>", self._on_manual_col_changed)
        tk.Label(mp_row, text="金额列:", font=("微软雅黑", 8), bg="#F8FAFC", fg="#64748B").pack(side="left")
        self.manual_combo_amount = ttk.Combobox(mp_row, font=("微软雅黑", 8), state="readonly", width=22)
        self.manual_combo_amount.pack(side="left", padx=(2, 6))
        self.manual_combo_amount.bind("<<ComboboxSelected>>", self._on_manual_col_changed)

        mp_grid = tk.Frame(self.manual_preview_card, bg="#FFFFFF")
        mp_grid.pack(fill="both", expand=True, padx=8, pady=(0, 6))
        mp_sy = ttk.Scrollbar(mp_grid, orient="vertical")
        mp_sx = ttk.Scrollbar(mp_grid, orient="horizontal")
        self.manual_preview_tree = ttk.Treeview(mp_grid, show="headings",
                                                yscrollcommand=mp_sy.set,
                                                xscrollcommand=mp_sx.set, height=4)
        mp_sy.config(command=self.manual_preview_tree.yview)
        mp_sx.config(command=self.manual_preview_tree.xview)
        mp_sy.pack(side="right", fill="y")
        mp_sx.pack(side="bottom", fill="x")
        self.manual_preview_tree.pack(side="left", fill="both", expand=True)

        # ============ 卡片 2：输出+汇率+★处理选项 ============
        card_cfg = tk.Frame(main_content, bg="#FFFFFF",
                            highlightbackground="#E2E8F0", highlightthickness=1)
        card_cfg.pack(fill="x", pady=(0, 6))
        c2_head = tk.Frame(card_cfg, bg="#FFFFFF")
        c2_head.pack(fill="x", padx=12, pady=(6, 2))
        tk.Label(c2_head, text="2. 输出保存位置与汇率看板",
                 font=font_title, bg="#FFFFFF", fg="#0F172A").pack(side="left")

        rate_inline = tk.Frame(c2_head, bg="#F0FDF4",
                               highlightbackground="#BBF7D0", highlightthickness=1)
        rate_inline.pack(side="right")
        tk.Label(rate_inline, text="💱 美元汇率(USD/CNY):", font=("微软雅黑", 8, "bold"),
                 bg="#F0FDF4", fg="#166534").pack(side="left", padx=(6, 2), pady=2)
        self.var_usd_rate = tk.StringVar(value=self.config.get("usd_exchange_rate", "7.20"))
        tk.Entry(rate_inline, textvariable=self.var_usd_rate, width=5,
                 font=("微软雅黑", 8, "bold"), justify="center", bg="#FFFFFF",
                 relief="flat", highlightbackground="#86EFAC",
                 highlightthickness=1).pack(side="left", padx=2)
        tk.Label(rate_inline, text="元", font=("微软雅黑", 8),
                 bg="#F0FDF4", fg="#166534").pack(side="left", padx=(0, 6))

        r2 = tk.Frame(card_cfg, bg="#FFFFFF")
        r2.pack(fill="x", padx=12, pady=(2, 4))
        self.var_output_dir = tk.StringVar(value=self.config.get("last_output_dir", ""))
        tk.Entry(r2, textvariable=self.var_output_dir, font=font_text,
                 bg="#F8FAFC", fg="#1E293B", relief="flat",
                 highlightbackground="#E2E8F0", highlightthickness=1).pack(
            side="left", fill="x", expand=True, ipady=3, padx=(0, 6))
        tk.Button(r2, text="📂 打开输出目录", font=font_btn, bg="#F8FAFC", relief="flat",
                  highlightbackground="#CBD5E1", highlightthickness=1, cursor="hand2",
                  padx=8, command=self.open_output_dir).pack(side="right", padx=(4, 0))
        tk.Button(r2, text="更改文件夹...", font=font_btn, bg="#F1F5F9", relief="flat",
                  highlightbackground="#CBD5E1", highlightthickness=1, cursor="hand2",
                  padx=8, command=self.choose_output_dir).pack(side="right")

        # ★ v1.1.5 移植：处理选项
        opt_row = tk.Frame(card_cfg, bg="#FFFFFF")
        opt_row.pack(fill="x", padx=12, pady=(2, 8))
        tk.Label(opt_row, text="处理选项:", font=("微软雅黑", 8, "bold"),
                 bg="#FFFFFF", fg="#334155").pack(side="left", padx=(0, 8))

        self.var_keep_all_prices = tk.BooleanVar(value=bool(self.config.get("keep_all_prices", False)))
        tk.Checkbutton(opt_row, text="保留所有含税单价", variable=self.var_keep_all_prices,
                       font=font_text, bg="#FFFFFF", fg="#0F172A",
                       activebackground="#FFFFFF", activeforeground="#0F172A",
                       selectcolor="#FFFFFF", anchor="w", cursor="hand2",
                       command=self.on_toggle_options).pack(side="left", padx=(0, 20))

        self.var_keep_lowest = tk.BooleanVar(value=bool(self.config.get("keep_lowest_price", False)))
        tk.Checkbutton(opt_row, text="按最低价核算", variable=self.var_keep_lowest,
                       font=font_text, bg="#FFFFFF", fg="#0F172A",
                       activebackground="#FFFFFF", activeforeground="#0F172A",
                       selectcolor="#FFFFFF", anchor="w", cursor="hand2",
                       command=self.on_toggle_options).pack(side="left")

        self.label_option_hint = tk.Label(card_cfg, text="", font=("微软雅黑", 8),
                                          bg="#FFFFFF", fg="#64748B", justify="left",
                                          anchor="w", wraplength=1100)
        self.label_option_hint.pack(fill="x", padx=12, pady=(0, 8))
        self.refresh_option_hint()

        # ============ 卡片 3：价格库 ============
        self.card_db = tk.Frame(main_content, bg="#FFFFFF",
                                highlightbackground="#E2E8F0", highlightthickness=1)
        self.card_db.pack(fill="both", expand=True)
        c3_head = tk.Frame(self.card_db, bg="#FFFFFF")
        c3_head.pack(fill="x", padx=12, pady=(6, 4))

        tk.Label(c3_head, text="3. 订单价格参考库矩阵",
                 font=font_title, bg="#FFFFFF", fg="#0F172A").pack(side="left")
        tk.Label(c3_head, text="(支持直接拖放参考库至此 · 按从上到下优先级穿透匹配)",
                 font=("微软雅黑", 8), bg="#FFFFFF", fg="#94A3B8").pack(side="left", padx=8)

        btn_toolbar = tk.Frame(c3_head, bg="#FFFFFF")
        btn_toolbar.pack(side="right")
        btn_kw = {"font": ("微软雅黑", 8), "bg": "#F8FAFC", "relief": "flat",
                  "highlightbackground": "#CBD5E1", "highlightthickness": 1,
                  "cursor": "hand2", "padx": 8}
        tk.Button(btn_toolbar, text="+ 添加参考库", command=self.add_price_db, **btn_kw).pack(side="left", padx=2)
        tk.Button(btn_toolbar, text="🗑️ 删除", command=self.delete_price_db, **btn_kw).pack(side="left", padx=2)
        tk.Button(btn_toolbar, text="▲ 优先", command=self.move_up_db, **btn_kw).pack(side="left", padx=2)
        tk.Button(btn_toolbar, text="▼ 下移", command=self.move_down_db, **btn_kw).pack(side="left", padx=2)

        body3 = tk.Frame(self.card_db, bg="#FFFFFF")
        body3.pack(fill="x", padx=12, pady=(0, 4))
        self.tree_dbs = ttk.Treeview(body3, columns=("name", "code_col", "price_col", "path"),
                                     show="headings", height=3, selectmode="browse")
        self.tree_dbs.heading("name", text="参考库文件名")
        self.tree_dbs.heading("code_col", text="识别料号列")
        self.tree_dbs.heading("price_col", text="识别价格列")
        self.tree_dbs.heading("path", text="文件所在本地路径")
        self.tree_dbs.column("name", width=280)
        self.tree_dbs.column("code_col", width=100, anchor="center")
        self.tree_dbs.column("price_col", width=100, anchor="center")
        self.tree_dbs.column("path", width=520)
        self.tree_dbs.pack(fill="x")
        self.tree_dbs.bind("<<TreeviewSelect>>", self.on_db_selected)

        bar3 = tk.Frame(self.card_db, bg="#F8FAFC",
                        highlightbackground="#E2E8F0", highlightthickness=1)
        bar3.pack(fill="x", padx=12, pady=(2, 4))
        tk.Label(bar3, text="选中库映射微调:", font=("微软雅黑", 8, "bold"),
                 bg="#F8FAFC", fg="#334155").pack(side="left", padx=(10, 4), pady=3)
        tk.Label(bar3, text="料号列:", font=("微软雅黑", 8),
                 bg="#F8FAFC", fg="#64748B").pack(side="left")
        self.combo_code = ttk.Combobox(bar3, font=("微软雅黑", 8), state="readonly", width=20)
        self.combo_code.pack(side="left", padx=(2, 10))
        self.combo_code.bind("<<ComboboxSelected>>", self.on_col_dropdown_changed)
        tk.Label(bar3, text="价格列:", font=("微软雅黑", 8),
                 bg="#F8FAFC", fg="#64748B").pack(side="left")
        self.combo_price = ttk.Combobox(bar3, font=("微软雅黑", 8), state="readonly", width=20)
        self.combo_price.pack(side="left", padx=(2, 6))
        self.combo_price.bind("<<ComboboxSelected>>", self.on_col_dropdown_changed)

        prev_box = tk.Frame(self.card_db, bg="#FFFFFF")
        prev_box.pack(fill="both", expand=True, padx=12, pady=(1, 6))
        tk.Label(prev_box, text="▼ 表格样本数据透视 (对照校验列标与数据):",
                 font=("微软雅黑", 8, "bold"), bg="#FFFFFF", fg="#94A3B8").pack(anchor="w", pady=(0, 2))
        grid_frame = tk.Frame(prev_box)
        grid_frame.pack(fill="both", expand=True)
        scroll_y = ttk.Scrollbar(grid_frame, orient="vertical")
        scroll_x = ttk.Scrollbar(grid_frame, orient="horizontal")
        self.tree_preview = ttk.Treeview(grid_frame, show="headings",
                                         yscrollcommand=scroll_y.set,
                                         xscrollcommand=scroll_x.set, height=4)
        scroll_y.config(command=self.tree_preview.yview)
        scroll_x.config(command=self.tree_preview.xview)
        scroll_y.pack(side="right", fill="y")
        scroll_x.pack(side="bottom", fill="x")
        self.tree_preview.pack(side="left", fill="both", expand=True)

        # ============ 卡片 4：日志 ============
        card_log = tk.Frame(main_content, bg="#FFFFFF",
                            highlightbackground="#E2E8F0", highlightthickness=1)
        card_log.pack(fill="x", pady=(6, 0))
        log_head = tk.Frame(card_log, bg="#FFFFFF")
        log_head.pack(fill="x", padx=12, pady=(6, 2))
        tk.Label(log_head, text="4. 运行日志", font=font_title, bg="#FFFFFF", fg="#0F172A").pack(side="left")
        tk.Label(log_head, text="实时显示操作 / 处理进度 / 错误",
                 font=("微软雅黑", 8), bg="#FFFFFF", fg="#94A3B8").pack(side="left", padx=8)
        tk.Button(log_head, text="清空", font=("微软雅黑", 8), bg="#F1F5F9", relief="flat",
                  highlightbackground="#CBD5E1", highlightthickness=1, cursor="hand2",
                  padx=8, command=self._clear_log).pack(side="right")

        log_frame = tk.Frame(card_log, bg="#FFFFFF")
        log_frame.pack(fill="x", padx=12, pady=(0, 8))
        self.log_text = scrolledtext.ScrolledText(
            log_frame, height=5, font=("Consolas", 9), bg="#FBFDFF", fg="#1E293B",
            relief="flat", bd=0, wrap="word", highlightthickness=1,
            highlightbackground="#E2E8F0")
        self.log_text.pack(fill="x")

    def refresh_option_hint(self):
        """★ v1.1.5 移植：根据选项显示提示"""
        try:
            parts = []
            if self.var_keep_all_prices.get():
                parts.append("【保留所有含税单价】含税单价列不做删减（保留原始单价），"
                             "价税合计只保留被取用行的数据；例外：整组均无价的组，含税单价同样不保留。")
            if self.var_keep_lowest.get():
                parts.append("【按最低价核算】同一组的标准料与替代料放在一起比价，"
                             "取含税单价最低的一行作为取用行（价格相同取靠前的一行）。"
                             "取到替代料时，替代料数量自动对齐同组标准料。")
            tail = "被取用行的价税合计 = 数量 × 含税单价（公式）。"
            if parts:
                parts.append(tail)
                self.label_option_hint.config(text="\n".join(parts), fg="#0066CC")
            else:
                self.label_option_hint.config(
                    text="未启用（默认）：含税单价与价税合计同步按规则取用组内首个有价格的物料（标准优先）；"
                         "未被取用的物料两列均清空。" + tail,
                    fg="#64748B"
                )
        except Exception:
            pass

    def on_toggle_options(self):
        """★ v1.1.5 移植：勾选项变更时保存配置"""
        self.refresh_option_hint()
        try:
            self.persist_settings()
        except Exception:
            pass

    def _on_drop_bom_tkdnd(self, event):
        try:
            paths = parse_tkdnd_paths(getattr(event, 'data', ''))
            self.log(f"[拖放] BOM 卡片收到 {len(paths)} 项")
            self._on_drop_bom(paths)
        except Exception as e:
            self.log(f"[拖放] BOM 异常：{e}")
            self.log(traceback.format_exc())

    def _on_drop_price_db_tkdnd(self, event):
        try:
            paths = parse_tkdnd_paths(getattr(event, 'data', ''))
            self.log(f"[拖放] 参考库卡片收到 {len(paths)} 项")
            self._on_drop_price_db(paths)
        except Exception as e:
            self.log(f"[拖放] 参考库异常：{e}")
            self.log(traceback.format_exc())

    def _decode_drop_path(self, item):
        try:
            if isinstance(item, bytes):
                for enc in ("gbk", "utf-8", "utf-16"):
                    try:
                        return item.decode(enc)
                    except Exception:
                        continue
                return item.decode("gbk", errors="ignore")
            return str(item)
        except Exception:
            return ""

    def _collect_excel_paths(self, files):
        collected = []
        for item in files:
            try:
                p = self._decode_drop_path(item)
                if not p:
                    continue
                if os.path.isfile(p) and p.lower().endswith(('.xlsx', '.xls')):
                    collected.append(p)
                elif os.path.isdir(p):
                    for root, _, fs in os.walk(p):
                        for f in fs:
                            if f.lower().endswith(('.xlsx', '.xls')):
                                collected.append(os.path.join(root, f))
            except Exception:
                continue
        return collected

    def _on_drop_bom(self, files):
        valid_files = self._collect_excel_paths(files)
        if not valid_files:
            self.log("[拖放] BOM 卡片未识别到有效 Excel")
            return
        self.selected_files = valid_files
        self.config["last_bom_input_dir"] = os.path.dirname(valid_files[0])
        self.var_input_text.set(
            f"已拖入 {len(valid_files)} 个文件 (目录: {os.path.basename(self.config['last_bom_input_dir'])})")
        self.persist_settings()
        self.log(f"[拖放] BOM 卡片收到 {len(valid_files)} 个文件")
        self._load_bom_files_async(valid_files)

    def _on_drop_price_db(self, files):
        new_added = self._collect_excel_paths(files)
        if not new_added:
            self.log("[拖放] 参考库卡片未识别到有效 Excel")
            return
        self.config["last_price_db_dir"] = os.path.dirname(new_added[0])
        added_cnt = 0
        for f in new_added:
            try:
                if any(item.get("path") == f for item in self.price_db_list):
                    continue
                _, _, _, auto_c, auto_p = cached_fast_inspect(f, max_rows=25)
                self.price_db_list.append({
                    "path": f,
                    "code_col": auto_c if auto_c else "E",
                    "price_col": auto_p if auto_p else "N"
                })
                added_cnt += 1
            except Exception as e:
                self.log(f"[拖放] 单个参考库解析失败：{os.path.basename(f)} - {e}")
        self.refresh_db_tree(select_idx=len(self.price_db_list) - 1)
        self.persist_settings()
        self.log(f"[拖放] 参考库加入 {added_cnt} 个（共 {len(self.price_db_list)} 个）")

    def _load_bom_files_async(self, files):
        self.label_status.config(text=f"正在后台解析 {len(files)} 个 BOM 文件 ...")
        self.log(f"[解析] 后台解析 {len(files)} 个文件 ...")
        threading.Thread(target=self._load_bom_files_worker, args=(files,), daemon=True).start()

    def _load_bom_files_worker(self, files):
        loaded = {}
        import time as _t
        for f in files:
            try:
                t0 = _t.time()
                info = inspect_excel_all_sheets(f)
                t1 = _t.time()
                loaded[f] = info
                self.log(f"[解析] {os.path.basename(f)} → {len(info.get('sheet_order', []))} 个 Sheet "
                         f"({(t1 - t0):.2f}s)")
            except Exception as e:
                self.log(f"[解析] {os.path.basename(f)} 失败: {e}")
        self._post(self._on_bom_files_loaded, loaded, files)

    def _on_bom_files_loaded(self, loaded, files):
        self.bom_file_infos.update(loaded)

        for f in files:
            info = loaded.get(f, {})
            sheet_order = info.get("sheet_order", [])
            vars_for_file = self.sheet_checkbox_vars.setdefault(f, {})
            for idx, sh in enumerate(sheet_order):
                if sh not in vars_for_file:
                    vars_for_file[sh] = tk.BooleanVar(value=(idx == 0))

        display_names = [os.path.basename(f) for f in files]
        try:
            self.file_combo["values"] = display_names
            if display_names:
                self.file_combo.current(0)
        except Exception:
            pass

        if files:
            self._refresh_sheet_view_for_file(files[0])
            self.label_status.config(text=f"已就绪: 待处理 {len(files)} 个文件")
        else:
            self.sheet_infos = {}
            self.current_file_path = None
            self.render_sheet_checkboxes(None, ["(选择 Excel 后在此处勾选 Sheet)"])
            self._hide_manual_bom_preview()
            self.label_status.config(text="准备就绪")

    def _refresh_sheet_view_for_file(self, file_path):
        self._scroll_frozen += 1
        try:
            info = self.bom_file_infos.get(file_path, {})
            order = info.get("sheet_order", [])
            self.sheet_infos = info.get("sheets", {})
            self.current_file_path = file_path
            self.render_sheet_checkboxes(file_path, order)
            if order:
                self.root.after(30, lambda: self._preview_sheet(order[0]))
            else:
                self._hide_manual_bom_preview()
                self.var_m_code.set("")
                self.var_m_price.set("")
                self.var_m_amount.set("")
        finally:
            try:
                self._scroll_frozen = max(0, self._scroll_frozen - 1)
                if self._scroll_frozen == 0:
                    self._schedule_frame_sync(1)
            except Exception:
                pass

    def _on_file_changed(self, event=None):
        try:
            idx = self.file_combo.current()
            if idx < 0 or idx >= len(self.selected_files):
                return
            f = self.selected_files[idx]
            if f == self.current_file_path:
                return
            self._refresh_sheet_view_for_file(f)
            self.log(f"[切换文件] 当前文件：{os.path.basename(f)}")
        except Exception as e:
            self.log(f"[切换文件] 失败：{e}")

    def clear_all_files(self):
        try:
            if self.selected_files:
                if not messagebox.askyesno("确认清空",
                    f"确定要清空所有已选的 {len(self.selected_files)} 个 BOM 文件吗？\n"
                    f"（价格参考库不受影响）"):
                    return

            self.selected_files = []
            self.bom_file_infos.clear()
            self.sheet_checkbox_vars.clear()
            self.sheet_infos.clear()
            self.current_file_path = None
            self.current_preview_sheet = None

            self.var_input_text.set("尚未选择文件 (点击浏览或直接拖放 Excel/文件夹至此)")

            try:
                self.file_combo.set("")
                self.file_combo["values"] = []
            except Exception:
                pass

            self.render_sheet_checkboxes(None, ["(选择 Excel 后在此处勾选 Sheet)"])
            self._hide_manual_bom_preview()

            self.var_m_code.set("")
            self.var_m_price.set("")
            self.var_m_amount.set("")

            try:
                self.progress["value"] = 0
                self.progress["maximum"] = 100
                self.label_percent.config(text="0%")
                self.label_status.config(text="已清空 (支持将文件直接拖入卡片区域)")
            except Exception:
                pass

            self._preview_sig = None
            self._manual_preview_sig = None

            self.log("[清空] 已清空所有已选 BOM 文件与勾选状态")
        except Exception as e:
            self.log(f"[清空] 失败：{e}")
            self.log(traceback.format_exc())

    def render_sheet_checkboxes(self, file_path, sheet_names):
        self._scroll_frozen += 1
        try:
            self._render_sheet_checkboxes_impl(file_path, sheet_names)
        except Exception as e:
            self.log(f"[Sheet] 渲染失败：{e}")
        finally:
            try:
                self._scroll_frozen = max(0, self._scroll_frozen - 1)
                if self._scroll_frozen == 0:
                    self._schedule_frame_sync(1)
            except Exception:
                pass

    def _render_sheet_checkboxes_impl(self, file_path, sheet_names):
        for w in self.sheet_checks_box.winfo_children():
            w.destroy()
        self.sheet_ui_widgets.clear()

        if not sheet_names:
            tk.Label(self.sheet_checks_box, text="(该文件没有 Sheet)",
                     font=("微软雅黑", 8), bg="#F8FAFC", fg="#94A3B8").grid(
                row=0, column=0, padx=6, pady=2, sticky="w")
            return

        placeholder = sheet_names[0].startswith("(")
        if placeholder:
            var = tk.BooleanVar(value=False)
            tk.Checkbutton(self.sheet_checks_box, text=sheet_names[0], variable=var,
                           bg="#F8FAFC", activebackground="#F8FAFC",
                           font=("微软雅黑", 8), state="disabled").grid(
                row=0, column=0, padx=6, pady=2, sticky="w")
            return

        vars_for_file = self.sheet_checkbox_vars.setdefault(file_path, {})

        col_cnt = 0
        row_cnt = 0
        for idx, sh in enumerate(sheet_names):
            cell = tk.Frame(self.sheet_checks_box, bg="#F8FAFC")
            cell.grid(row=row_cnt, column=col_cnt, padx=2, pady=1, sticky="w")
            if sh not in vars_for_file:
                vars_for_file[sh] = tk.BooleanVar(value=(idx == 0))
            var = vars_for_file[sh]
            chk = tk.Checkbutton(cell, variable=var, bg="#F8FAFC",
                                 activebackground="#F8FAFC",
                                 command=lambda s=sh: self._on_sheet_check_click(s))
            chk.pack(side="left")
            lbl = tk.Label(cell, text=sh, font=("微软雅黑", 8),
                           bg="#F8FAFC", fg="#334155", cursor="hand2", padx=2)
            lbl.pack(side="left")
            lbl.bind("<Button-1>", lambda e, s=sh: self._preview_sheet(s))
            self.sheet_ui_widgets[sh] = {"cell": cell, "chk": chk, "lbl": lbl}
            col_cnt += 1
            if col_cnt >= 5:
                col_cnt = 0
                row_cnt += 1

    def _on_sheet_check_click(self, sheet_name):
        f = self.current_file_path
        if not f:
            return
        var = self.sheet_checkbox_vars.get(f, {}).get(sheet_name)
        if var and var.get():
            self._preview_sheet(sheet_name)

    def _preview_sheet(self, sheet_name):
        self._scroll_frozen += 1
        try:
            self._preview_sheet_impl(sheet_name)
        except Exception as e:
            self.log(f"[预览] 切换失败：{e}")
        finally:
            try:
                self._scroll_frozen = max(0, self._scroll_frozen - 1)
                if self._scroll_frozen == 0:
                    self._schedule_frame_sync(1)
            except Exception:
                pass

    def _preview_sheet_impl(self, sheet_name):
        if sheet_name not in self.sheet_infos:
            return
        self.current_preview_sheet = sheet_name
        for sn, w in self.sheet_ui_widgets.items():
            if sn == sheet_name:
                w["cell"].configure(bg="#DBEAFE")
                w["lbl"].configure(bg="#DBEAFE", fg="#1E40AF",
                                   font=("微软雅黑", 8, "bold"))
            else:
                w["cell"].configure(bg="#F8FAFC")
                w["lbl"].configure(bg="#F8FAFC", fg="#334155",
                                   font=("微软雅黑", 8))

        info = self.sheet_infos[sheet_name]
        bom_type = info.get("bom_type", "manual")

        if bom_type == "system":
            self._hide_manual_bom_preview()
            self.var_m_code.set("")
            self.var_m_price.set("")
            self.var_m_amount.set("")
            self.log(f"[预览] {sheet_name} 判定为系统 BOM，隐藏手工预览")
            return

        col_letters = info.get("col_letters", [])
        raw_rows = info.get("raw_rows", [])
        dropdown_options = info.get("dropdown_options", [])
        auto_code = info.get("auto_code", "")
        auto_price = info.get("auto_price", "")

        if not auto_code and not auto_price:
            self._hide_manual_bom_preview()
            self.var_m_code.set("")
            self.var_m_price.set("")
            self.var_m_amount.set("")
            self.log(f"[预览] {sheet_name} 未识别到有效列，隐藏手工预览")
            return

        if not col_letters or not dropdown_options:
            self._hide_manual_bom_preview()
            return

        self.manual_preview_card.pack(fill="x", padx=12, pady=(2, 6))
        self.manual_preview_visible = True
        self.mp_title.config(text=f"▼ 手工 BOM 识别预览 - [{sheet_name}]")

        for combo in (self.manual_combo_code, self.manual_combo_price, self.manual_combo_amount):
            combo["values"] = dropdown_options

        def pick(letter):
            if not letter:
                return ""
            for opt in dropdown_options:
                if parse_col_letter(opt) == str(letter).upper():
                    return opt
            return ""

        cur_c = info.get("code_col") or auto_code or ""
        cur_p = info.get("price_col") or auto_price or ""
        cur_a = info.get("amount_col") or info.get("auto_amount") or ""
        self.manual_combo_code.set(pick(cur_c))
        self.manual_combo_price.set(pick(cur_p))
        self.manual_combo_amount.set(pick(cur_a))
        self.var_m_code.set(str(cur_c).upper())
        self.var_m_price.set(str(cur_p).upper())
        self.var_m_amount.set(str(cur_a).upper())
        self._render_manual_preview_grid(col_letters, raw_rows)

    def _hide_manual_bom_preview(self):
        try:
            if getattr(self, "manual_preview_visible", False):
                self.manual_preview_card.pack_forget()
                self.manual_preview_visible = False
        except Exception:
            pass

    def _render_manual_preview_grid(self, col_letters, raw_rows):
        try:
            display = [tuple(str(v) if v is not None else "" for v in row) for row in raw_rows]
            sig = (self.current_file_path, tuple(col_letters), tuple(display))
            if sig == self._manual_preview_sig:
                return
            self._manual_preview_sig = sig
            tree = self.manual_preview_tree
            with self._suspend_scroll_sync():
                for c in tree.get_children():
                    tree.delete(c)
                if tuple(tree["columns"]) != tuple(col_letters):
                    tree["columns"] = col_letters
                    for let in col_letters:
                        tree.heading(let, text=f"{let} 列")
                        tree.column(let, width=95, anchor="center")
                for row_display in display:
                    tree.insert("", "end", values=row_display)
        except Exception as e:
            self.log(f"[预览] 渲染失败：{e}")

    def _on_manual_col_changed(self, event=None):
        try:
            c_let = parse_col_letter(self.manual_combo_code.get())
            p_let = parse_col_letter(self.manual_combo_price.get())
            a_let = parse_col_letter(self.manual_combo_amount.get())
            self.var_m_code.set(c_let)
            self.var_m_price.set(p_let)
            self.var_m_amount.set(a_let)
            cur = getattr(self, 'current_preview_sheet', None)
            if cur and cur in self.sheet_infos:
                self.sheet_infos[cur]["code_col"] = c_let
                self.sheet_infos[cur]["price_col"] = p_let
                self.sheet_infos[cur]["amount_col"] = a_let
            f = self.current_file_path
            if f and f in self.bom_file_infos and cur:
                try:
                    self.bom_file_infos[f]["sheets"][cur]["code_col"] = c_let
                    self.bom_file_infos[f]["sheets"][cur]["price_col"] = p_let
                    self.bom_file_infos[f]["sheets"][cur]["amount_col"] = a_let
                except Exception:
                    pass
            self.log(f"[映射] [{os.path.basename(f) if f else '?'} | {cur or '?'}] "
                     f"料号={c_let or '-'} 单价={p_let or '-'} 金额={a_let or '-'}")
        except Exception as e:
            self.log(f"[映射] 更新失败：{e}")

    def select_all_sheets(self):
        f = self.current_file_path
        if f and f in self.sheet_checkbox_vars:
            for var in self.sheet_checkbox_vars[f].values():
                var.set(True)

    def clear_all_sheets(self):
        f = self.current_file_path
        if f and f in self.sheet_checkbox_vars:
            for var in self.sheet_checkbox_vars[f].values():
                var.set(False)

    def get_selected_sheet_names_for(self, file_path):
        vars_for_file = self.sheet_checkbox_vars.get(file_path, {})
        return [sh for sh, var in vars_for_file.items() if var.get()]

    def choose_files(self):
        initial_dir = self.config.get("last_bom_input_dir", "")
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")
        files = filedialog.askopenfilenames(
            title="选择待核算 Excel 文件（支持多选）",
            initialdir=initial_dir,
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")])
        if files:
            self.selected_files = list(files)
            self.config["last_bom_input_dir"] = os.path.dirname(files[0])
            self.var_input_text.set(
                f"已选中 {len(files)} 个文件 (目录: {os.path.basename(self.config['last_bom_input_dir'])})")
            self.persist_settings()
            self.log(f"[选文件] 已选 {len(files)} 个 Excel")
            self._load_bom_files_async(self.selected_files)

    def choose_output_dir(self):
        initial_dir = self.var_output_dir.get().strip()
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")
        folder = filedialog.askdirectory(title="选择保存位置文件夹", initialdir=initial_dir)
        if folder:
            self.var_output_dir.set(folder)
            self.config["last_output_dir"] = folder
            self.persist_settings()
            self.log(f"[输出目录] {folder}")

    def open_output_dir(self):
        target = self.var_output_dir.get().strip()
        if not target or not os.path.exists(target):
            try:
                os.makedirs(target, exist_ok=True)
            except Exception:
                messagebox.showwarning("提示", "保存位置文件夹不存在！")
                return
        os.startfile(target)

    def persist_settings(self):
        try:
            save_config(
                self.config.get("last_bom_input_dir", ""),
                self.config.get("last_price_db_dir", ""),
                self.var_output_dir.get().strip(),
                self.price_db_list,
                self.var_usd_rate.get().strip(),
                keep_all_prices=self.var_keep_all_prices.get(),
                keep_lowest_price=self.var_keep_lowest.get())
        except Exception:
            pass

    def refresh_db_tree(self, select_idx=0):
        for item in self.tree_dbs.get_children():
            self.tree_dbs.delete(item)
        for idx, item in enumerate(self.price_db_list):
            self.tree_dbs.insert("", "end", iid=str(idx),
                                 values=(os.path.basename(item.get("path", "")),
                                         item.get("code_col", ""),
                                         item.get("price_col", ""),
                                         item.get("path", "")))
        children = self.tree_dbs.get_children()
        if children:
            t_idx = max(0, min(select_idx, len(children) - 1))
            self.tree_dbs.selection_set(children[t_idx])
            self.on_db_selected(None)
        else:
            self.combo_code["values"] = []
            self.combo_code.set("")
            self.combo_price["values"] = []
            self.combo_price.set("")
            self.clear_preview()

    def clear_preview(self):
        try:
            for c in self.tree_preview.get_children():
                self.tree_preview.delete(c)
            self.tree_preview["columns"] = []
        except Exception:
            pass
        self._preview_sig = None

    def on_db_selected(self, event):
        selected = self.tree_dbs.selection()
        if not selected:
            return
        idx = int(selected[0])
        item_data = self.price_db_list[idx]
        file_path = item_data.get("path", "")
        col_letters, raw_rows, dropdown_options, auto_c, auto_p = \
            cached_fast_inspect(file_path, max_rows=25)
        self.combo_code["values"] = dropdown_options
        self.combo_price["values"] = dropdown_options
        saved_c = item_data.get("code_col", "")
        saved_p = item_data.get("price_col", "")

        def find_opt(letter, fallback):
            if letter:
                for opt in dropdown_options:
                    if parse_col_letter(opt) == parse_col_letter(letter):
                        return opt
            if fallback:
                for opt in dropdown_options:
                    if parse_col_letter(opt) == fallback:
                        return opt
            return ""

        matched_c = find_opt(saved_c, auto_c) or (
            dropdown_options[min(5, len(dropdown_options) - 1)] if dropdown_options else "")
        matched_p = find_opt(saved_p, auto_p) or (
            dropdown_options[min(13, len(dropdown_options) - 1)] if dropdown_options else "")
        self.combo_code.set(matched_c)
        self.combo_price.set(matched_p)
        item_data["code_col"] = parse_col_letter(matched_c)
        item_data["price_col"] = parse_col_letter(matched_p)
        self.tree_dbs.item(selected[0], values=(
            os.path.basename(file_path), item_data["code_col"],
            item_data["price_col"], file_path))
        self.persist_settings()
        self.render_preview_grid(col_letters, raw_rows)

    def render_preview_grid(self, col_letters, raw_rows):
        if not col_letters or not raw_rows:
            self.clear_preview()
            return
        try:
            display = [tuple(str(v) if v is not None else "" for v in row) for row in raw_rows]
            sig = (tuple(col_letters), tuple(display))
            if sig == self._preview_sig:
                return
            self._preview_sig = sig
            tree = self.tree_preview
            with self._suspend_scroll_sync():
                for c in tree.get_children():
                    tree.delete(c)
                if tuple(tree["columns"]) != tuple(col_letters):
                    tree["columns"] = col_letters
                    for let in col_letters:
                        tree.heading(let, text=f"{let} 列")
                        tree.column(let, width=95, anchor="center")
                for row_display in display:
                    tree.insert("", "end", values=row_display)
        except Exception as e:
            self.log(f"[预览] 渲染失败：{e}")

    def on_col_dropdown_changed(self, event):
        selected = self.tree_dbs.selection()
        if not selected:
            return
        idx = int(selected[0])
        code_let = parse_col_letter(self.combo_code.get())
        price_let = parse_col_letter(self.combo_price.get())
        self.price_db_list[idx]["code_col"] = code_let
        self.price_db_list[idx]["price_col"] = price_let
        file_path = self.price_db_list[idx]["path"]
        self.tree_dbs.item(selected[0], values=(os.path.basename(file_path),
                                                code_let, price_let, file_path))
        self.persist_settings()
        self.log(f"[映射] {os.path.basename(file_path)} 料号={code_let} 价格={price_let}")

    def add_price_db(self):
        initial_dir = self.config.get("last_price_db_dir", "")
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")
        files = filedialog.askopenfilenames(
            title="选择价格参考库 Excel", initialdir=initial_dir,
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")])
        if not files:
            return
        self.config["last_price_db_dir"] = os.path.dirname(files[0])
        added = 0
        for f in files:
            try:
                if any(item.get("path") == f for item in self.price_db_list):
                    continue
                _, _, _, auto_c, auto_p = cached_fast_inspect(f, max_rows=25)
                self.price_db_list.append({
                    "path": f,
                    "code_col": auto_c if auto_c else "E",
                    "price_col": auto_p if auto_p else "N"
                })
                added += 1
            except Exception as e:
                self.log(f"[加库] {os.path.basename(f)} 失败：{e}")
        self.refresh_db_tree(select_idx=len(self.price_db_list) - 1)
        self.persist_settings()
        self.log(f"[加库] 新增 {added} 个参考库（共 {len(self.price_db_list)} 个）")

    def delete_price_db(self):
        selected = self.tree_dbs.selection()
        if not selected:
            return
        idx = int(selected[0])
        name = os.path.basename(self.price_db_list[idx].get("path", ""))
        del self.price_db_list[idx]
        self.refresh_db_tree(select_idx=max(0, idx - 1))
        self.persist_settings()
        self.log(f"[删库] {name}")

    def move_up_db(self):
        selected = self.tree_dbs.selection()
        if not selected:
            return
        idx = int(selected[0])
        if idx > 0:
            self.price_db_list[idx - 1], self.price_db_list[idx] = \
                self.price_db_list[idx], self.price_db_list[idx - 1]
            self.refresh_db_tree(select_idx=idx - 1)
            self.persist_settings()

    def move_down_db(self):
        selected = self.tree_dbs.selection()
        if not selected:
            return
        idx = int(selected[0])
        if idx < len(self.price_db_list) - 1:
            self.price_db_list[idx + 1], self.price_db_list[idx] = \
                self.price_db_list[idx], self.price_db_list[idx + 1]
            self.refresh_db_tree(select_idx=idx + 1)
            self.persist_settings()

    def run_process(self):
        if not self.selected_files:
            messagebox.showwarning("提示", "请先选择需要核算的 Excel 文件！")
            return
        output_dir = self.var_output_dir.get().strip()
        if not output_dir:
            messagebox.showwarning("提示", "请指定保存结果的文件夹！")
            return
        if not os.path.exists(output_dir):
            try:
                os.makedirs(output_dir)
            except Exception as e:
                messagebox.showerror("错误", f"无法创建输出文件夹:\n{e}")
                return
        self.persist_settings()
        file_infos_snapshot = {}
        for f in self.selected_files:
            if f in self.bom_file_infos:
                file_infos_snapshot[f] = self.bom_file_infos[f]

        sheets_snapshot = {}
        for f in self.selected_files:
            sheets_snapshot[f] = self.get_selected_sheet_names_for(f)

        keep_all_prices = bool(self.var_keep_all_prices.get())
        keep_lowest = bool(self.var_keep_lowest.get())

        self.log("=" * 50)
        self.log(f"[开始] 核算任务启动：{len(self.selected_files)} 个文件")
        self.log(f"       输出目录：{output_dir}")
        self.log(f"       处理选项：{'保留所有含税单价' if keep_all_prices else '默认价格清空'}"
                 f" / {'按最低价核算' if keep_lowest else '标准优先'}")
        for f in self.selected_files:
            own = sheets_snapshot.get(f, [])
            tag = "、".join(own) if own else "（未勾选）"
            self.log(f"       · {os.path.basename(f)} → {tag}")
        self.log("=" * 50)
        threading.Thread(target=self._worker_process,
                         args=(output_dir, file_infos_snapshot, sheets_snapshot,
                               keep_all_prices, keep_lowest), daemon=True).start()

    def _worker_process(self, output_dir, file_infos, sheets_snapshot,
                        keep_all_prices=False, keep_lowest=False):
        try:
            usd_rate = float(self.var_usd_rate.get().strip())
        except ValueError:
            usd_rate = 7.20

        self._post(lambda: self.btn_run.config(
            state="disabled", bg="#94A3B8", text="正在处理中..."))
        self._post(lambda: self.label_status.config(
            text="正在加载各订单价格参考库并折算汇率..."))
        self.log(f"[参数] 汇率 USD/CNY={usd_rate}")

        multi_dbs = []
        if self.price_db_list:
            self.log(f"[参考库] 正在加载 {len(self.price_db_list)} 个参考库 ...")
            multi_dbs = load_multi_price_dicts(self.price_db_list, usd_rate=usd_rate)
            for db in multi_dbs:
                self.log(f"  · {db['name']}：{len(db['map'])} 条价格记录")
        else:
            self.log("[参考库] 未配置参考库")

        total = len(self.selected_files)
        self._post(lambda: self.progress.config(maximum=total, value=0))

        success_list = []
        error_list = []

        for idx, file_path in enumerate(self.selected_files, 1):
            file_name = os.path.basename(file_path)
            self._post(self._update_ui_progress, idx, total, file_name)

            own_sheets = sheets_snapshot.get(file_path, [])
            if not own_sheets:
                self.log(f"[{idx}/{total}] ⚠ 跳过（未勾选任何 Sheet）：{file_name}")
                continue

            self.log(f"[{idx}/{total}] 处理：{file_name}")
            self.log(f"      核算 Sheet：{'、'.join(own_sheets)}")

            sheet_col_map = {}
            info = file_infos.get(file_path)
            if info:
                for sn, sinfo in info.get("sheets", {}).items():
                    sheet_col_map[sn] = {
                        "code_let": (sinfo.get("code_col") or sinfo.get("auto_code") or "").upper(),
                        "price_let": (sinfo.get("price_col") or sinfo.get("auto_price") or "").upper(),
                        "amount_let": (sinfo.get("amount_col") or sinfo.get("auto_amount") or "").upper(),
                    }
            output_path = os.path.join(output_dir, file_name)
            try:
                process_excel_auto(file_path, output_path, own_sheets,
                                   multi_dbs, sheet_col_map,
                                   keep_all_prices, keep_lowest)
                success_list.append(file_name)
                self.log(f"  ✓ 完成：{file_name}")
            except PermissionError:
                err = f"【{file_name}】: 文件被 Excel/WPS 打开占用，请关闭后重试。"
                error_list.append(err)
                self.log(f"  ✗ 失败：{err}")
            except Exception as e:
                err = f"【{file_name}】: {str(e)}"
                error_list.append(err)
                self.log(f"  ✗ 异常：{err}")
                self.log(traceback.format_exc())

        self._post(self._on_finish, success_list, error_list,
                   output_dir, multi_dbs, sheets_snapshot, usd_rate)

    def _update_ui_progress(self, idx, total, file_name):
        self.label_status.config(text=f"正在处理 ({idx}/{total}): {file_name}")
        self.label_percent.config(text=f"{int((idx / total) * 100)}%")
        self.progress["value"] = idx

    def _on_finish(self, success_list, error_list, output_dir,
                   multi_dbs, sheets_snapshot, usd_rate):
        self.btn_run.config(state="normal", bg="#0284C7", text="▶  开始成本核算")
        self.label_status.config(text="处理完成！")
        self.log("=" * 50)
        self.log(f"[结束] 成功 {len(success_list)} 个 / 失败 {len(error_list)} 个")
        for e in error_list[:10]:
            self.log(f"  ！{e}")
        self.log("=" * 50)

        db_summary = "、".join([f"{db['name']}({len(db['map'])}条)" for db in multi_dbs]) if multi_dbs else "无"

        file_summary_lines = []
        for f in self.selected_files:
            own = sheets_snapshot.get(f, [])
            tag = "、".join(own) if own else "（未勾选，已跳过）"
            file_summary_lines.append(f"  · {os.path.basename(f)}: {tag}")
        file_summary = "\n".join(file_summary_lines[:6])
        if len(file_summary_lines) > 6:
            file_summary += f"\n  ... 等共 {len(file_summary_lines)} 个文件"

        # ★ v2.9.0：结果弹窗收敛为「每次运行只弹一个」，且这一个自带
        #   「是否立即打开结果保存文件夹？」—— 既保留询问能力，又去掉重复确认。
        #   （原来：全部成功时连弹「处理成功」+「核算完成 / 是否打开目标文件夹？」两次；
        #     部分失败时先弹失败详情、紧接着再弹一次确认。两处都属重复确认，已合并。）
        err_msg = "\n".join(error_list[:8])
        if len(error_list) > 8:
            err_msg += f"\n... 等共 {len(error_list)} 个错误"

        if not error_list:
            title = "处理成功"
            body = (f"🎉 全部处理完成！\n\n共成功核算: {len(success_list)} 个文件\n"
                    f"文件清单:\n{file_summary}\n\n"
                    f"采用 USD 汇率: {usd_rate}\n"
                    f"生效参考库: {db_summary}")
            icon = messagebox.QUESTION
        elif success_list:
            title = "处理结果 (存在失败)"
            body = (f"成功: {len(success_list)} 个\n失败: {len(error_list)} 个\n\n"
                    f"文件清单:\n{file_summary}\n\n【失败详情】:\n{err_msg}")
            icon = messagebox.WARNING
        else:
            title = "处理结果 (存在失败)"
            body = (f"成功: 0 个\n失败: {len(error_list)} 个\n\n"
                    f"文件清单:\n{file_summary}\n\n【失败详情】:\n{err_msg}")
            icon = None

        if icon is None:
            # 一个都没成功：没有可看的结果，只报告，不问是否打开文件夹
            messagebox.showerror(title, body)
        elif messagebox.askyesno(title, f"{body}\n\n是否立即打开结果保存文件夹？", icon=icon):
            self.open_output_dir()


# ================= 入口 =================
if __name__ == "__main__":
    if HAS_TKDND:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
    # ★ v2.9.0：构造期间先把根窗口藏起来。
    #   Tk() 一建出来，窗口就已存在；不藏的话，从 Tk() 到控件建完这约 1 秒里，
    #   屏幕上会挂着一个全白、且还没定位的窗（就是用户反馈的"先跳出个框、还不在中间"）。
    #   藏起来后由 ModernCostCleanerApp.reveal_window() 统一定位并一次性显示。
    try:
        root.withdraw()
    except Exception:
        pass
    app = ModernCostCleanerApp(root)
    root.mainloop()