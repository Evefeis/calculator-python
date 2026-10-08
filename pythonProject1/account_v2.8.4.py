# -*- coding: utf-8 -*-
"""BOM 成本核算工作台 v2.8.4

v2.8.4 更新：
  · 滚动条拖动不再撕裂：_do_sync 缓存宽高，只有真正变化时才更新
  · 主 canvas 增加平滑滚轮绑定
  · 手工 BOM 补齐标准 BOM 独有规则：电芯穿透、无效料号清空、智能删列
  · 料号为空的行，价格列与金额列强制清空（标准/手工 BOM 均适用）
  · 价税合计全部强制重写为公式：=数量列*价格列
  · 智能删除"标准用量"：仅当"标准用量"和"实际用量"同时存在时才删除
  · 合计行紧贴最后一行有效数据
  · 替代组统一逻辑：同组只保留一个有价行；保留替代→标黄；保留标准→清残留色
  · 表头规范化：单价→含税单价、总价→价税合计
  · 拖放使用 tkinterdnd2（主线程回调，Python 3.12 稳定）
  · 后台线程解析 BOM，多 Sheet 独立识别 + 透视跟随
  · 无有效列时强制折叠手工预览
"""
import os
import sys
import re
import json
import ctypes
import warnings
import threading
import traceback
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
    if not data:
        return []
    s = str(data)
    paths = []
    i, n = 0, len(s)
    while i < n:
        c = s[i]
        if c == '{':
            j = s.find('}', i + 1)
            if j == -1:
                paths.append(s[i + 1:])
                break
            paths.append(s[i + 1:j])
            i = j + 1
        elif c.isspace():
            i += 1
        else:
            j = i
            while j < n and not s[j].isspace() and s[j] != '{':
                j += 1
            paths.append(s[i:j])
            i = j
    return [p for p in paths if p.strip()]


# ================= Windows 高清 DPI =================
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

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


# ================= 多 Sheet 一次性透视（BOM 用） =================
def _build_sheet_info(raw_rows, cell_objects, bom_check_row=38):
    r1_texts = [str(v or "").strip() for v in (raw_rows[0] if raw_rows else [])]
    r38_texts = []
    if len(raw_rows) >= bom_check_row:
        r38_texts = [str(v or "").strip() for v in raw_rows[bom_check_row - 1]]
    bom_type = 'system' if (r38_texts and "子项类型" in r38_texts and "子项类型" not in r1_texts) else 'manual'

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
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
                return {**default_config, **saved}
        except Exception:
            return default_config
    return default_config


def save_config(bom_dir, price_dir, output_dir, price_db_list, usd_rate):
    try:
        config = {
            "last_bom_input_dir": bom_dir,
            "last_price_db_dir": price_dir,
            "last_output_dir": output_dir,
            "usd_exchange_rate": usd_rate,
            "price_db_list": price_db_list,
        }
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=4)
    except Exception:
        pass


def inspect_file_sheet_names(excel_path: str):
    if not excel_path or not os.path.exists(excel_path):
        return []
    wb = None
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True)
        return wb.sheetnames
    except Exception:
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


def auto_fit_sheet(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            cell.alignment = Alignment(vertical="center", wrap_text=False)
            if cell.value is not None:
                val_str = str(cell.value)
                if not val_str.startswith("="):
                    for line in val_str.split("\n"):
                        w = sum(2 if ord(c) > 127 else 1 for c in str(line))
                        if w > max_len:
                            max_len = w
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 60)
    for row_idx in range(1, ws.max_row + 1):
        ws.row_dimensions[row_idx].height = 26 if row_idx == 1 else 22


# ================= 系统 BOM 清洗 =================
def clean_sheet_system_bom(ws, multi_dbs):
    r1_vals = [str(ws.cell(row=1, column=c).value or "").strip()
               for c in range(1, min(ws.max_column, 20) + 1)]
    already_flat = ("子项类型" in r1_vals) or ("料品编码" in r1_vals) or ("料品名称" in r1_vals)

    if not already_flat:
        if hasattr(ws, '_images'):
            ws._images.clear()
        for merged_cell in list(ws.merged_cells.ranges):
            if merged_cell.min_row <= 37:
                ws.unmerge_cells(str(merged_cell))
        ws.delete_rows(1, 37)
        for merged_cell in list(ws.merged_cells.ranges):
            if merged_cell.min_row == 1:
                ws.unmerge_cells(str(merged_cell))
        _log("  · 已删除前 37 行元数据（系统 BOM 标准格式）")
    else:
        _log("  · 检测到第 1 行已是表头，跳过删除前 37 行（防止表头丢失）")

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
    for kw in ["展开级别", "层级", "级别", "BOM层级"]:
        if kw in header:
            level_col = header.index(kw) + 1
            break

    usage_col = None
    for kw in ["实际用量", "标准用量", "用量", "基本用量", "单位用量"]:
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

    discarded_substitute_rows = []
    for group in groups:
        retained_row = None
        for r in group:
            p_val = ws.cell(row=r, column=price_col).value
            a_val = ws.cell(row=r, column=amount_col).value
            if isinstance(p_val, str) and p_val.startswith("="): p_val = None
            if isinstance(a_val, str) and a_val.startswith("="): a_val = None
            p_str = str(p_val).strip() if p_val is not None else ""
            a_str = str(a_val).strip() if a_val is not None else ""
            if (p_str not in ("", "0", "0.0", "0.00")) or (a_str not in ("", "0", "0.0", "0.00")):
                retained_row = r
                break
        for r in group:
            t_val = str(ws.cell(row=r, column=type_col).value or "").strip()
            if t_val == "替代" and r != retained_row:
                discarded_substitute_rows.append(r)

    rows_to_clear = set()
    for dis_r in discarded_substitute_rows:
        rows_to_clear.add(dis_r)
        rows_to_clear.update(get_subordinate_rows(dis_r, max_row, level_map))
    for r in range(2, max_row + 1):
        c_val = ws.cell(row=r, column=code_col).value
        n_val = ws.cell(row=r, column=name_col).value
        if is_battery_cell(c_val, n_val):
            rows_to_clear.add(r)
            rows_to_clear.update(get_subordinate_rows(r, max_row, level_map))
    for r in range(2, max_row + 1):
        c_val = str(ws.cell(row=r, column=code_col).value or "").strip()
        if c_val.startswith('4'):
            sub_rows = get_subordinate_rows(r, max_row, level_map)
            if sub_rows:
                for sub_r in sub_rows:
                    sub_c = str(ws.cell(row=sub_r, column=code_col).value or "").strip()
                    if not (sub_c and sub_c[0].isdigit()):
                        rows_to_clear.add(sub_r)
    for r in range(2, max_row + 1):
        code_val = ws.cell(row=r, column=code_col).value
        if is_invalid_part_code(code_val):
            rows_to_clear.add(r)
    for r in range(2, max_row + 1):
        code_val = str(ws.cell(row=r, column=code_col).value or "").strip()
        if not code_val:
            rows_to_clear.add(r)

    for r in rows_to_clear:
        ws.cell(row=r, column=price_col).value = None
        ws.cell(row=r, column=amount_col).value = None
        ws.cell(row=r, column=price_col).fill = NO_FILL
        ws.cell(row=r, column=amount_col).fill = NO_FILL

    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    orange_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

    for group in groups:
        standard_rows = [r for r in group
                         if str(ws.cell(row=r, column=type_col).value or "").strip() == "标准"]
        actual_retained_row = None
        for r in group:
            p_val = ws.cell(row=r, column=price_col).value
            a_val = ws.cell(row=r, column=amount_col).value
            if isinstance(p_val, str) and p_val.startswith("="): p_val = None
            if isinstance(a_val, str) and a_val.startswith("="): a_val = None
            p_str = str(p_val).strip() if p_val is not None else ""
            a_str = str(a_val).strip() if a_val is not None else ""
            if (p_str not in ("", "0", "0.0", "0.00")) or (a_str not in ("", "0", "0.0", "0.00")):
                actual_retained_row = r
                break

        for r in group:
            if r != actual_retained_row:
                ws.cell(row=r, column=price_col).value = None
                ws.cell(row=r, column=amount_col).value = None
                ws.cell(row=r, column=price_col).fill = NO_FILL
                ws.cell(row=r, column=amount_col).fill = NO_FILL

        if actual_retained_row is not None:
            retained_type = str(ws.cell(row=actual_retained_row, column=type_col).value or "").strip()
            if retained_type != "标准":
                if not is_invalid_part_code(ws.cell(row=actual_retained_row, column=code_col).value):
                    ws.cell(row=actual_retained_row, column=price_col).fill = yellow_fill
                    ws.cell(row=actual_retained_row, column=amount_col).fill = yellow_fill
                for s_row in standard_rows:
                    if not is_invalid_part_code(ws.cell(row=s_row, column=code_col).value):
                        ws.cell(row=s_row, column=price_col).fill = yellow_fill
                        ws.cell(row=s_row, column=amount_col).fill = yellow_fill
        else:
            for s_row in standard_rows:
                if s_row in rows_to_clear:
                    continue
                code_val = str(ws.cell(row=s_row, column=code_col).value or "").strip()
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

    formula_count = 0
    for r in range(2, max_row + 1):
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
        if usage_let:
            ws.cell(row=r, column=amount_col).value = f"={usage_let}{r}*{price_let}{r}"
        else:
            ws.cell(row=r, column=amount_col).value = f"={price_let}{r}"
        ws.cell(row=r, column=amount_col).fill = NO_FILL
        formula_count += 1
    _log(f"  · 已强制重写 {formula_count} 行的价税合计公式（=数量×价格）")

    sum_row = max_row + 1
    amount_col_letter = get_column_letter(amount_col)
    ws.cell(row=sum_row, column=type_col).value = "合计"
    ws.cell(row=sum_row, column=amount_col).value = \
        f"=SUM({amount_col_letter}2:{amount_col_letter}{max_row})"
    auto_fit_sheet(ws)


# ================= 手工 BOM 清洗 =================
def clean_sheet_manual_bom(ws, multi_dbs, manual_col_cfg):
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

    if "子项类型" in header:
        _log("  · 检测到手工 BOM 含「子项类型」列，复用系统 BOM 替代组逻辑")
        clean_sheet_system_bom(ws, multi_dbs)
        return

    if "标准用量" in header and "实际用量" in header:
        try:
            c_std = header.index("标准用量") + 1
            ws.delete_cols(c_std, 1)
            _log("  · 检测到标准用量和实际用量同时存在，删除标准用量列")
            header = [str(ws.cell(row=actual_header_row, column=c).value or "").strip()
                      for c in range(1, ws.max_column + 1)]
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

    for col in (price_col, amount_col):
        c = ws.cell(row=actual_header_row, column=col)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center")

    price_let = get_column_letter(price_col)
    usage_let = get_column_letter(usage_col) if usage_col else None

    orange_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

    for r in range(actual_header_row + 1, max_row + 1):
        raw_code_val = ws.cell(row=r, column=code_col).value
        code_val = str(raw_code_val or "").strip()

        if not code_val:
            ws.cell(row=r, column=price_col).value = None
            ws.cell(row=r, column=amount_col).value = None
            ws.cell(row=r, column=price_col).fill = NO_FILL
            ws.cell(row=r, column=amount_col).fill = NO_FILL
            continue

        if is_invalid_part_code(code_val):
            ws.cell(row=r, column=price_col).value = None
            ws.cell(row=r, column=amount_col).value = None
            ws.cell(row=r, column=price_col).fill = NO_FILL
            ws.cell(row=r, column=amount_col).fill = NO_FILL
            continue

        name_val = ws.cell(row=r, column=name_col).value if name_col else None
        if is_battery_cell(code_val, name_val):
            ws.cell(row=r, column=price_col).value = None
            ws.cell(row=r, column=amount_col).value = None
            ws.cell(row=r, column=price_col).fill = NO_FILL
            ws.cell(row=r, column=amount_col).fill = NO_FILL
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
            ws.cell(row=r, column=price_col).fill = orange_fill
            ws.cell(row=r, column=amount_col).fill = orange_fill
            ws.cell(row=r, column=amount_col).value = None
            continue

    formula_count = 0
    for r in range(actual_header_row + 1, max_row + 1):
        code_val = str(ws.cell(row=r, column=code_col).value or "").strip()
        if not code_val or is_invalid_part_code(code_val):
            continue
        name_val = ws.cell(row=r, column=name_col).value if name_col else None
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
        if usage_let:
            ws.cell(row=r, column=amount_col).value = f"={usage_let}{r}*{price_let}{r}"
        else:
            ws.cell(row=r, column=amount_col).value = f"={price_let}{r}"
        ws.cell(row=r, column=amount_col).fill = NO_FILL
        formula_count += 1
    _log(f"  · 已强制重写 {formula_count} 行的价税合计公式（=数量×价格）")

    sum_row = max_row + 1
    amount_col_letter = get_column_letter(amount_col)
    ws.cell(row=sum_row, column=code_col).value = "合计"
    ws.cell(row=sum_row,
            column=amount_col).value = \
        f"=SUM({amount_col_letter}{actual_header_row + 1}:{amount_col_letter}{max_row})"
    auto_fit_sheet(ws)


def process_excel_auto(file_path: str, output_path: str, selected_sheets: list = None,
                       multi_dbs: list = None, sheet_col_map: dict = None):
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
            if ws.max_row >= 38:
                r38_texts = [str(cell.value or "").strip() for cell in ws[38]]
                if ("子项类型" in r38_texts) and ("子项类型" not in r1_texts):
                    is_system_bom = True

        if is_system_bom:
            _log(f"  · [{s_name}] 识别为「系统 BOM」，走穿透清空")
            clean_sheet_system_bom(ws, multi_dbs)
        else:
            _log(f"  · [{s_name}] 识别为「手工/常规 BOM」，走匹配补价")
            col_cfg = (sheet_col_map or {}).get(s_name, {})
            clean_sheet_manual_bom(ws, multi_dbs, col_cfg)

    wb.save(output_path)


# ================= UI =================
class ModernCostCleanerApp:
    def __init__(self, root):
        self.root = root

        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('pylontech.costcleaner.app.v284')
        except Exception:
            pass

        self.root.title("派能科技 · BOM 成本核算工作台 (v2.8.4)")
        self.root.geometry("980x950")
        self.root.minsize(860, 800)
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

        self.center_window()

        self.config = load_config()
        self.selected_files = []
        self.price_db_list = self.config.get("price_db_list", [])
        self.sheet_checkbox_vars = {}
        self.sheet_ui_widgets = {}
        self.bom_file_infos = {}
        self.sheet_infos = {}
        self.current_preview_sheet = None
        self.manual_preview_visible = False
        self.logo_img = None
        self._sync_pending = False
        # ★ 缓存上次宽度/高度，避免拖动滑块时反复重排
        self._last_cw = -1
        self._last_need = -1

        self.setup_styles()
        self.create_layout()

        _LOG_CALLBACK['fn'] = self.log

        self.refresh_db_tree()
        self.setup_drag_and_drop()

        self.log("=" * 50)
        self.log("BOM 成本核算工作台 v2.8.4 启动")
        self.log(f"  工作目录：{BASE_DIR}")
        self.log(f"  参考库数量：{len(self.price_db_list)}")
        self.log(f"  拖放支持：{'tkinterdnd2 (已启用)' if HAS_TKDND else '未安装 (pip install tkinterdnd2)'}")
        self.log("=" * 50)

    def center_window(self):
        self.root.update_idletasks()
        w = 980
        h = 950
        x = (self.root.winfo_screenwidth() // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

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
            self.root.after(0, self._log_impl, msg)
        except Exception:
            pass

    def _log_impl(self, msg):
        try:
            w = getattr(self, 'log_text', None)
            if w is None:
                return
            import time as _t
            ts = _t.strftime('[%H:%M:%S] ')
            w.insert('end', ts + str(msg) + '\n')
            w.see('end')
        except Exception:
            pass

    def _clear_log(self):
        try:
            self.log_text.delete('1.0', 'end')
        except Exception:
            pass

    def create_layout(self):
        font_title = ("微软雅黑", 10, "bold")
        font_text = ("微软雅黑", 9)
        font_btn = ("微软雅黑", 9)

        # 顶部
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
        tk.Label(top_bar, text="● 企业版 v2.8.4", font=("微软雅黑", 8, "bold"),
                 bg="#EFF6FF", fg="#0284C7", padx=10, pady=3).pack(side="right", padx=16)

        # 底部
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
        tk.Label(legend_row, text="📋 标记图例:", font=("微软雅黑", 8, "bold"),
                 bg="#FFFFFF", fg="#475569").pack(side="left", padx=(0, 4))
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

        # 主滚动区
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

        # ★ 分离两个事件：
        #   canvas 尺寸变化 → 设置内层 frame 宽度 + 更新 scrollregion
        #   内层 frame 内容变化 → 只更新 scrollregion（绝不改宽度，避免递归重排）
        def _on_canvas_configure(event):
            try:
                cw = max(event.width, 1)
                self.main_canvas.itemconfig(self._main_win, width=cw)
                # 延迟一帧，等内层 frame 完成布局再更新滚动区域
                self.root.after_idle(self._update_scrollregion)
            except Exception:
                pass

        def _on_frame_configure(event):
            if self._sync_pending:
                return
            self._sync_pending = True
            self.root.after_idle(self._do_frame_sync)

        self.main_canvas.bind("<Configure>", _on_canvas_configure)
        self.main_frame.bind("<Configure>", _on_frame_configure)
        # ★ 平滑滚轮绑定
        def _on_mousewheel(event):
            try:
                self.main_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except Exception:
                pass
            return "break"

        def _bind_mousewheel(_e=None):
            self.main_canvas.bind_all("<MouseWheel>", _on_mousewheel)

        def _unbind_mousewheel(_e=None):
            self.main_canvas.unbind_all("<MouseWheel>")

        self.main_canvas.bind("<Enter>", _bind_mousewheel)
        self.main_canvas.bind("<Leave>", _unbind_mousewheel)

        main_content = tk.Frame(self.main_frame, bg="#F8FAFC")
        main_content.pack(fill="both", expand=True, padx=16, pady=8)

        # 卡片 1
        self.card_bom = tk.Frame(main_content, bg="#FFFFFF",
                                 highlightbackground="#E2E8F0", highlightthickness=1)
        self.card_bom.pack(fill="x", pady=(0, 6))

        c1_head = tk.Frame(self.card_bom, bg="#FFFFFF")
        c1_head.pack(fill="x", padx=12, pady=(6, 2))
        tk.Label(c1_head, text="1. 待核算 BOM 任务中心 (支持将文件拖入此区域)",
                 font=font_title, bg="#FFFFFF", fg="#0F172A").pack(side="left")
        tk.Label(c1_head, text="电池模组标准子物料全保留 · 非数字子级穿透清空",
                 font=("微软雅黑", 8), bg="#FFFFFF", fg="#94A3B8").pack(side="right")

        r1 = tk.Frame(self.card_bom, bg="#FFFFFF")
        r1.pack(fill="x", padx=12, pady=(0, 4))
        self.var_input_text = tk.StringVar(value="尚未选择文件 (点击浏览或直接拖放 Excel/文件夹至此)")
        self.entry_input = tk.Entry(r1, textvariable=self.var_input_text, state="readonly",
                                    font=font_text, bg="#F8FAFC", fg="#64748B", relief="flat",
                                    highlightbackground="#E2E8F0", highlightthickness=1)
        self.entry_input.pack(side="left", fill="x", expand=True, ipady=4, padx=(0, 8))
        tk.Button(r1, text="📁 浏览文件...", font=font_btn, bg="#F1F5F9", relief="flat",
                  highlightbackground="#CBD5E1", highlightthickness=1, cursor="hand2",
                  padx=10, command=self.choose_files).pack(side="right")

        self.sheet_frame = tk.Frame(self.card_bom, bg="#F8FAFC",
                                    highlightbackground="#E2E8F0", highlightthickness=1)
        self.sheet_frame.pack(fill="x", padx=12, pady=(1, 3))
        sh_top = tk.Frame(self.sheet_frame, bg="#F8FAFC")
        sh_top.pack(fill="x", padx=6, pady=(2, 1))
        tk.Label(sh_top, text="核算工作表 (点击名称预览 / 勾选决定核算):",
                 font=("微软雅黑", 8, "bold"), bg="#F8FAFC", fg="#334155").pack(side="left")
        tk.Button(sh_top, text="全选", font=("微软雅黑", 8), bg="#FFFFFF", relief="flat",
                  padx=6, cursor="hand2", command=self.select_all_sheets).pack(side="left", padx=4)
        tk.Button(sh_top, text="清空", font=("微软雅黑", 8), bg="#FFFFFF", relief="flat",
                  padx=6, cursor="hand2", command=self.clear_all_sheets).pack(side="left", padx=2)

        self.sheet_checks_box = tk.Frame(self.sheet_frame, bg="#F8FAFC")
        self.sheet_checks_box.pack(fill="x", padx=6, pady=(1, 3))
        self.render_sheet_checkboxes(["(选择 Excel 后在此处勾选 Sheet)"])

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

        # 卡片 2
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
        r2.pack(fill="x", padx=12, pady=(2, 6))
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

        # 卡片 3
        self.card_db = tk.Frame(main_content, bg="#FFFFFF",
                                highlightbackground="#E2E8F0", highlightthickness=1)
        self.card_db.pack(fill="both", expand=True)
        c3_head = tk.Frame(self.card_db, bg="#FFFFFF")
        c3_head.pack(fill="x", padx=12, pady=(6, 4))

        c3_title_row = tk.Frame(c3_head, bg="#FFFFFF")
        c3_title_row.pack(fill="x")
        tk.Label(c3_title_row, text="3. 订单价格参考库矩阵",
                 font=font_title, bg="#FFFFFF", fg="#0F172A").pack(side="left")
        tk.Label(c3_title_row, text="(支持直接拖放参考库至此 · 按从上到下优先级穿透匹配)",
                 font=("微软雅黑", 8), bg="#FFFFFF", fg="#94A3B8").pack(side="left", padx=6)

        c3_btn_row = tk.Frame(c3_head, bg="#FFFFFF")
        c3_btn_row.pack(fill="x", pady=(3, 0))
        btn_kw = {"font": ("微软雅黑", 8), "bg": "#F8FAFC", "relief": "flat",
                  "highlightbackground": "#CBD5E1", "highlightthickness": 1,
                  "cursor": "hand2", "padx": 8}
        tk.Button(c3_btn_row, text="▼ 下移", command=self.move_down_db, **btn_kw).pack(side="right", padx=2)
        tk.Button(c3_btn_row, text="▲ 优先", command=self.move_up_db, **btn_kw).pack(side="right", padx=2)
        tk.Button(c3_btn_row, text="🗑️ 删除", command=self.delete_price_db, **btn_kw).pack(side="right", padx=2)
        tk.Button(c3_btn_row, text="+ 添加参考库", command=self.add_price_db, **btn_kw).pack(side="right", padx=2)

        body3 = tk.Frame(self.card_db, bg="#FFFFFF")
        body3.pack(fill="x", padx=12, pady=(0, 4))
        self.tree_dbs = ttk.Treeview(body3, columns=("name", "code_col", "price_col", "path"),
                                     show="headings", height=3, selectmode="browse")
        self.tree_dbs.heading("name", text="参考库文件名")
        self.tree_dbs.heading("code_col", text="识别料号列")
        self.tree_dbs.heading("price_col", text="识别价格列")
        self.tree_dbs.heading("path", text="文件所在本地路径")
        self.tree_dbs.column("name", width=200)
        self.tree_dbs.column("code_col", width=90, anchor="center")
        self.tree_dbs.column("price_col", width=90, anchor="center")
        self.tree_dbs.column("path", width=380)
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

        # 卡片 4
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

    # ================= 滚动同步（缓存宽高，消除撕裂） =================
    def _update_scrollregion(self):
        """只更新滚动区域（不碰内层 frame 宽度）"""
        try:
            bbox = self.main_canvas.bbox("all")
            if bbox:
                self.main_canvas.configure(scrollregion=bbox)
        except Exception:
            pass

    def _do_frame_sync(self):
        """内层 frame 内容变化时的回调（去抖后执行）"""
        self._sync_pending = False
        self._update_scrollregion()

    # 兼容别名（其它地方若调用 _do_sync，仍可用）
    def _do_sync(self):
        self._do_frame_sync()

    # ================= 拖放 =================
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
                _, _, _, auto_c, auto_p = fast_inspect_and_detect_excel(f, max_rows=25)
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
        self.root.after(0, self._on_bom_files_loaded, loaded, files)

    def _on_bom_files_loaded(self, loaded, files):
        self.bom_file_infos.update(loaded)
        first = files[0]
        info = loaded.get(first, {})
        order = info.get("sheet_order", [])
        if order:
            self.sheet_infos = info.get("sheets", {})
            self.render_sheet_checkboxes(order)
            self.label_status.config(text=f"已就绪: 待处理 {len(files)} 个文件")
            self.root.after(30, lambda: self._preview_sheet(order[0]))
        else:
            self.sheet_infos = {}
            self.render_sheet_checkboxes(["(选择 Excel 后在此处勾选 Sheet)"])
            self._hide_manual_bom_preview()
            self.label_status.config(text=f"已就绪: 待处理 {len(files)} 个文件")

    def render_sheet_checkboxes(self, sheet_names):
        for w in self.sheet_checks_box.winfo_children():
            w.destroy()
        self.sheet_checkbox_vars.clear()
        self.sheet_ui_widgets.clear()

        placeholder = sheet_names and sheet_names[0].startswith("(")
        if placeholder:
            var = tk.BooleanVar(value=False)
            self.sheet_checkbox_vars[sheet_names[0]] = var
            tk.Checkbutton(self.sheet_checks_box, text=sheet_names[0], variable=var,
                           bg="#F8FAFC", activebackground="#F8FAFC",
                           font=("微软雅黑", 8), state="disabled").grid(
                row=0, column=0, padx=6, pady=2, sticky="w")
            return

        col_cnt = 0
        row_cnt = 0
        for idx, sh in enumerate(sheet_names):
            cell = tk.Frame(self.sheet_checks_box, bg="#F8FAFC")
            cell.grid(row=row_cnt, column=col_cnt, padx=2, pady=1, sticky="w")
            var = tk.BooleanVar(value=(idx == 0))
            self.sheet_checkbox_vars[sh] = var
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
            if col_cnt >= 4:
                col_cnt = 0
                row_cnt += 1

    def _on_sheet_check_click(self, sheet_name):
        var = self.sheet_checkbox_vars.get(sheet_name)
        if var and var.get():
            self._preview_sheet(sheet_name)

    def _preview_sheet(self, sheet_name):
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
            tree = self.manual_preview_tree
            for c in tree.get_children():
                tree.delete(c)
            tree["columns"] = col_letters
            for let in col_letters:
                tree.heading(let, text=f"{let} 列")
                tree.column(let, width=95, anchor="center")
            for row in raw_rows:
                row_display = [str(val) if val is not None else "" for val in row]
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
            self.log(f"[映射] [{cur or '?'}] 料号={c_let or '-'} 单价={p_let or '-'} 金额={a_let or '-'}")
        except Exception as e:
            self.log(f"[映射] 更新失败：{e}")

    def select_all_sheets(self):
        for var in self.sheet_checkbox_vars.values():
            var.set(True)

    def clear_all_sheets(self):
        for var in self.sheet_checkbox_vars.values():
            var.set(False)

    def get_selected_sheet_names(self):
        return [sh for sh, var in self.sheet_checkbox_vars.items()
                if var.get() and not sh.startswith("(")]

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
                self.var_usd_rate.get().strip())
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
        for c in self.tree_preview.get_children():
            self.tree_preview.delete(c)
        self.tree_preview["columns"] = []

    def on_db_selected(self, event):
        selected = self.tree_dbs.selection()
        if not selected:
            return
        idx = int(selected[0])
        item_data = self.price_db_list[idx]
        file_path = item_data.get("path", "")
        col_letters, raw_rows, dropdown_options, auto_c, auto_p = \
            fast_inspect_and_detect_excel(file_path, max_rows=25)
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
        self.clear_preview()
        if not col_letters or not raw_rows:
            return
        self.tree_preview["columns"] = col_letters
        for let in col_letters:
            self.tree_preview.heading(let, text=f"{let} 列")
            self.tree_preview.column(let, width=95, anchor="center")
        for row in raw_rows:
            row_display = [str(val) if val is not None else "" for val in row]
            self.tree_preview.insert("", "end", values=row_display)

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
                _, _, _, auto_c, auto_p = fast_inspect_and_detect_excel(f, max_rows=25)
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
        self.log("=" * 50)
        self.log(f"[开始] 核算任务启动：{len(self.selected_files)} 个文件")
        self.log(f"       输出目录：{output_dir}")
        self.log("=" * 50)
        threading.Thread(target=self._worker_process,
                         args=(output_dir, file_infos_snapshot), daemon=True).start()

    def _worker_process(self, output_dir, file_infos):
        try:
            usd_rate = float(self.var_usd_rate.get().strip())
        except ValueError:
            usd_rate = 7.20

        user_selected_sheets = self.get_selected_sheet_names()

        self.root.after(0, lambda: self.btn_run.config(
            state="disabled", bg="#94A3B8", text="正在处理中..."))
        self.root.after(0, lambda: self.label_status.config(
            text="正在加载各订单价格参考库并折算汇率..."))
        self.log(f"[参数] 汇率 USD/CNY={usd_rate}")
        self.log(f"[参数] 核算 sheet："
                 f"{'、'.join(user_selected_sheets) if user_selected_sheets else '默认第 1 个'}")

        multi_dbs = []
        if self.price_db_list:
            self.log(f"[参考库] 正在加载 {len(self.price_db_list)} 个参考库 ...")
            multi_dbs = load_multi_price_dicts(self.price_db_list, usd_rate=usd_rate)
            for db in multi_dbs:
                self.log(f"  · {db['name']}：{len(db['map'])} 条价格记录")
        else:
            self.log("[参考库] 未配置参考库")

        total = len(self.selected_files)
        self.root.after(0, lambda: self.progress.config(maximum=total, value=0))

        success_list = []
        error_list = []

        for idx, file_path in enumerate(self.selected_files, 1):
            file_name = os.path.basename(file_path)
            self.root.after(0, self._update_ui_progress, idx, total, file_name)
            self.log(f"[{idx}/{total}] 处理：{file_name}")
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
                process_excel_auto(file_path, output_path, user_selected_sheets,
                                   multi_dbs, sheet_col_map)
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

        self.root.after(0, self._on_finish, success_list, error_list,
                        output_dir, multi_dbs, user_selected_sheets, usd_rate)

    def _update_ui_progress(self, idx, total, file_name):
        self.label_status.config(text=f"正在处理 ({idx}/{total}): {file_name}")
        self.label_percent.config(text=f"{int((idx / total) * 100)}%")
        self.progress["value"] = idx

    def _on_finish(self, success_list, error_list, output_dir,
                   multi_dbs, user_selected_sheets, usd_rate):
        self.btn_run.config(state="normal", bg="#0284C7", text="▶  开始成本核算")
        self.label_status.config(text="处理完成！")
        self.log("=" * 50)
        self.log(f"[结束] 成功 {len(success_list)} 个 / 失败 {len(error_list)} 个")
        for e in error_list[:10]:
            self.log(f"  ！{e}")
        self.log("=" * 50)

        db_summary = "、".join([f"{db['name']}({len(db['map'])}条)" for db in multi_dbs]) if multi_dbs else "无"
        sheets_info = "、".join(user_selected_sheets) if user_selected_sheets else "默认第1个Sheet"

        if not error_list:
            ans = messagebox.askyesno(
                "处理成功",
                f"🎉 全部处理完成！\n\n共成功核算: {len(success_list)} 个文件\n"
                f"核算工作表: {sheets_info}\n"
                f"采用 USD 汇率: {usd_rate}\n"
                f"生效参考库: {db_summary}\n\n是否立即打开结果保存文件夹？")
            if ans:
                self.open_output_dir()
        else:
            err_msg = "\n".join(error_list[:8])
            if len(error_list) > 8:
                err_msg += f"\n... 等共 {len(error_list)} 个错误"
            messagebox.showerror(
                "处理结果 (存在失败)",
                f"成功: {len(success_list)} 个\n失败: {len(error_list)} 个\n\n【失败详情】:\n{err_msg}")


# ================= 入口 =================
if __name__ == "__main__":
    if HAS_TKDND:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
    app = ModernCostCleanerApp(root)
    root.mainloop()