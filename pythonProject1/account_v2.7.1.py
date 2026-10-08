import os
import sys
import re
import json
import ctypes
import warnings
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl.styles import PatternFill, Alignment, Font
from openpyxl.utils import get_column_letter

# ================= 1. Windows 原生高清 DPI 感知 =================
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

# ================= 2. 内嵌企业物料编码规则库 =================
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
    val_str = str(val).strip()
    if not val_str:
        return None

    fmt_str = str(num_format or "").upper()
    is_usd = ("USD" in val_str.upper()) or ("$" in val_str) or ("USD" in fmt_str) or ("$" in fmt_str)

    cleaned = (val_str.upper().replace("CNY", "")
               .replace("USD", "")
               .replace("RMB", "")
               .replace("$", "")
               .replace("¥", "")
               .replace(",", "")
               .strip())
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


# ================= 3. 毫秒级单流数据提取 =================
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

        max_cols = max(len(r) for r in raw_rows)
        col_letters = [get_column_letter(i) for i in range(1, max_cols + 1)]
        padded_rows = [r + [None] * (max_cols - len(r)) for r in raw_rows]

        keywords = ["料", "编码", "价", "单价", "数量", "规格", "名称", "单位", "订单", "供应商", "税", "金额", "单据"]
        actual_h_idx = 0
        max_h_score = -1
        for r_i, r_data in enumerate(padded_rows[:min(5, len(padded_rows))]):
            score = sum(1 for v in r_data if v and any(k in str(v) for k in keywords))
            if score > max_h_score:
                max_h_score = score
                actual_h_idx = r_i

        header_row = padded_rows[actual_h_idx]
        sample_row = padded_rows[actual_h_idx + 1] if len(padded_rows) > actual_h_idx + 1 else [None] * max_cols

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
            for r_data in padded_rows[actual_h_idx + 1:]:
                if is_corporate_material_code(r_data[c_i]):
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
            ("最终价(原币)", 100),
            ("采购订单行最终价(原币)", 100),
            ("最终价", 90),
            ("原币含税单价", 85),
            ("含税单价", 80),
            ("原币单价", 70),
            ("采购单价", 65),
            ("单价", 50),
        ]

        price_scores = {}
        r1_row = padded_rows[0]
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
                        if parse_price_with_currency_and_format(c_obj.value, c_obj.number_format) is not None:
                            num_cnt += 1
                if num_cnt > 0:
                    price_scores[c_i] = base_pts + (num_cnt * 10)

        detected_price_let = ""
        if price_scores:
            best_p_idx = max(price_scores.items(), key=lambda x: x[1])[0]
            detected_price_let = col_letters[best_p_idx]

        preview_rows = padded_rows[actual_h_idx: actual_h_idx + 8]
        return col_letters, preview_rows, dropdown_options, detected_code_let, detected_price_let
    except Exception as e:
        print(f"快速解析失败: {e}")
        return [], [], [], "", ""
    finally:
        if wb:
            try:
                wb.close()
            except Exception:
                pass


# ================= 4. 路径与持久化配置 =================
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_FILE = os.path.join(BASE_DIR, "cleaner_config.json")


def load_config():
    default_config = {
        "last_bom_input_dir": r"D:\工作\成本核算-脚本版\原始数据",
        "last_price_db_dir": r"D:\工作\采购请购单",
        "last_output_dir": r"D:\工作\成本核算-脚本版\核算后数据",
        "usd_exchange_rate": "7.20",
        "price_db_list": [],
        "manual_code_col": "",
        "manual_price_col": "",
        "manual_amount_col": ""
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
                if "last_input_dir" in saved and "last_bom_input_dir" not in saved:
                    saved["last_bom_input_dir"] = saved["last_input_dir"]
                return {**default_config, **saved}
        except Exception:
            return default_config
    return default_config


def save_config(bom_dir, price_dir, output_dir, price_db_list, usd_rate, manual_cols=None):
    try:
        config = {
            "last_bom_input_dir": bom_dir,
            "last_price_db_dir": price_dir,
            "last_output_dir": output_dir,
            "usd_exchange_rate": usd_rate,
            "price_db_list": price_db_list
        }
        if manual_cols:
            config.update(manual_cols)
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=4)
    except Exception:
        pass


def parse_col_letter(option_str: str) -> str:
    if not option_str:
        return ""
    s = str(option_str).strip()
    if s.startswith("[") and "]" in s:
        return s[1:s.index("]")].strip().upper()
    parts = s.replace("列", " ").split()
    return parts[0].upper() if parts else ""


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
                        c_price.value,
                        num_format=c_price.number_format,
                        usd_rate=usd_rate
                    )
                    if p_val is not None:
                        if code not in p_map or (p_map[code] == 0 and p_val > 0):
                            p_map[code] = p_val

            loaded_dbs.append({"name": os.path.basename(path), "map": p_map})
        except Exception as e:
            print(f"加载价格库失败: {e}")
        finally:
            if wb:
                try:
                    wb.close()
                except Exception:
                    pass
    return loaded_dbs


# ================= 5. 业务规则判定与清洗 =================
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
    if parent_level is None:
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
                    lines = val_str.split("\n")
                    for line in lines:
                        w = sum(2 if ord(c) > 127 else 1 for c in str(line))
                        if w > max_len:
                            max_len = w
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 60)

    for row_idx in range(1, ws.max_row + 1):
        ws.row_dimensions[row_idx].height = 26 if row_idx == 1 else 22


def clean_sheet_system_bom(ws, multi_dbs):
    if hasattr(ws, '_images'):
        ws._images.clear()

    merged_ranges = list(ws.merged_cells.ranges)
    for merged_cell in merged_ranges:
        if merged_cell.min_row <= 37:
            ws.unmerge_cells(str(merged_cell))

    ws.delete_rows(1, 37)

    cols_to_delete_letters = ['B', 'C', 'E', 'J', 'M', 'N', 'P', 'Q', 'R', 'T', 'V', 'W', 'X', 'Y']
    col_indexes = sorted([openpyxl.utils.column_index_from_string(col) for col in cols_to_delete_letters], reverse=True)

    header_merged = list(ws.merged_cells.ranges)
    for merged_cell in header_merged:
        if merged_cell.min_row == 1:
            ws.unmerge_cells(str(merged_cell))

    for col_idx in col_indexes:
        ws.delete_cols(col_idx, 1)

    header = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
    type_col = header.index("子项类型") + 1 if "子项类型" in header else 2
    price_col = header.index("含税单价") + 1 if "含税单价" in header else None
    amount_col = header.index("价税合计") + 1 if "价税合计" in header else None

    max_c = ws.max_column
    if not price_col:
        max_c += 1
        price_col = max_c
        ws.cell(row=1, column=price_col).value = "含税单价"
    if not amount_col:
        max_c += 1
        amount_col = max_c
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

    level_col = 2
    for kw in ["展开级别", "层级", "级别"]:
        if kw in header:
            level_col = header.index(kw) + 1
            break

    usage_col = None
    for kw in ["标准用量", "用量", "基本用量", "单位用量"]:
        if kw in header:
            usage_col = header.index(kw) + 1
            break

    max_row = ws.max_row
    if max_row < 2:
        return

    level_map = {}
    for r in range(2, max_row + 1):
        lvl_val = ws.cell(row=r, column=level_col).value
        try:
            level_map[r] = int(str(lvl_val).strip())
        except (ValueError, TypeError):
            level_map[r] = 999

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
            if (p_val is not None and str(p_val).strip() != "") or (a_val is not None and str(a_val).strip() != ""):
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
        code_val = ws.cell(row=r, column=code_col).value
        if is_invalid_part_code(code_val):
            rows_to_clear.add(r)

    for r in rows_to_clear:
        ws.cell(row=r, column=price_col).value = None
        ws.cell(row=r, column=amount_col).value = None

    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    orange_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

    for group in groups:
        standard_rows = [r for r in group if str(ws.cell(row=r, column=type_col).value or "").strip() == "标准"]
        actual_retained_row = None
        for r in group:
            p_val = ws.cell(row=r, column=price_col).value
            a_val = ws.cell(row=r, column=amount_col).value
            if (p_val is not None and str(p_val).strip() != "") or (a_val is not None and str(a_val).strip() != ""):
                actual_retained_row = r
                break

        for r in group:
            if r != actual_retained_row:
                ws.cell(row=r, column=price_col).value = None
                ws.cell(row=r, column=amount_col).value = None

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
                code_val = str(ws.cell(row=s_row, column=code_col).value or "").strip()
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
                    usage_val = ws.cell(row=s_row, column=usage_col).value if usage_col else 1
                    try:
                        qty = float(usage_val)
                        ws.cell(row=s_row, column=amount_col).value = round(found_price * qty, 4)
                    except (ValueError, TypeError):
                        ws.cell(row=s_row, column=amount_col).value = found_price
                else:
                    ws.cell(row=s_row, column=price_col).fill = orange_fill
                    ws.cell(row=s_row, column=amount_col).fill = orange_fill

    sum_row = max_row + 1
    amount_col_letter = get_column_letter(amount_col)
    ws.cell(row=sum_row, column=type_col).value = "合计"
    ws.cell(row=sum_row, column=amount_col).value = f"=SUM({amount_col_letter}2:{amount_col_letter}{max_row})"
    auto_fit_sheet(ws)


def clean_sheet_manual_bom(ws, multi_dbs, manual_col_cfg):
    actual_header_row = find_actual_header_row(ws, max_scan_rows=5)
    header = [str(ws.cell(row=actual_header_row, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
    max_row = ws.max_row
    if max_row <= actual_header_row:
        return

    code_col = None
    if manual_col_cfg and manual_col_cfg.get("code_let"):
        c_let = manual_col_cfg["code_let"]
        code_col = openpyxl.utils.column_index_from_string(c_let)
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

    price_col = None
    if manual_col_cfg and manual_col_cfg.get("price_let"):
        p_let = manual_col_cfg["price_let"]
        price_col = openpyxl.utils.column_index_from_string(p_let)
    if not price_col:
        for idx, h in enumerate(header, start=1):
            if any(k in h for k in ["含税单价", "原币含税单价", "单价", "单价值", "价格", "最终价"]):
                price_col = idx
                break

    amount_col = None
    if manual_col_cfg and manual_col_cfg.get("amount_let"):
        a_let = manual_col_cfg["amount_let"]
        amount_col = openpyxl.utils.column_index_from_string(a_let)
    if not amount_col:
        for idx, h in enumerate(header, start=1):
            if any(k in h for k in ["价税合计", "原币价税合计", "金额", "总金额", "总价"]):
                amount_col = idx
                break

    max_c = ws.max_column
    if not price_col:
        max_c += 1
        price_col = max_c
        cell_p = ws.cell(row=actual_header_row, column=price_col, value="含税单价")
        cell_p.font = Font(bold=True)
        cell_p.alignment = Alignment(horizontal="center", vertical="center")

    if not amount_col:
        max_c += 1
        amount_col = max_c
        cell_a = ws.cell(row=actual_header_row, column=amount_col, value="价税合计")
        cell_a.font = Font(bold=True)
        cell_a.alignment = Alignment(horizontal="center", vertical="center")

    usage_col = None
    for idx, h in enumerate(header, start=1):
        if any(k in h for k in ["用量", "数量", "标准用量", "用量/台", "基本用量", "单位用量"]):
            usage_col = idx
            break

    orange_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

    for r in range(actual_header_row + 1, max_row + 1):
        code_val = str(ws.cell(row=r, column=code_col).value or "").strip()
        if not code_val:
            continue

        if is_invalid_part_code(code_val):
            continue

        existing_p = ws.cell(row=r, column=price_col).value
        existing_a = ws.cell(row=r, column=amount_col).value

        has_original_price = False
        if existing_p is not None and str(existing_p).strip() != "":
            try:
                if float(existing_p) > 0:
                    has_original_price = True
            except ValueError:
                has_original_price = True

        if has_original_price:
            if existing_a is None or str(existing_a).strip() == "":
                usage_val = ws.cell(row=r, column=usage_col).value if usage_col else 1
                try:
                    ws.cell(row=r, column=amount_col).value = round(float(existing_p) * float(usage_val), 4)
                except (ValueError, TypeError):
                    pass
            continue

        found_price = None
        if multi_dbs:
            for db in multi_dbs:
                price_map = db.get("map", {})
                if code_val in price_map:
                    found_price = price_map[code_val]
                    break

        if found_price is not None:
            ws.cell(row=r, column=price_col).value = found_price
            usage_val = ws.cell(row=r, column=usage_col).value if usage_col else 1
            try:
                qty = float(usage_val)
                ws.cell(row=r, column=amount_col).value = round(found_price * qty, 4)
            except (ValueError, TypeError):
                ws.cell(row=r, column=amount_col).value = found_price
        else:
            ws.cell(row=r, column=price_col).fill = orange_fill
            ws.cell(row=r, column=amount_col).fill = orange_fill

    sum_row = max_row + 1
    amount_col_letter = get_column_letter(amount_col)
    ws.cell(row=sum_row, column=code_col).value = "合计"
    ws.cell(row=sum_row,
            column=amount_col).value = f"=SUM({amount_col_letter}{actual_header_row + 1}:{amount_col_letter}{max_row})"
    auto_fit_sheet(ws)


def process_excel_auto(file_path: str, output_path: str, selected_sheets: list = None, multi_dbs: list = None,
                       manual_col_cfg: dict = None):
    wb = openpyxl.load_workbook(file_path)
    all_sheetnames = wb.sheetnames

    target_sheets = [s for s in selected_sheets if s in all_sheetnames] if selected_sheets else [all_sheetnames[0]]

    for s_name in target_sheets:
        ws = wb[s_name]
        is_system_bom = False
        if ws.max_row >= 38:
            r1_texts = [str(cell.value or "").strip() for cell in ws[1]]
            r38_texts = [str(cell.value or "").strip() for cell in ws[38]]
            if ("子项类型" in r38_texts) and ("子项类型" not in r1_texts):
                is_system_bom = True

        if is_system_bom:
            clean_sheet_system_bom(ws, multi_dbs)
        else:
            clean_sheet_manual_bom(ws, multi_dbs, manual_col_cfg)

    wb.save(output_path)


# ================= 6. 现代云盘风格桌面 UI (Quark Cloud Inspired) =================
class ModernCostCleanerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("派能科技 · BOM 成本核算工作台 (v2.7.1)")
        self.root.geometry("1060x860")
        self.root.minsize(980, 720)
        self.root.configure(bg="#F8FAFC")
        self.center_window()

        self.config = load_config()
        self.selected_files = []
        self.price_db_list = self.config.get("price_db_list", [])
        self.sheet_checkbox_vars = {}
        self.logo_img = None

        self.setup_styles()
        self.create_layout()
        self.refresh_db_tree()

    def center_window(self):
        self.root.update_idletasks()
        w = 1060
        h = 860
        x = (self.root.winfo_screenwidth() // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    def setup_styles(self):
        self.style = ttk.Style()
        self.style.theme_use("clam")
        self.style.configure(
            "Custom.Horizontal.TProgressbar",
            troughcolor="#E2E8F0",
            background="#0284C7",
            thickness=6
        )
        self.style.configure(
            "Treeview",
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            font=("微软雅黑", 8),
            rowheight=22
        )
        self.style.configure("Treeview.Heading", font=("微软雅黑", 8, "bold"), background="#F1F5F9")

    def create_layout(self):
        font_title = ("微软雅黑", 10, "bold")
        font_text = ("微软雅黑", 9)
        font_btn = ("微软雅黑", 9)

        # ================= 1. 左侧轻量极简侧边栏 (Sidebar) =================
        sidebar = tk.Frame(self.root, bg="#FFFFFF", width=74, highlightbackground="#E2E8F0", highlightthickness=1)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        # 品牌专属微型图标
        lbl_sb_logo = tk.Label(sidebar, text="⚡", font=("Segoe UI Emoji", 20), bg="#FFFFFF", fg="#0284C7")
        lbl_sb_logo.pack(pady=(16, 20))

        # 侧边栏导航按钮项
        nav_items = [
            ("📁\n首页", True),
            ("🔄\n核算", False),
            ("🗄️\n价格库", False),
            ("⚙️\n设置", False)
        ]
        for text, is_active in nav_items:
            bg_c = "#EFF6FF" if is_active else "#FFFFFF"
            fg_c = "#0284C7" if is_active else "#64748B"
            btn_nav = tk.Label(sidebar, text=text, font=("微软雅黑", 8, "bold" if is_active else "normal"), bg=bg_c,
                               fg=fg_c, pady=10, cursor="hand2")
            btn_nav.pack(fill="x", padx=6, pady=4)

        # 侧边栏底部头像/企业标签
        lbl_brand_bottom = tk.Label(sidebar, text="PYLON\nTECH", font=("Arial", 7, "bold"), bg="#FFFFFF", fg="#94A3B8")
        lbl_brand_bottom.pack(side="bottom", pady=16)

        # ================= 2. 右侧主体容器 =================
        right_container = tk.Frame(self.root, bg="#F8FAFC")
        right_container.pack(side="right", fill="both", expand=True)

        # 顶部轻质搜索/标题栏 (Top Bar)
        top_bar = tk.Frame(right_container, bg="#FFFFFF", height=54, highlightbackground="#E2E8F0",
                           highlightthickness=1)
        top_bar.pack(fill="x", side="top")
        top_bar.pack_propagate(False)

        # 尝试加载 LOGO
        logo_loaded = False
        possible_logos = [
            os.path.join(BASE_DIR, "派能科技LOGO英文彩横.png"),
            os.path.join(BASE_DIR, "pylontech_logo.png"),
            os.path.join(BASE_DIR, "logo.png")
        ]
        for p in possible_logos:
            if os.path.exists(p):
                try:
                    self.logo_img = tk.PhotoImage(file=p)
                    if self.logo_img.height() > 32:
                        factor = max(1, self.logo_img.height() // 32)
                        self.logo_img = self.logo_img.subsample(factor, factor)
                    lbl_logo = tk.Label(top_bar, image=self.logo_img, bg="#FFFFFF")
                    lbl_logo.pack(side="left", padx=(16, 12), pady=11)
                    logo_loaded = True
                    break
                except Exception:
                    pass

        if not logo_loaded:
            tk.Label(top_bar, text="PYLONTECH", font=("Arial", 13, "bold"), bg="#FFFFFF", fg="#0F172A").pack(
                side="left", padx=(16, 10))

        tk.Label(top_bar, text="|  BOM 智能成本核算工作台", font=("微软雅黑", 10, "bold"), bg="#FFFFFF",
                 fg="#1E293B").pack(side="left")

        # 模拟现代云盘的顶部搜索胶囊框与状态标签
        search_pill = tk.Frame(top_bar, bg="#F1F5F9", padx=12, pady=4, highlightbackground="#E2E8F0",
                               highlightthickness=1)
        search_pill.pack(side="left", padx=30)
        tk.Label(search_pill, text="🔍  自动识别标准 BOM 与手工 BOM (全架构解析)", font=("微软雅黑", 8), bg="#F1F5F9",
                 fg="#64748B").pack()

        tk.Label(top_bar, text="● 企业版 v2.7.1", font=("微软雅黑", 8, "bold"), bg="#EFF6FF", fg="#0284C7", padx=8,
                 pady=3).pack(side="right", padx=16)

        # ================= 3. 底部操作栏 (常驻且不遮挡) =================
        bottom_dock = tk.Frame(right_container, bg="#FFFFFF", height=70, highlightbackground="#E2E8F0",
                               highlightthickness=1)
        bottom_dock.pack(side="bottom", fill="x")
        bottom_dock.pack_propagate(False)

        b_content = tk.Frame(bottom_dock, bg="#FFFFFF")
        b_content.pack(fill="both", expand=True, padx=20, pady=10)

        # 左侧状态与进度
        left_status = tk.Frame(b_content, bg="#FFFFFF")
        left_status.pack(side="left", fill="both", expand=True, padx=(0, 20))

        s_labels = tk.Frame(left_status, bg="#FFFFFF")
        s_labels.pack(fill="x", pady=(0, 3))
        self.label_status = tk.Label(s_labels, text="准备就绪", font=font_text, bg="#FFFFFF", fg="#64748B")
        self.label_status.pack(side="left")
        self.label_percent = tk.Label(s_labels, text="0%", font=font_text, bg="#FFFFFF", fg="#0284C7")
        self.label_percent.pack(side="right")

        self.progress = ttk.Progressbar(left_status, orient="horizontal", mode="determinate",
                                        style="Custom.Horizontal.TProgressbar")
        self.progress.pack(fill="x")

        # 右侧操作按钮群
        self.btn_run = tk.Button(
            b_content, text="▶  开始成本核算", command=self.run_process,
            bg="#0284C7", fg="#FFFFFF", activebackground="#0369A1", activeforeground="#FFFFFF",
            font=("微软雅黑", 10, "bold"), relief="flat", cursor="hand2", padx=24
        )
        self.btn_run.pack(side="right", fill="y", ipady=2)

        # ================= 4. 中部卡片仪表区 (类似夸克网盘模块分布) =================
        dashboard = tk.Frame(right_container, bg="#F8FAFC")
        dashboard.pack(fill="both", expand=True, padx=16, pady=12)

        # 上半部：双分栏卡片（左：BOM 任务中心，右：配置与参数仪表）
        top_half = tk.Frame(dashboard, bg="#F8FAFC")
        top_half.pack(fill="x", pady=(0, 8))

        # --- 卡片 1: BOM 任务中心 (夸克“最近文件/传输”风格) ---
        card_bom = tk.Frame(top_half, bg="#FFFFFF", highlightbackground="#E2E8F0", highlightthickness=1)
        card_bom.pack(side="left", fill="both", expand=True, padx=(0, 5))

        c1_head = tk.Frame(card_bom, bg="#FFFFFF")
        c1_head.pack(fill="x", padx=12, pady=(8, 4))
        tk.Label(c1_head, text="1. 待核算 BOM 任务中心", font=font_title, bg="#FFFFFF", fg="#0F172A").pack(side="left")
        tk.Label(c1_head, text="支持单选 / 批量多选", font=("微软雅黑", 8), bg="#FFFFFF", fg="#94A3B8").pack(
            side="right")

        r1 = tk.Frame(card_bom, bg="#FFFFFF")
        r1.pack(fill="x", padx=12, pady=(0, 4))
        self.var_input_text = tk.StringVar(value="尚未选择文件 (点击右侧浏览导入)")
        self.entry_input = tk.Entry(r1, textvariable=self.var_input_text, state="readonly", font=font_text,
                                    bg="#F8FAFC", fg="#64748B", relief="flat", highlightbackground="#E2E8F0",
                                    highlightthickness=1)
        self.entry_input.pack(side="left", fill="x", expand=True, ipady=4, padx=(0, 8))
        tk.Button(r1, text="📁 浏览文件...", font=font_btn, bg="#F1F5F9", relief="flat", highlightbackground="#CBD5E1",
                  highlightthickness=1, cursor="hand2", padx=10, command=self.choose_files).pack(side="right")

        # Sheet 选择栏
        self.sheet_frame = tk.Frame(card_bom, bg="#F8FAFC", highlightbackground="#E2E8F0", highlightthickness=1)
        self.sheet_frame.pack(fill="x", padx=12, pady=(2, 4))
        sh_top = tk.Frame(self.sheet_frame, bg="#F8FAFC")
        sh_top.pack(fill="x", padx=6, pady=(3, 1))
        tk.Label(sh_top, text="核算工作表 (Sheet):", font=("微软雅黑", 8, "bold"), bg="#F8FAFC", fg="#334155").pack(
            side="left")
        tk.Button(sh_top, text="全选", font=("微软雅黑", 8), bg="#FFFFFF", relief="flat", padx=6, cursor="hand2",
                  command=self.select_all_sheets).pack(side="left", padx=4)
        tk.Button(sh_top, text="清空", font=("微软雅黑", 8), bg="#FFFFFF", relief="flat", padx=6, cursor="hand2",
                  command=self.clear_all_sheets).pack(side="left", padx=2)
        tk.Label(sh_top, text="*默认只核算第 1 个", font=("微软雅黑", 8), bg="#F8FAFC", fg="#94A3B8").pack(side="right")

        self.sheet_checks_box = tk.Frame(self.sheet_frame, bg="#F8FAFC")
        self.sheet_checks_box.pack(fill="x", padx=6, pady=(1, 3))
        self.render_sheet_checkboxes(["(选择 Excel 后在此处勾选 Sheet)"])

        # 手工 BOM 列设置
        m_bar = tk.Frame(card_bom, bg="#FFFFFF")
        m_bar.pack(fill="x", padx=12, pady=(2, 8))
        tk.Label(m_bar, text="手工BOM列:", font=("微软雅黑", 8, "bold"), bg="#FFFFFF", fg="#475569").pack(side="left",
                                                                                                          padx=(0, 4))
        tk.Label(m_bar, text="料号列:", font=("微软雅黑", 8), bg="#FFFFFF", fg="#64748B").pack(side="left")
        self.var_m_code = tk.StringVar(value=self.config.get("manual_code_col", ""))
        tk.Entry(m_bar, textvariable=self.var_m_code, width=4, font=font_text, justify="center", bg="#F8FAFC",
                 highlightbackground="#E2E8F0", highlightthickness=1, relief="flat").pack(side="left", padx=(2, 6))

        tk.Label(m_bar, text="单价列:", font=("微软雅黑", 8), bg="#FFFFFF", fg="#64748B").pack(side="left")
        self.var_m_price = tk.StringVar(value=self.config.get("manual_price_col", ""))
        tk.Entry(m_bar, textvariable=self.var_m_price, width=4, font=font_text, justify="center", bg="#F8FAFC",
                 highlightbackground="#E2E8F0", highlightthickness=1, relief="flat").pack(side="left", padx=(2, 6))

        tk.Label(m_bar, text="金额列:", font=("微软雅黑", 8), bg="#FFFFFF", fg="#64748B").pack(side="left")
        self.var_m_amount = tk.StringVar(value=self.config.get("manual_amount_col", ""))
        tk.Entry(m_bar, textvariable=self.var_m_amount, width=4, font=font_text, justify="center", bg="#F8FAFC",
                 highlightbackground="#E2E8F0", highlightthickness=1, relief="flat").pack(side="left", padx=(2, 6))
        tk.Label(m_bar, text="*留空自动识别", font=("微软雅黑", 7), bg="#FFFFFF", fg="#94A3B8").pack(side="left",
                                                                                                     padx=4)

        # --- 卡片 2: 输出与全局设置 (夸克“网盘备份/快捷工具”风格) ---
        card_cfg = tk.Frame(top_half, bg="#FFFFFF", highlightbackground="#E2E8F0", highlightthickness=1, width=330)
        card_cfg.pack(side="right", fill="both", padx=(5, 0))
        card_cfg.pack_propagate(False)

        c2_head = tk.Frame(card_cfg, bg="#FFFFFF")
        c2_head.pack(fill="x", padx=12, pady=(8, 4))
        tk.Label(c2_head, text="2. 输出位置与汇率看板", font=font_title, bg="#FFFFFF", fg="#0F172A").pack(side="left")

        # 汇率卡片
        rate_box = tk.Frame(card_cfg, bg="#F0FDF4", highlightbackground="#BBF7D0", highlightthickness=1)
        rate_box.pack(fill="x", padx=12, pady=(2, 6))
        tk.Label(rate_box, text="💱 实时换算基准 (USD/CNY)", font=("微软雅黑", 8, "bold"), bg="#F0FDF4",
                 fg="#166534").pack(anchor="w", padx=8, pady=(4, 1))

        r_inner = tk.Frame(rate_box, bg="#F0FDF4")
        r_inner.pack(fill="x", padx=8, pady=(0, 4))
        tk.Label(r_inner, text="美元汇率:", font=("微软雅黑", 8), bg="#F0FDF4", fg="#15803D").pack(side="left")
        self.var_usd_rate = tk.StringVar(value=self.config.get("usd_exchange_rate", "7.20"))
        self.entry_rate = tk.Entry(r_inner, textvariable=self.var_usd_rate, width=6, font=("微软雅黑", 9, "bold"),
                                   justify="center", bg="#FFFFFF", relief="flat", highlightbackground="#86EFAC",
                                   highlightthickness=1)
        self.entry_rate.pack(side="left", padx=4)
        tk.Label(r_inner, text="元/美元", font=("微软雅黑", 8), bg="#F0FDF4", fg="#15803D").pack(side="left")

        # 输出目录选择
        tk.Label(card_cfg, text="输出保存目录:", font=("微软雅黑", 8, "bold"), bg="#FFFFFF", fg="#475569").pack(
            anchor="w", padx=12, pady=(2, 1))
        r2 = tk.Frame(card_cfg, bg="#FFFFFF")
        r2.pack(fill="x", padx=12, pady=(0, 8))
        self.var_output_dir = tk.StringVar(value=self.config.get("last_output_dir", ""))
        self.entry_output = tk.Entry(r2, textvariable=self.var_output_dir, font=("微软雅黑", 8), bg="#F8FAFC",
                                     fg="#1E293B", relief="flat", highlightbackground="#E2E8F0", highlightthickness=1)
        self.entry_output.pack(side="left", fill="x", expand=True, ipady=3, padx=(0, 6))
        tk.Button(r2, text="更改...", font=("微软雅黑", 8), bg="#F1F5F9", relief="flat", highlightbackground="#CBD5E1",
                  highlightthickness=1, cursor="hand2", padx=6, command=self.choose_output_dir).pack(side="right")

        # --- 下半部卡片：订单价格参考库与网格联动 (夸克“文件管理列表”风格) ---
        card_db = tk.Frame(dashboard, bg="#FFFFFF", highlightbackground="#E2E8F0", highlightthickness=1)
        card_db.pack(fill="both", expand=True)

        c3_head = tk.Frame(card_db, bg="#FFFFFF")
        c3_head.pack(fill="x", padx=12, pady=(8, 4))
        tk.Label(c3_head, text="3. 订单价格参考库矩阵 (多库协同补价)", font=font_title, bg="#FFFFFF",
                 fg="#0F172A").pack(side="left")
        tk.Label(c3_head, text="从上到下优先级穿透匹配 · 实时数据校验", font=("微软雅黑", 8), bg="#FFFFFF",
                 fg="#94A3B8").pack(side="left", padx=10)

        # 工具栏操作按钮组 (类似网格上方上传/新建按钮胶囊)
        btn_toolbar = tk.Frame(c3_head, bg="#FFFFFF")
        btn_toolbar.pack(side="right")
        btn_kw = {"font": ("微软雅黑", 8), "bg": "#F8FAFC", "relief": "flat", "highlightbackground": "#CBD5E1",
                  "highlightthickness": 1, "cursor": "hand2", "padx": 8}
        tk.Button(btn_toolbar, text="+ 添加参考库", command=self.add_price_db, **btn_kw).pack(side="left", padx=2)
        tk.Button(btn_toolbar, text="🗑️ 删除", command=self.delete_price_db, **btn_kw).pack(side="left", padx=2)
        tk.Button(btn_toolbar, text="▲ 优先", command=self.move_up_db, **btn_kw).pack(side="left", padx=2)
        tk.Button(btn_toolbar, text="▼ 下移", command=self.move_down_db, **btn_kw).pack(side="left", padx=2)

        # 价格库列表区
        body3 = tk.Frame(card_db, bg="#FFFFFF")
        body3.pack(fill="x", padx=12, pady=(0, 4))

        self.tree_dbs = ttk.Treeview(body3, columns=("name", "code_col", "price_col", "path"), show="headings",
                                     height=3, selectmode="browse")
        self.tree_dbs.heading("name", text="参考库文件名")
        self.tree_dbs.heading("code_col", text="识别料号列")
        self.tree_dbs.heading("price_col", text="识别价格列")
        self.tree_dbs.heading("path", text="文件所在本地路径")
        self.tree_dbs.column("name", width=180)
        self.tree_dbs.column("code_col", width=90, anchor="center")
        self.tree_dbs.column("price_col", width=90, anchor="center")
        self.tree_dbs.column("path", width=340)
        self.tree_dbs.pack(fill="x")
        self.tree_dbs.bind("<<TreeviewSelect>>", self.on_db_selected)

        # 列配置与微调胶囊条
        bar3 = tk.Frame(card_db, bg="#F8FAFC", highlightbackground="#E2E8F0", highlightthickness=1)
        bar3.pack(fill="x", padx=12, pady=(2, 4))
        tk.Label(bar3, text="选中文件映射微调:", font=("微软雅黑", 8, "bold"), bg="#F8FAFC", fg="#334155").pack(
            side="left", padx=(10, 4), pady=3)
        tk.Label(bar3, text="料号列:", font=("微软雅黑", 8), bg="#F8FAFC", fg="#64748B").pack(side="left")
        self.combo_code = ttk.Combobox(bar3, font=("微软雅黑", 8), state="readonly", width=22)
        self.combo_code.pack(side="left", padx=(2, 10))
        self.combo_code.bind("<<ComboboxSelected>>", self.on_col_dropdown_changed)

        tk.Label(bar3, text="价格列:", font=("微软雅黑", 8), bg="#F8FAFC", fg="#64748B").pack(side="left")
        self.combo_price = ttk.Combobox(bar3, font=("微软雅黑", 8), state="readonly", width=22)
        self.combo_price.pack(side="left", padx=(2, 6))
        self.combo_price.bind("<<ComboboxSelected>>", self.on_col_dropdown_changed)

        # 实时表格预览区
        prev_box = tk.Frame(card_db, bg="#FFFFFF")
        prev_box.pack(fill="both", expand=True, padx=12, pady=(1, 8))
        tk.Label(prev_box, text="▼ 表格样本数据透视 (对照校验列标与数据):", font=("微软雅黑", 8, "bold"), bg="#FFFFFF",
                 fg="#94A3B8").pack(anchor="w", pady=(0, 2))

        grid_frame = tk.Frame(prev_box)
        grid_frame.pack(fill="both", expand=True)

        scroll_y = ttk.Scrollbar(grid_frame, orient="vertical")
        scroll_x = ttk.Scrollbar(grid_frame, orient="horizontal")

        self.tree_preview = ttk.Treeview(grid_frame, show="headings", yscrollcommand=scroll_y.set,
                                         xscrollcommand=scroll_x.set, height=4)
        scroll_y.config(command=self.tree_preview.yview)
        scroll_x.config(command=self.tree_preview.xview)
        scroll_y.pack(side="right", fill="y")
        scroll_x.pack(side="bottom", fill="x")
        self.tree_preview.pack(side="left", fill="both", expand=True)

    def render_sheet_checkboxes(self, sheet_names):
        for w in self.sheet_checks_box.winfo_children():
            w.destroy()
        self.sheet_checkbox_vars.clear()

        col_cnt = 0
        row_cnt = 0
        for idx, sh in enumerate(sheet_names):
            var = tk.BooleanVar(value=(idx == 0 and not sh.startswith("(")))
            self.sheet_checkbox_vars[sh] = var
            chk = tk.Checkbutton(
                self.sheet_checks_box, text=sh, variable=var,
                bg="#F8FAFC", activebackground="#F8FAFC", font=("微软雅黑", 8)
            )
            chk.grid(row=row_cnt, column=col_cnt, padx=6, pady=2, sticky="w")
            col_cnt += 1
            if col_cnt >= 4:
                col_cnt = 0
                row_cnt += 1

    def select_all_sheets(self):
        for var in self.sheet_checkbox_vars.values():
            var.set(True)

    def clear_all_sheets(self):
        for var in self.sheet_checkbox_vars.values():
            var.set(False)

    def get_selected_sheet_names(self):
        return [sh for sh, var in self.sheet_checkbox_vars.items() if var.get() and not sh.startswith("(")]

    def choose_files(self):
        initial_dir = self.config.get("last_bom_input_dir", "")
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")
        files = filedialog.askopenfilenames(
            title="选择待核算 Excel 文件（支持多选）",
            initialdir=initial_dir,
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        if files:
            self.selected_files = list(files)
            self.config["last_bom_input_dir"] = os.path.dirname(files[0])
            self.var_input_text.set(
                f"已选中 {len(files)} 个文件 (目录: {os.path.basename(self.config['last_bom_input_dir'])})")
            self.label_status.config(text=f"已就绪: 待处理 {len(files)} 个文件")
            self.persist_settings()

            sheets = inspect_file_sheet_names(files[0])
            if sheets:
                self.render_sheet_checkboxes(sheets)

    def choose_output_dir(self):
        initial_dir = self.var_output_dir.get().strip()
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")
        folder = filedialog.askdirectory(title="选择保存位置文件夹", initialdir=initial_dir)
        if folder:
            self.var_output_dir.set(folder)
            self.config["last_output_dir"] = folder
            self.persist_settings()

    def persist_settings(self):
        manual_cols = {
            "manual_code_col": self.var_m_code.get().strip().upper(),
            "manual_price_col": self.var_m_price.get().strip().upper(),
            "manual_amount_col": self.var_m_amount.get().strip().upper()
        }
        save_config(
            self.config.get("last_bom_input_dir", ""),
            self.config.get("last_price_db_dir", ""),
            self.var_output_dir.get().strip(),
            self.price_db_list,
            self.var_usd_rate.get().strip(),
            manual_cols
        )

    def refresh_db_tree(self, select_idx=0):
        for item in self.tree_dbs.get_children():
            self.tree_dbs.delete(item)
        for idx, item in enumerate(self.price_db_list):
            name = os.path.basename(item.get("path", ""))
            c_col = item.get("code_col", "")
            p_col = item.get("price_col", "")
            path = item.get("path", "")
            self.tree_dbs.insert("", "end", iid=str(idx), values=(name, c_col, p_col, path))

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

        col_letters, raw_rows, dropdown_options, auto_c, auto_p = fast_inspect_and_detect_excel(file_path, max_rows=25)
        self.combo_code["values"] = dropdown_options
        self.combo_price["values"] = dropdown_options

        saved_c = item_data.get("code_col", "")
        saved_p = item_data.get("price_col", "")

        matched_c = next((opt for opt in dropdown_options if parse_col_letter(opt) == parse_col_letter(saved_c)), "")
        matched_p = next((opt for opt in dropdown_options if parse_col_letter(opt) == parse_col_letter(saved_p)), "")

        if not matched_c and auto_c:
            matched_c = next((opt for opt in dropdown_options if parse_col_letter(opt) == auto_c), "")
        if not matched_p and auto_p:
            matched_p = next((opt for opt in dropdown_options if parse_col_letter(opt) == auto_p), "")

        if not matched_c:
            matched_c = dropdown_options[min(5, len(dropdown_options) - 1)] if dropdown_options else ""
        if not matched_p:
            matched_p = dropdown_options[min(13, len(dropdown_options) - 1)] if dropdown_options else ""

        self.combo_code.set(matched_c)
        self.combo_price.set(matched_p)

        item_data["code_col"] = parse_col_letter(matched_c)
        item_data["price_col"] = parse_col_letter(matched_p)
        self.tree_dbs.item(selected[0], values=(
        os.path.basename(file_path), item_data["code_col"], item_data["price_col"], file_path))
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

        for r_idx, row in enumerate(raw_rows, start=1):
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
        self.tree_dbs.item(selected[0], values=(os.path.basename(file_path), code_let, price_let, file_path))
        self.persist_settings()

    def add_price_db(self):
        initial_dir = self.config.get("last_price_db_dir", "")
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")
        files = filedialog.askopenfilenames(
            title="选择价格参考库 Excel",
            initialdir=initial_dir,
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        if not files:
            return

        self.config["last_price_db_dir"] = os.path.dirname(files[0])
        for f in files:
            if any(item.get("path") == f for item in self.price_db_list):
                continue
            _, _, _, auto_c, auto_p = fast_inspect_and_detect_excel(f, max_rows=25)
            self.price_db_list.append({
                "path": f,
                "code_col": auto_c if auto_c else "E",
                "price_col": auto_p if auto_p else "N"
            })

        self.refresh_db_tree(select_idx=len(self.price_db_list) - 1)
        self.persist_settings()

    def delete_price_db(self):
        selected = self.tree_dbs.selection()
        if not selected:
            return
        idx = int(selected[0])
        del self.price_db_list[idx]
        self.refresh_db_tree(select_idx=max(0, idx - 1))
        self.persist_settings()

    def move_up_db(self):
        selected = self.tree_dbs.selection()
        if not selected:
            return
        idx = int(selected[0])
        if idx > 0:
            self.price_db_list[idx - 1], self.price_db_list[idx] = self.price_db_list[idx], self.price_db_list[idx - 1]
            self.refresh_db_tree(select_idx=idx - 1)
            self.persist_settings()

    def move_down_db(self):
        selected = self.tree_dbs.selection()
        if not selected:
            return
        idx = int(selected[0])
        if idx < len(self.price_db_list) - 1:
            self.price_db_list[idx + 1], self.price_db_list[idx] = self.price_db_list[idx], self.price_db_list[idx + 1]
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

        try:
            usd_rate = float(self.var_usd_rate.get().strip())
        except ValueError:
            usd_rate = 7.20

        self.persist_settings()

        manual_col_cfg = {
            "code_let": self.var_m_code.get().strip().upper(),
            "price_let": self.var_m_price.get().strip().upper(),
            "amount_let": self.var_m_amount.get().strip().upper()
        }

        user_selected_sheets = self.get_selected_sheet_names()

        multi_dbs = []
        if self.price_db_list:
            self.label_status.config(text="正在加载各订单价格参考库并折算汇率...")
            self.root.update()
            multi_dbs = load_multi_price_dicts(self.price_db_list, usd_rate=usd_rate)

        self.btn_run.config(state="disabled", bg="#94A3B8", text="正在处理中...")
        total = len(self.selected_files)
        self.progress["maximum"] = total

        success_list = []
        error_list = []

        for idx, file_path in enumerate(self.selected_files, 1):
            file_name = os.path.basename(file_path)
            self.label_status.config(text=f"正在处理 ({idx}/{total}): {file_name}")
            self.label_percent.config(text=f"{int((idx / total) * 100)}%")
            self.progress["value"] = idx
            self.root.update()

            output_path = os.path.join(output_dir, file_name)
            try:
                process_excel_auto(file_path, output_path, user_selected_sheets, multi_dbs, manual_col_cfg)
                success_list.append(file_name)
            except PermissionError:
                error_list.append(f"【{file_name}】: 文件被 Excel/WPS 打开占用，请关闭后重试。")
            except Exception as e:
                error_list.append(f"【{file_name}】: {str(e)}")

        self.btn_run.config(state="normal", bg="#0284C7", text="▶  开始成本核算")
        self.label_status.config(text="处理完成！")

        db_summary = "、".join([f"{db['name']}({len(db['map'])}条)" for db in multi_dbs]) if multi_dbs else "无"
        sheets_info = "、".join(user_selected_sheets) if user_selected_sheets else "默认第1个Sheet"

        if not error_list:
            messagebox.showinfo(
                "处理成功",
                f"🎉 全部处理完成！\n\n共成功核算: {len(success_list)} 个文件\n"
                f"核算工作表: {sheets_info}\n"
                f"采用 USD 汇率: {usd_rate}\n"
                f"保存位置: {output_dir}\n"
                f"生效参考库: {db_summary}"
            )
        else:
            err_msg = "\n".join(error_list[:8])
            if len(error_list) > 8:
                err_msg += f"\n... 等共 {len(error_list)} 个错误"
            messagebox.showerror(
                "处理结果 (存在失败)",
                f"成功: {len(success_list)} 个\n失败: {len(error_list)} 个\n\n【失败详情】:\n{err_msg}"
            )


if __name__ == "__main__":
    root = tk.Tk()
    app = ModernCostCleanerApp(root)
    root.mainloop()