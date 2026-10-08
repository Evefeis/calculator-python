import os
import sys
import json
import ctypes
import warnings
import threading
import subprocess
import tkinter as tk
from decimal import Decimal, ROUND_HALF_UP
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl.styles import PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ================= 1. 开启 Windows 原生高清 DPI 缩放 =================
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

# ================= 2. 路径与配置持久化 =================
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_FILE = os.path.join(BASE_DIR, "cleaner_config.json")


def load_config():
    default_config = {
        "last_input_dir": r"D:\工作\成本核算-脚本版\原始数据",
        "last_output_dir": r"D:\工作\成本核算-脚本版\核算后数据",
        "keep_all_prices": False,
        "keep_lowest_price": False
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return {**default_config, **json.load(f)}
        except Exception:
            return default_config
    return default_config


def save_config(input_dir, output_dir, keep_all_prices=None, keep_lowest_price=None):
    try:
        config = load_config()
        config["last_input_dir"] = input_dir
        config["last_output_dir"] = output_dir
        if keep_all_prices is None:
            keep_all_prices = config.get("keep_all_prices", False)
        config["keep_all_prices"] = bool(keep_all_prices)
        if keep_lowest_price is None:
            keep_lowest_price = config.get("keep_lowest_price", False)
        config["keep_lowest_price"] = bool(keep_lowest_price)
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=4)
    except Exception:
        pass


def open_folder_dialog(folder):
    """在系统文件管理器中打开指定文件夹（Windows 用资源管理器，macOS 用访达）。"""
    folder = os.path.abspath(folder)
    if not os.path.isdir(folder):
        messagebox.showwarning("提示", f"文件夹不存在，无法打开：\n{folder}")
        return False
    try:
        if os.name == "nt":
            os.startfile(folder)  # 仅 Windows 可用
        elif sys.platform == "darwin":
            subprocess.Popen(["open", folder])
        else:
            subprocess.Popen(["xdg-open", folder])
        return True
    except Exception as e:
        messagebox.showwarning("提示", f"无法打开目标文件夹：\n{e}")
        return False


def ask_open_output_folder(folder):
    """核算完成后询问是否打开目标文件夹；用户选择"是"则打开。"""
    if messagebox.askyesno(
        "核算完成",
        f"是否打开目标文件夹？\n\n{folder}",
        default=messagebox.YES,
    ):
        open_folder_dialog(folder)


def get_display_width(text: str) -> int:
    width = 0
    for char in str(text):
        if ord(char) > 127:
            width += 2
        else:
            width += 1
    return width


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
                        w = get_display_width(line)
                        if w > max_len:
                            max_len = w
        adjusted_width = max(max_len + 3, 10)
        ws.column_dimensions[col_letter].width = min(adjusted_width, 60)

    for row_idx in range(1, ws.max_row + 1):
        if row_idx == 1:
            ws.row_dimensions[row_idx].height = 26
        else:
            ws.row_dimensions[row_idx].height = 22


def is_invalid_part_code(code_val) -> bool:
    """编码过滤规则：4 开头或 '-' 前超过 7 位"""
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
    """判断是否为电芯物料（名称含电芯或编码为电芯专用段）"""
    name_str = str(name_val or "").strip()
    code_str = str(code_val or "").strip()
    if "电芯" in name_str:
        return True
    if code_str.startswith("4CACL"):
        return True
    return False


def get_subordinate_rows(start_row, max_row, level_map):
    """
    根据 BOM 展开级别查找指定行的所有下级子物料行号。
    如果 start_row 级别为 L，向后连续所有级别 > L 的行为其下级；直到 <= L 时终止。
    """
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


def has_value(p_val, a_val) -> bool:
    """判断单价 / 金额单元格是否算作“有取值”"""
    p_str = str(p_val).strip() if p_val is not None else ""
    a_str = str(a_val).strip() if a_val is not None else ""
    return (p_str not in ("", "0", "0.0", "0.00")) or (a_str not in ("", "0", "0.0", "0.00"))


def parse_number(val):
    """把单元格的值解析成 float；解析不出来返回 None（空、文本、异常都返回 None）。"""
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
    """
    取一个数值“看起来”有几位小数（用于让价税合计的小数位与含税单价保持一致）。

    - 浮点按最短表示计数（15.0012 -> 4 位；45.0 -> 1 位）
    - 整数 -> 0 位；文本按小数点后的字符数计数；解析不出来的 -> 0 位
    """
    if value is None or isinstance(value, bool):
        return 0
    if isinstance(value, int):
        return 0
    if isinstance(value, float):
        s = repr(value)
        if "e" in s or "E" in s:      # 极小/极大值走科学计数法，用 Decimal 兜底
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
    """
    把乘积（价税合计）修约到与含税单价相同的小数位数。
    例：单价 1.2765（4 位）× 3 -> 3.8295 仍保留 4 位，不再被截成 3.83。

    单价的位数不足 min_decimals 位时按 min_decimals 位保留 —— 避免出现
    单价 45 × 数量 0.03 被修约到 1 位而算成 1.3 的失真。
    修约方式为四舍五入（Excel 口径），与 Python 内置 round 的银行家舍入不同。
    """
    nd = max(decimals_of(price_value), min_decimals)
    quant = Decimal(1).scaleb(-nd)
    return float(Decimal(repr(product)).quantize(quant, rounding=ROUND_HALF_UP))


def is_same_number(a, b) -> bool:
    """比较两个单元格的值是否“数值上相同”；数值转不成时退回字符串比较。"""
    na, nb = parse_number(a), parse_number(b)
    if na is not None and nb is not None:
        return abs(na - nb) < 1e-9
    return str(a if a is not None else "").strip() == str(b if b is not None else "").strip()


def select_retained_row(group, ws, price_col, amount_col, keep_lowest=False):
    """
    选出组内被取用的行号（None 表示整组都没取到价格）。

    keep_lowest=False —— 原规则：组内第一个“有取值”的行（标准优先，因为标准行排在组首）
    keep_lowest=True  —— 组内“有取值”的行里，取含税单价最低的一行
                         （价格相同取靠前的一行；含税单价不是正数的行排在有效价格之后，
                          若全组都没有正数含税单价，退回原规则取第一个有取值的行）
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


def clean_single_excel(file_path: str, output_path: str, keep_all_prices: bool = False,
                       keep_lowest: bool = False):
    """
    :param keep_all_prices: 是否保留所有含税单价
                            True  —— 含税单价列不做删减（整组均无取值者除外），
                                     价税合计只保留被取用行的数据；
                            False —— 含税单价与价税合计同步按规则清空（v1.1.4 行为）
    :param keep_lowest:     是否按最低价核算
                            True  —— 同一组的标准料与替代料中，取含税单价最低的一行作为取用行；
                            False —— 原规则：取组内第一个有价格的物料（标准优先）

    被取用行的价税合计（两种模式都生效）不再沿用原始数据的值，一律按公式重算：
        价税合计 = 含税单价 × 数量
    其中数量在该行被取用为替代料时，已先同步为同组标准料的数量。
    小数位与含税单价保持一致（单价 4 位小数 -> 金额同样 4 位；单价不足 2 位时按 2 位保留），
    四舍五入（Excel 口径）。
    仅当该行含税单价为正数、且数量列可解析出数值时才重算，否则保持原值。
    """
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active

    # 1. 清除图片
    if hasattr(ws, '_images'):
        ws._images.clear()

    # 2. 解除前 37 行合并
    merged_ranges = list(ws.merged_cells.ranges)
    for merged_cell in merged_ranges:
        if merged_cell.min_row <= 37:
            ws.unmerge_cells(str(merged_cell))

    # 3. 删除第 1 到 37 行
    ws.delete_rows(1, 37)

    # 4. 解除当前第 1 行（表头）的合并单元格
    header_merged = list(ws.merged_cells.ranges)
    for merged_cell in header_merged:
        if merged_cell.min_row == 1:
            ws.unmerge_cells(str(merged_cell))

    # 5. 【按表头名称动态删除列】：精准删除“标准用量”，保留“实际用量”
    # 需删除的目标表头列表
    target_delete_headers = [
        "标准用量", "基本用量",
        "子项项次", "类型", "成品编码", "替代类型",
        "是否生效", "失效日期", "采购时间", "币种",
        "未税单价", "平均含税单价", "平均未税单价",
        "平均未税合计", "平均单价选取时间"
    ]

    # 获取当前表头（第 1 行）所有列名
    current_header = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]

    # 匹配需删除的列索引
    cols_to_delete = []
    for col_idx, col_name in enumerate(current_header, 1):
        # 确保不会误伤“实际用量”
        if "实际用量" in col_name or "实际耗用" in col_name:
            continue

        # 匹配需删除表头名称
        if col_name in target_delete_headers:
            cols_to_delete.append(col_idx)

    # 逆序删除列，避免索引错位
    for col_idx in sorted(cols_to_delete, reverse=True):
        ws.delete_cols(col_idx, 1)

    # 6. 定位删列后的新表头列索引
    header = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]

    try:
        type_col = header.index("子项类型") + 1
        price_col = header.index("含税单价") + 1
        amount_col = header.index("价税合计") + 1
    except ValueError:
        raise ValueError(f"未在第 1 行表头中找到'子项类型'、'含税单价'或'价税合计'。当前识别表头: {header}")

    # 定位料品编码
    code_col = 3
    for kw in ["料品编码", "子项编码", "物料编码", "物料代码", "料号"]:
        if kw in header:
            code_col = header.index(kw) + 1
            break

    # 定位料品名称
    name_col = 5
    for kw in ["料品名称", "子项名称", "物料名称", "品名"]:
        if kw in header:
            name_col = header.index(kw) + 1
            break

    # 定位展开级别
    level_col = 2
    for kw in ["展开级别", "层级", "级别", "BOM层级"]:
        if kw in header:
            level_col = header.index(kw) + 1
            break

    # 定位数量列（【v1.1.5 修正】取替代料价格时，替代的数量要与同组标准料对齐）
    qty_col = None
    for kw in ["实际用量", "实际耗用", "用量", "数量"]:
        if kw in header:
            qty_col = header.index(kw) + 1
            break

    max_row = ws.max_row
    if max_row < 2:
        raise ValueError("表格数据行为空")

    # 构建层级映射字典 {row_index: int_level}
    level_map = {}
    for r in range(2, max_row + 1):
        lvl_val = ws.cell(row=r, column=level_col).value
        parsed_lvl = None
        if lvl_val is not None:
            raw_str = str(lvl_val).strip()
            digits = "".join(filter(str.isdigit, raw_str))
            if digits:
                parsed_lvl = int(digits)
        level_map[r] = parsed_lvl if parsed_lvl is not None else 999

    # 7. 分组识别：以“标准”开始，后续连续的“替代”归为同一组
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

    # 8. 判定各组取用规则并收集未取用替代物料
    discarded_substitute_rows = []

    for group in groups:
        # 组内取用行：默认取首个有价格数据的行；勾选“按最低价核算”时取含税单价最低的一行
        retained_row = select_retained_row(group, ws, price_col, amount_col, keep_lowest)

        # 收集未取用的替代料行
        for r in group:
            t_val = str(ws.cell(row=r, column=type_col).value or "").strip()
            if t_val == "替代" and r != retained_row:
                discarded_substitute_rows.append(r)

    # 9. 收集需要清空价格/金额的行集合（含穿透下级）
    rows_to_clear = set()

    # 9.1 规则：未取用的替代料本身 + 其所有下级子物料全部去除
    for dis_r in discarded_substitute_rows:
        rows_to_clear.add(dis_r)
        sub_rows = get_subordinate_rows(dis_r, max_row, level_map)
        rows_to_clear.update(sub_rows)

    # 9.2 规则：明确定义的电芯物料本身 + 其所有下级子物料全部去除
    for r in range(2, max_row + 1):
        c_val = ws.cell(row=r, column=code_col).value
        n_val = ws.cell(row=r, column=name_col).value
        if is_battery_cell(c_val, n_val):
            rows_to_clear.add(r)
            sub_rows = get_subordinate_rows(r, max_row, level_map)
            rows_to_clear.update(sub_rows)

    # 9.3 规则：4开头且下级物料编码不是数字开头的，下级需要删除；否则（如电池模组）下级不删除
    for r in range(2, max_row + 1):
        code_str = str(ws.cell(row=r, column=code_col).value or "").strip()
        if code_str.startswith('4'):
            sub_rows = get_subordinate_rows(r, max_row, level_map)
            if sub_rows:
                p_lvl = level_map.get(r, 0)
                direct_children = [sr for sr in sub_rows if level_map.get(sr) == p_lvl + 1]
                target_check_rows = direct_children if direct_children else [sub_rows[0]]

                has_non_digit_child = False
                for cr in target_check_rows:
                    child_code = str(ws.cell(row=cr, column=code_col).value or "").strip()
                    if child_code and not child_code[0].isdigit():
                        has_non_digit_child = True
                        break

                if has_non_digit_child:
                    rows_to_clear.update(sub_rows)

    # 9.4 规则：4 开头或 '-' 前超过 7 位无效料号本身价格去除
    for r in range(2, max_row + 1):
        code_val = ws.cell(row=r, column=code_col).value
        if is_invalid_part_code(code_val):
            rows_to_clear.add(r)

    # 9.5 【v1.1.5 新增】勾选“保留所有含税单价”时，先备份含税单价原始值
    orig_price_values = {}
    if keep_all_prices:
        for r in range(2, max_row + 1):
            orig_price_values[r] = ws.cell(row=r, column=price_col).value

    # 执行穿透清空
    for r in rows_to_clear:
        ws.cell(row=r, column=price_col).value = None
        ws.cell(row=r, column=amount_col).value = None

    # 10. 高亮与组内清理
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    orange_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

    group_has_value = []  # 各组最终是否有取值（用于“保留含税单价”模式下的判定）

    for group in groups:
        standard_rows = [r for r in group if str(ws.cell(row=r, column=type_col).value or "").strip() == "标准"]

        # 核对该组实际保留价格的物料（此时上面已清空，判定的是“清空后仍留在表里的值”）
        actual_retained_row = select_retained_row(group, ws, price_col, amount_col, keep_lowest)

        group_has_value.append(actual_retained_row is not None)

        # 清空同组非保留行价格（保留含税单价模式下不动含税单价）
        for r in group:
            if r != actual_retained_row:
                if not keep_all_prices:
                    ws.cell(row=r, column=price_col).value = None
                ws.cell(row=r, column=amount_col).value = None

        if actual_retained_row is not None:
            # 取用替代行数据：替代行及同组标准行标黄
            retained_type = str(ws.cell(row=actual_retained_row, column=type_col).value or "").strip()
            if retained_type != "标准":
                # 【v1.1.5 修正】取的是替代料的价格时，替代料的数量必须与同组标准料一致
                if qty_col is not None and standard_rows:
                    std_qty = ws.cell(row=standard_rows[0], column=qty_col).value
                    if std_qty is not None and str(std_qty).strip() != "":
                        sub_qty = ws.cell(row=actual_retained_row, column=qty_col).value
                        if not is_same_number(sub_qty, std_qty):
                            ws.cell(row=actual_retained_row, column=qty_col).value = std_qty

                if not is_invalid_part_code(ws.cell(row=actual_retained_row, column=code_col).value):
                    if not keep_all_prices:
                        ws.cell(row=actual_retained_row, column=price_col).fill = yellow_fill
                    ws.cell(row=actual_retained_row, column=amount_col).fill = yellow_fill
                for s_row in standard_rows:
                    if not is_invalid_part_code(ws.cell(row=s_row, column=code_col).value):
                        if not keep_all_prices:
                            ws.cell(row=s_row, column=price_col).fill = yellow_fill
                        ws.cell(row=s_row, column=amount_col).fill = yellow_fill
        else:
            # 整组均无有效数据：被穿透清空的下级跳过标橙
            for s_row in standard_rows:
                if s_row in rows_to_clear:
                    continue
                code_val = ws.cell(row=s_row, column=code_col).value
                if not is_invalid_part_code(code_val):
                    ws.cell(row=s_row, column=price_col).fill = orange_fill
                    ws.cell(row=s_row, column=amount_col).fill = orange_fill

    # 10.5 【v1.1.5 新增】保留所有含税单价：还原含税单价原始值
    #      例外：整组均无取值的组（标准料及其替代料都没取到价格），该组内行含税单价同样不保留
    if keep_all_prices:
        clear_price_rows = set()
        for g_idx, group in enumerate(groups):
            if not group_has_value[g_idx]:
                clear_price_rows.update(group)

        for r in range(2, max_row + 1):
            if r in clear_price_rows:
                ws.cell(row=r, column=price_col).value = None
            else:
                ws.cell(row=r, column=price_col).value = orig_price_values.get(r)

    # 10.8 【v1.1.5 修正】最终保留下来的价税合计一律按公式重算：含税单价 × 数量
    #      —— 不再沿用原始数据里的价税合计（原值可能与单价、数量对不上）。
    #      小数位规则：与含税单价保持一致（单价 4 位 -> 金额也是 4 位），
    #                  单价的位数不足 2 位时按 2 位保留；四舍五入（Excel 口径）。
    #      数量说明：该行若因取用替代料而被改写，此时已是同组标准料的数量。
    #      跳过条件（保持原值不动）：本行没有保留价税合计；含税单价缺失或不是正数；
    #                                数量列缺失或解析不出数值。
    if qty_col is not None:
        for r in range(2, max_row + 1):
            a_val = ws.cell(row=r, column=amount_col).value
            if a_val is None or str(a_val).strip() == "":
                continue
            price_cell = ws.cell(row=r, column=price_col).value
            price_num = parse_number(price_cell)
            if price_num is None or price_num <= 0:
                continue
            qty_num = parse_number(ws.cell(row=r, column=qty_col).value)
            if qty_num is None:
                continue
            ws.cell(row=r, column=amount_col).value = round_like_price(price_num * qty_num, price_cell)

    # 11. 尾行合计公式与列宽适配
    sum_row = max_row + 1
    amount_col_letter = get_column_letter(amount_col)
    ws.cell(row=sum_row, column=type_col).value = "合计"
    ws.cell(row=sum_row, column=amount_col).value = f"=SUM({amount_col_letter}2:{amount_col_letter}{max_row})"

    auto_fit_sheet(ws)
    wb.save(output_path)


# ================= 3. 高清现代扁平 UI 界面 =================
class ModernCostCleanerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("成本核算 v1.1.5")
        self.root.configure(bg="#F4F6F9")

        self.config = load_config()
        self.selected_files = []

        self.setup_styles()
        self.create_widgets()
        self.refresh_option_hint()
        self.center_window()

    def center_window(self):
        self.root.update_idletasks()
        w = 640
        h = max(self.root.winfo_reqheight(), 460)
        x = (self.root.winfo_screenwidth() // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    def setup_styles(self):
        self.style = ttk.Style()
        self.style.theme_use("clam")
        self.style.configure(
            "Custom.Horizontal.TProgressbar",
            troughcolor="#E5E9F2",
            background="#0066CC",
            bordercolor="#E5E9F2",
            lightcolor="#0066CC",
            darkcolor="#0066CC",
            thickness=8
        )

    def create_widgets(self):
        font_title = ("微软雅黑", 10, "bold")
        font_text = ("微软雅黑", 9)
        font_btn = ("微软雅黑", 9)

        card1 = tk.Frame(self.root, bg="#FFFFFF", highlightbackground="#E2E8F0", highlightthickness=1)
        card1.pack(fill="x", padx=20, pady=(18, 10))

        tk.Label(card1, text="1. 原始数据选择", font=font_title, bg="#FFFFFF", fg="#1E293B").pack(anchor="w", padx=14,
                                                                                                  pady=(10, 6))

        row1 = tk.Frame(card1, bg="#FFFFFF")
        row1.pack(fill="x", padx=14, pady=(0, 12))

        self.var_input_text = tk.StringVar(value="尚未选择文件 (支持按住 Ctrl 多选)")
        self.entry_input = tk.Entry(
            row1, textvariable=self.var_input_text, state="readonly",
            font=font_text, bg="#F8FAFC", fg="#64748B", relief="flat", highlightbackground="#CBD5E1",
            highlightthickness=1
        )
        self.entry_input.pack(side="left", fill="x", expand=True, ipady=4, padx=(0, 10))

        btn_select_file = tk.Button(
            row1, text="浏览文件...", font=font_btn, bg="#F1F5F9", fg="#0F172A",
            activebackground="#E2E8F0", relief="flat", highlightbackground="#CBD5E1", highlightthickness=1,
            cursor="hand2", padx=12, command=self.choose_files
        )
        btn_select_file.pack(side="right")

        card2 = tk.Frame(self.root, bg="#FFFFFF", highlightbackground="#E2E8F0", highlightthickness=1)
        card2.pack(fill="x", padx=20, pady=5)

        tk.Label(card2, text="2. 保存位置选择", font=font_title, bg="#FFFFFF", fg="#1E293B").pack(anchor="w", padx=14,
                                                                                                  pady=(10, 6))

        row2 = tk.Frame(card2, bg="#FFFFFF")
        row2.pack(fill="x", padx=14, pady=(0, 12))

        self.var_output_dir = tk.StringVar(value=self.config.get("last_output_dir", ""))
        self.entry_output = tk.Entry(
            row2, textvariable=self.var_output_dir, font=font_text,
            bg="#F8FAFC", fg="#1E293B", relief="flat", highlightbackground="#CBD5E1", highlightthickness=1
        )
        self.entry_output.pack(side="left", fill="x", expand=True, ipady=4, padx=(0, 10))

        btn_select_dir = tk.Button(
            row2, text="选择文件夹...", font=font_btn, bg="#F1F5F9", fg="#0F172A",
            activebackground="#E2E8F0", relief="flat", highlightbackground="#CBD5E1", highlightthickness=1,
            cursor="hand2", padx=12, command=self.choose_output_dir
        )
        btn_select_dir.pack(side="right")

        # ---- v1.1.5 新增：处理选项 ----
        card3 = tk.Frame(self.root, bg="#FFFFFF", highlightbackground="#E2E8F0", highlightthickness=1)
        card3.pack(fill="x", padx=20, pady=5)

        tk.Label(card3, text="3. 处理选项", font=font_title, bg="#FFFFFF", fg="#1E293B").pack(anchor="w", padx=14,
                                                                                              pady=(10, 4))

        chk_row = tk.Frame(card3, bg="#FFFFFF")
        chk_row.pack(fill="x", padx=12, pady=(0, 2))

        self.var_keep_all_prices = tk.BooleanVar(value=bool(self.config.get("keep_all_prices", False)))
        self.chk_keep_prices = tk.Checkbutton(
            chk_row, text="保留所有含税单价", variable=self.var_keep_all_prices,
            font=font_text, bg="#FFFFFF", fg="#0F172A",
            activebackground="#FFFFFF", activeforeground="#0F172A",
            selectcolor="#FFFFFF", anchor="w", cursor="hand2",
            padx=0, command=self.on_toggle_options
        )
        self.chk_keep_prices.pack(side="left")

        # ---- v1.1.5 新增：按最低价核算 ----
        self.var_keep_lowest = tk.BooleanVar(value=bool(self.config.get("keep_lowest_price", False)))
        self.chk_keep_lowest = tk.Checkbutton(
            chk_row, text="按最低价核算", variable=self.var_keep_lowest,
            font=font_text, bg="#FFFFFF", fg="#0F172A",
            activebackground="#FFFFFF", activeforeground="#0F172A",
            selectcolor="#FFFFFF", anchor="w", cursor="hand2",
            padx=0, command=self.on_toggle_options
        )
        self.chk_keep_lowest.pack(side="left", padx=(26, 0))

        self.label_option_hint = tk.Label(
            card3, text="", font=("微软雅黑", 8), bg="#FFFFFF", fg="#64748B",
            justify="left", anchor="w", wraplength=560
        )
        self.label_option_hint.pack(anchor="w", padx=14, pady=(0, 10))

        progress_box = tk.Frame(self.root, bg="#F4F6F9")
        progress_box.pack(fill="x", padx=20, pady=(10, 6))

        status_row = tk.Frame(progress_box, bg="#F4F6F9")
        status_row.pack(fill="x", pady=(0, 4))

        self.label_status = tk.Label(status_row, text="准备就绪", font=font_text, bg="#F4F6F9", fg="#64748B")
        self.label_status.pack(side="left")

        self.label_percent = tk.Label(status_row, text="0%", font=font_text, bg="#F4F6F9", fg="#64748B")
        self.label_percent.pack(side="right")

        self.progress = ttk.Progressbar(progress_box, orient="horizontal", mode="determinate",
                                        style="Custom.Horizontal.TProgressbar")
        self.progress.pack(fill="x")

        self.btn_run = tk.Button(
            self.root, text="开始", command=self.run_process,
            bg="#0066CC", fg="#FFFFFF", activebackground="#0052A3", activeforeground="#FFFFFF",
            font=("微软雅黑", 11, "bold"), relief="flat", cursor="hand2"
        )
        self.btn_run.pack(fill="x", padx=20, pady=(8, 15), ipady=8)

    def refresh_option_hint(self):
        parts = []
        if self.var_keep_all_prices.get():
            parts.append("【保留所有含税单价】含税单价列不做删减（保留原始单价）；价税合计只保留被取用行的数据。"
                         "例外：若某组的标准料及其替代料都没有取到价格，该组含税单价同样不保留。")
        if self.var_keep_lowest.get():
            parts.append("【按最低价核算】同一组的标准料与替代料放在一起比价，取含税单价最低的一行作为取用行"
                         "（价格相同取靠前的一行）；未取用的替代料及其下级价格照旧清空。"
                         "取到替代料的价格时，该替代料的数量会自动对齐同组标准料的数量。")
        tail = "被取用行的价税合计 = 含税单价 × 数量（取到替代料时数量已对齐同组标准料）；" \
               "金额的小数位与含税单价保持一致。"
        if parts:
            parts.append(tail)
            self.label_option_hint.config(text="\n".join(parts), fg="#0066CC")
        else:
            self.label_option_hint.config(
                text="未启用（默认）：含税单价与价税合计同步按规则取用组内首个有价格的物料（标准优先）；"
                     "未被取用的物料两列均清空。" + tail,
                fg="#64748B"
            )

    def on_toggle_options(self):
        self.refresh_option_hint()
        keep_prices = bool(self.var_keep_all_prices.get())
        keep_lowest = bool(self.var_keep_lowest.get())
        self.config["keep_all_prices"] = keep_prices
        self.config["keep_lowest_price"] = keep_lowest
        save_config(self.config.get("last_input_dir", ""), self.var_output_dir.get().strip(),
                    keep_prices, keep_lowest)

    # 兼容旧调用名
    def on_toggle_keep_prices(self):
        self.on_toggle_options()

    def choose_files(self):
        initial_dir = self.config.get("last_input_dir", "")
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")

        files = filedialog.askopenfilenames(
            title="选择原始 Excel 文件（支持多选）",
            initialdir=initial_dir,
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        if files:
            self.selected_files = list(files)
            self.config["last_input_dir"] = os.path.dirname(files[0])
            self.var_input_text.set(
                f"已选中 {len(files)} 个文件 (目录: {os.path.basename(self.config['last_input_dir'])})")
            self.label_status.config(text=f"已就绪: 待处理 {len(files)} 个文件")
            save_config(self.config["last_input_dir"], self.var_output_dir.get().strip(),
                        self.var_keep_all_prices.get(), self.var_keep_lowest.get())

    def choose_output_dir(self):
        initial_dir = self.var_output_dir.get().strip()
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")

        folder = filedialog.askdirectory(title="选择保存位置文件夹", initialdir=initial_dir)
        if folder:
            self.var_output_dir.set(folder)
            self.config["last_output_dir"] = folder
            save_config(self.config.get("last_input_dir", ""), folder,
                        self.var_keep_all_prices.get(), self.var_keep_lowest.get())

    def run_process(self):
        if not self.selected_files:
            messagebox.showwarning("提示", "请先选择需要清洗的原始 Excel 文件！")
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

        keep_all_prices = bool(self.var_keep_all_prices.get())
        keep_lowest = bool(self.var_keep_lowest.get())
        self.config["keep_all_prices"] = keep_all_prices
        self.config["keep_lowest_price"] = keep_lowest
        save_config(self.config.get("last_input_dir", ""), output_dir, keep_all_prices, keep_lowest)
        threading.Thread(target=self._worker_process, args=(output_dir, keep_all_prices, keep_lowest),
                         daemon=True).start()

    def _worker_process(self, output_dir, keep_all_prices, keep_lowest=False):
        self.root.after(0, lambda: self.btn_run.config(state="disabled", bg="#94A3B8", text="处理中..."))
        total = len(self.selected_files)
        self.root.after(0, lambda: self.progress.config(maximum=total, value=0))

        success_list = []
        error_list = []

        for idx, file_path in enumerate(self.selected_files, 1):
            file_name = os.path.basename(file_path)
            self.root.after(0, self._update_ui_progress, idx, total, file_name)

            output_path = os.path.join(output_dir, file_name)
            try:
                clean_single_excel(file_path, output_path, keep_all_prices, keep_lowest)
                success_list.append(file_name)
            except PermissionError:
                error_list.append(f"【{file_name}】: 文件被 Excel/WPS 打开占用，请关闭后重试。")
            except Exception as e:
                error_list.append(f"【{file_name}】: {str(e)}")

        self.root.after(0, self._on_finish, success_list, error_list, output_dir)

    def _update_ui_progress(self, idx, total, file_name):
        self.label_status.config(text=f"正在处理 ({idx}/{total}): {file_name}")
        self.label_percent.config(text=f"{int((idx / total) * 100)}%")
        self.progress["value"] = idx

    def _on_finish(self, success_list, error_list, output_dir):
        self.btn_run.config(state="normal", bg="#0066CC", text="开始")
        self.label_status.config(text="处理完成！")

        if not error_list:
            messagebox.showinfo(
                "处理成功",
                f"🎉 全部处理完成！\n\n共成功处理: {len(success_list)} 个文件\n保存位置: {output_dir}"
            )
        else:
            err_msg = "\n".join(error_list[:8])
            if len(error_list) > 8:
                err_msg += f"\n... 等共 {len(error_list)} 个错误"
            messagebox.showerror(
                "处理结果 (存在失败)",
                f"成功: {len(success_list)} 个\n失败: {len(error_list)} 个\n\n【失败详情】:\n{err_msg}"
            )

        # 【v1.1.5 新增】只要有文件核算成功，就询问是否打开目标文件夹
        if success_list:
            ask_open_output_folder(output_dir)


if __name__ == "__main__":
    root = tk.Tk()
    app = ModernCostCleanerApp(root)
    root.mainloop()
