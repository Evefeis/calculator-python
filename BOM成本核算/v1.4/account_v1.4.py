import os
import sys
import json
import ctypes
import warnings
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl.styles import PatternFill, Alignment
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

# ================= 2. 路径与持久化配置 =================
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_FILE = os.path.join(BASE_DIR, "cleaner_config.json")


def load_config():
    default_config = {
        "last_input_dir": r"D:\工作\成本核算-脚本版\原始数据",
        "last_output_dir": r"D:\工作\成本核算-脚本版\核算后数据",
        "price_db_list": []  # 格式: [{"path": "...", "code_col": "...", "price_col": "..."}]
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return {**default_config, **json.load(f)}
        except Exception:
            return default_config
    return default_config


def save_config(input_dir, output_dir, price_db_list):
    try:
        config = {
            "last_input_dir": input_dir,
            "last_output_dir": output_dir,
            "price_db_list": price_db_list
        }
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=4)
    except Exception:
        pass


def parse_col_index_from_option(option_str: str) -> int:
    if not option_str:
        return 0
    option_str = str(option_str).strip()
    if option_str.startswith("[") and "]" in option_str:
        letter = option_str[1:option_str.index("]")].strip().upper()
    else:
        letter = option_str.split()[0].upper()
    try:
        return openpyxl.utils.column_index_from_string(letter)
    except Exception:
        return 0


def inspect_excel_columns(excel_path: str):
    if not excel_path or not os.path.exists(excel_path):
        return []
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        ws = wb.active
        col_options = []
        for r in ws.iter_rows(min_row=1, max_row=1, values_only=True):
            for idx, val in enumerate(r, start=1):
                col_letter = get_column_letter(idx)
                header_name = str(val or f"第{col_letter}列").strip()
                col_options.append(f"[{col_letter}] {header_name}")
            break
        wb.close()
        return col_options
    except Exception:
        return []


def load_multi_price_dicts(db_config_list: list) -> list:
    """
    依次加载多个价格库，返回列表: [{'name': '...', 'map': {code: price}}, ...]
    """
    loaded_dbs = []
    for db in db_config_list:
        path = db.get("path", "").strip()
        code_str = db.get("code_col", "").strip()
        price_str = db.get("price_col", "").strip()

        if not path or not os.path.exists(path):
            continue

        c_idx = parse_col_index_from_option(code_str)
        p_idx = parse_col_index_from_option(price_str)
        if c_idx <= 0 or p_idx <= 0:
            continue

        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.active
            p_map = {}
            max_idx = max(c_idx - 1, p_idx - 1)

            for row in ws.iter_rows(min_row=2, values_only=True):
                if len(row) <= max_idx:
                    continue
                code_val = row[c_idx - 1]
                price_val = row[p_idx - 1]
                if code_val is not None and price_val is not None:
                    code = str(code_val).strip()
                    if not code:
                        continue
                    try:
                        p_val = float(price_val)
                        if code not in p_map or (p_map[code] == 0 and p_val > 0):
                            p_map[code] = p_val
                    except (ValueError, TypeError):
                        continue
            wb.close()
            loaded_dbs.append({
                "name": os.path.basename(path),
                "map": p_map
            })
        except Exception as e:
            print(f"读取价格库 {path} 失败: {e}")

    return loaded_dbs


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


def clean_single_excel(file_path: str, output_path: str, multi_dbs: list = None):
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active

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
    try:
        type_col = header.index("子项类型") + 1
        price_col = header.index("含税单价") + 1
        amount_col = header.index("价税合计") + 1
    except ValueError:
        raise ValueError(f"未在第 1 行找到'子项类型'、'含税单价'或'价税合计'。当前表头: {header}")

    code_col = 3
    for kw in ["料品编码", "子项编码", "物料编码", "物料代码", "料号"]:
        if kw in header:
            code_col = header.index(kw) + 1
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
        raise ValueError("表格数据行为空")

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
    green_fill = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")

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
            # 针对标橙物料，按顺序依次在多个价格库中检索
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
                            break  # 在优先级高的库中命中即停止

                if found_price is not None:
                    ws.cell(row=s_row, column=price_col).value = found_price
                    ws.cell(row=s_row, column=price_col).fill = green_fill

                    usage_val = ws.cell(row=s_row, column=usage_col).value if usage_col else 1
                    try:
                        qty = float(usage_val)
                        ws.cell(row=s_row, column=amount_col).value = round(found_price * qty, 4)
                    except (ValueError, TypeError):
                        ws.cell(row=s_row, column=amount_col).value = found_price
                    ws.cell(row=s_row, column=amount_col).fill = green_fill
                else:
                    ws.cell(row=s_row, column=price_col).fill = orange_fill
                    ws.cell(row=s_row, column=amount_col).fill = orange_fill

    sum_row = max_row + 1
    amount_col_letter = get_column_letter(amount_col)
    ws.cell(row=sum_row, column=type_col).value = "合计"
    ws.cell(row=sum_row, column=amount_col).value = f"=SUM({amount_col_letter}2:{amount_col_letter}{max_row})"

    auto_fit_sheet(ws)
    wb.save(output_path)


# ================= 3. 高清现代扁平多库选择 UI =================
class ModernCostCleanerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("成本核算")
        self.root.geometry("660x650")
        self.root.configure(bg="#F4F6F9")
        self.center_window()

        self.config = load_config()
        self.selected_files = []
        self.price_db_list = self.config.get("price_db_list", [])

        self.setup_styles()
        self.create_widgets()
        self.refresh_db_tree()

    def center_window(self):
        self.root.update_idletasks()
        w = 660
        h = 650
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
        self.style.configure(
            "Treeview",
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            font=("微软雅黑", 9),
            rowheight=24
        )
        self.style.configure("Treeview.Heading", font=("微软雅黑", 9, "bold"), background="#F1F5F9")

    def create_widgets(self):
        font_title = ("微软雅黑", 10, "bold")
        font_text = ("微软雅黑", 9)
        font_btn = ("微软雅黑", 9)

        # 1. 原始数据选择卡片
        card1 = tk.Frame(self.root, bg="#FFFFFF", highlightbackground="#E2E8F0", highlightthickness=1)
        card1.pack(fill="x", padx=20, pady=(10, 4))
        tk.Label(card1, text="1. 原始数据选择", font=font_title, bg="#FFFFFF", fg="#1E293B").pack(anchor="w", padx=12,
                                                                                                  pady=(6, 2))

        row1 = tk.Frame(card1, bg="#FFFFFF")
        row1.pack(fill="x", padx=12, pady=(0, 8))
        self.var_input_text = tk.StringVar(value="尚未选择文件 (支持多选)")
        self.entry_input = tk.Entry(row1, textvariable=self.var_input_text, state="readonly", font=font_text,
                                    bg="#F8FAFC", fg="#64748B", relief="flat", highlightbackground="#CBD5E1",
                                    highlightthickness=1)
        self.entry_input.pack(side="left", fill="x", expand=True, ipady=3, padx=(0, 8))
        tk.Button(row1, text="浏览文件...", font=font_btn, bg="#F1F5F9", relief="flat", highlightbackground="#CBD5E1",
                  highlightthickness=1, cursor="hand2", padx=10, command=self.choose_files).pack(side="right")

        # 2. 保存位置选择卡片
        card2 = tk.Frame(self.root, bg="#FFFFFF", highlightbackground="#E2E8F0", highlightthickness=1)
        card2.pack(fill="x", padx=20, pady=4)
        tk.Label(card2, text="2. 保存位置选择", font=font_title, bg="#FFFFFF", fg="#1E293B").pack(anchor="w", padx=12,
                                                                                                  pady=(6, 2))

        row2 = tk.Frame(card2, bg="#FFFFFF")
        row2.pack(fill="x", padx=12, pady=(0, 8))
        self.var_output_dir = tk.StringVar(value=self.config.get("last_output_dir", ""))
        self.entry_output = tk.Entry(row2, textvariable=self.var_output_dir, font=font_text, bg="#F8FAFC", fg="#1E293B",
                                     relief="flat", highlightbackground="#CBD5E1", highlightthickness=1)
        self.entry_output.pack(side="left", fill="x", expand=True, ipady=3, padx=(0, 8))
        tk.Button(row2, text="选择文件夹...", font=font_btn, bg="#F1F5F9", relief="flat", highlightbackground="#CBD5E1",
                  highlightthickness=1, cursor="hand2", padx=10, command=self.choose_output_dir).pack(side="right")

        # 3. 多价格参考库管理卡片
        card3 = tk.Frame(self.root, bg="#FFFFFF", highlightbackground="#E2E8F0", highlightthickness=1)
        card3.pack(fill="both", expand=True, padx=20, pady=4)

        top_c3 = tk.Frame(card3, bg="#FFFFFF")
        top_c3.pack(fill="x", padx=12, pady=(6, 4))
        tk.Label(top_c3, text="3. 订单价格参考库 (支持多个，按从上到下优先级依次补价)", font=font_title, bg="#FFFFFF",
                 fg="#1E293B").pack(side="left")

        # 列表与操作按钮
        body_c3 = tk.Frame(card3, bg="#FFFFFF")
        body_c3.pack(fill="both", expand=True, padx=12, pady=(0, 4))

        # 表格显示已添加的价格库
        cols = ("name", "code_col", "price_col", "path")
        self.tree = ttk.Treeview(body_c3, columns=cols, show="headings", height=4, selectmode="browse")
        self.tree.heading("name", text="参考库名称")
        self.tree.heading("code_col", text="料号对应列")
        self.tree.heading("price_col", text="价格对应列")
        self.tree.heading("path", text="文件完整路径")
        self.tree.column("name", width=140)
        self.tree.column("code_col", width=110)
        self.tree.column("price_col", width=110)
        self.tree.column("path", width=180)
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", self.on_tree_select)

        # 侧边按钮栏
        side_bar = tk.Frame(body_c3, bg="#FFFFFF")
        side_bar.pack(side="right", fill="y", padx=(8, 0))
        btn_kw = {"font": font_btn, "bg": "#F1F5F9", "relief": "flat", "highlightbackground": "#CBD5E1",
                  "highlightthickness": 1, "cursor": "hand2", "width": 10}
        tk.Button(side_bar, text="添加文件...", command=self.add_price_db, **btn_kw).pack(pady=2)
        tk.Button(side_bar, text="删除选中", command=self.delete_price_db, **btn_kw).pack(pady=2)
        tk.Button(side_bar, text="上移优先", command=self.move_up_db, **btn_kw).pack(pady=2)
        tk.Button(side_bar, text="下移", command=self.move_down_db, **btn_kw).pack(pady=2)

        # 底部列配置微调区
        self.config_box = tk.Frame(card3, bg="#F8FAFC", highlightbackground="#E2E8F0", highlightthickness=1)
        self.config_box.pack(fill="x", padx=12, pady=(4, 10))

        tk.Label(self.config_box, text="为选中参考库指定列:", font=("微软雅黑", 9, "bold"), bg="#F8FAFC",
                 fg="#475569").grid(row=0, column=0, padx=8, pady=6, sticky="w")

        tk.Label(self.config_box, text="料号列:", font=font_text, bg="#F8FAFC", fg="#334155").grid(row=0, column=1,
                                                                                                   padx=(6, 2), pady=6)
        self.combo_code = ttk.Combobox(self.config_box, font=font_text, state="readonly", width=16)
        self.combo_code.grid(row=0, column=2, padx=(0, 10), pady=6)
        self.combo_code.bind("<<ComboboxSelected>>", self.on_col_changed)

        tk.Label(self.config_box, text="价格列:", font=font_text, bg="#F8FAFC", fg="#334155").grid(row=0, column=3,
                                                                                                   padx=(6, 2), pady=6)
        self.combo_price = ttk.Combobox(self.config_box, font=font_text, state="readonly", width=16)
        self.combo_price.grid(row=0, column=4, padx=(0, 8), pady=6)
        self.combo_price.bind("<<ComboboxSelected>>", self.on_col_changed)

        # 4. 进度条与状态
        progress_box = tk.Frame(self.root, bg="#F4F6F9")
        progress_box.pack(fill="x", padx=20, pady=(4, 2))

        status_row = tk.Frame(progress_box, bg="#F4F6F9")
        status_row.pack(fill="x", pady=(0, 3))
        self.label_status = tk.Label(status_row, text="准备就绪", font=font_text, bg="#F4F6F9", fg="#64748B")
        self.label_status.pack(side="left")
        self.label_percent = tk.Label(status_row, text="0%", font=font_text, bg="#F4F6F9", fg="#64748B")
        self.label_percent.pack(side="right")

        self.progress = ttk.Progressbar(progress_box, orient="horizontal", mode="determinate",
                                        style="Custom.Horizontal.TProgressbar")
        self.progress.pack(fill="x")

        # 5. 开始按钮
        self.btn_run = tk.Button(
            self.root, text="开始", command=self.run_process,
            bg="#0066CC", fg="#FFFFFF", activebackground="#0052A3", activeforeground="#FFFFFF",
            font=("微软雅黑", 11, "bold"), relief="flat", cursor="hand2"
        )
        self.btn_run.pack(fill="x", padx=20, pady=(6, 10), ipady=7)

    def refresh_db_tree(self, selected_idx=0):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for idx, item in enumerate(self.price_db_list):
            name = os.path.basename(item.get("path", ""))
            c_col = item.get("code_col", "")
            p_col = item.get("price_col", "")
            path = item.get("path", "")
            node = self.tree.insert("", "end", iid=str(idx), values=(name, c_col, p_col, path))

        children = self.tree.get_children()
        if children:
            target_idx = max(0, min(selected_idx, len(children) - 1))
            self.tree.selection_set(children[target_idx])
            self.on_tree_select(None)
        else:
            self.combo_code["values"] = []
            self.combo_code.set("")
            self.combo_price["values"] = []
            self.combo_price.set("")

    def on_tree_select(self, event):
        selected = self.tree.selection()
        if not selected:
            return
        idx = int(selected[0])
        item_data = self.price_db_list[idx]
        file_path = item_data.get("path", "")
        cols = inspect_excel_columns(file_path)
        self.combo_code["values"] = cols
        self.combo_price["values"] = cols

        cur_code = item_data.get("code_col", "")
        cur_price = item_data.get("price_col", "")

        if cur_code in cols:
            self.combo_code.set(cur_code)
        else:
            # 智能初选料号
            def_code = next((c for c in cols if any(k in c for k in ["U9", "料号", "物料编码", "存货编号", "编码"])),
                            cols[0] if cols else "")
            self.combo_code.set(def_code)
            item_data["code_col"] = def_code

        if cur_price in cols:
            self.combo_price.set(cur_price)
        else:
            # 智能初选价格
            def_price = next((c for c in cols if any(k in c for k in ["含税单价", "原币含税", "单价", "价格"])),
                             cols[-1] if cols else "")
            self.combo_price.set(def_price)
            item_data["price_col"] = def_price

        self.tree.item(selected[0],
                       values=(os.path.basename(file_path), self.combo_code.get(), self.combo_price.get(), file_path))
        self.persist_settings()

    def on_col_changed(self, event):
        selected = self.tree.selection()
        if not selected:
            return
        idx = int(selected[0])
        self.price_db_list[idx]["code_col"] = self.combo_code.get()
        self.price_db_list[idx]["price_col"] = self.combo_price.get()
        file_path = self.price_db_list[idx]["path"]
        self.tree.item(selected[0],
                       values=(os.path.basename(file_path), self.combo_code.get(), self.combo_price.get(), file_path))
        self.persist_settings()

    def add_price_db(self):
        files = filedialog.askopenfilenames(
            title="选择一个或多个价格参考库 Excel",
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        if not files:
            return

        for f in files:
            # 避免重复加入
            if any(item.get("path") == f for item in self.price_db_list):
                continue
            cols = inspect_excel_columns(f)
            def_c = next((c for c in cols if any(k in c for k in ["U9", "料号", "物料编码", "存货编号", "编码"])),
                         cols[min(8, len(cols) - 1)] if cols else "")
            def_p = next((c for c in cols if any(k in c for k in ["含税单价", "原币含税", "单价", "价格"])),
                         cols[min(13, len(cols) - 1)] if cols else "")
            self.price_db_list.append({
                "path": f,
                "code_col": def_c,
                "price_col": def_p
            })

        self.refresh_db_tree(selected_idx=len(self.price_db_list) - 1)
        self.persist_settings()

    def delete_price_db(self):
        selected = self.tree.selection()
        if not selected:
            return
        idx = int(selected[0])
        del self.price_db_list[idx]
        self.refresh_db_tree(selected_idx=max(0, idx - 1))
        self.persist_settings()

    def move_up_db(self):
        selected = self.tree.selection()
        if not selected:
            return
        idx = int(selected[0])
        if idx > 0:
            self.price_db_list[idx - 1], self.price_db_list[idx] = self.price_db_list[idx], self.price_db_list[idx - 1]
            self.refresh_db_tree(selected_idx=idx - 1)
            self.persist_settings()

    def move_down_db(self):
        selected = self.tree.selection()
        if not selected:
            return
        idx = int(selected[0])
        if idx < len(self.price_db_list) - 1:
            self.price_db_list[idx + 1], self.price_db_list[idx] = self.price_db_list[idx], self.price_db_list[idx + 1]
            self.refresh_db_tree(selected_idx=idx + 1)
            self.persist_settings()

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
            self.persist_settings()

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
        save_config(
            self.config.get("last_input_dir", ""),
            self.var_output_dir.get().strip(),
            self.price_db_list
        )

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

        self.persist_settings()

        # 加载所有有效的多价格库
        multi_dbs = []
        if self.price_db_list:
            self.label_status.config(text="正在加载各订单价格参考库...")
            self.root.update()
            multi_dbs = load_multi_price_dicts(self.price_db_list)
            print(f"成功加载了 {len(multi_dbs)} 个价格库")

        self.btn_run.config(state="disabled", bg="#94A3B8", text="处理中...")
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
                clean_single_excel(file_path, output_path, multi_dbs)
                success_list.append(file_name)
            except PermissionError:
                error_list.append(f"【{file_name}】: 文件被 Excel/WPS 打开占用，请关闭后重试。")
            except Exception as e:
                error_list.append(f"【{file_name}】: {str(e)}")

        self.btn_run.config(state="normal", bg="#0066CC", text="开始")
        self.label_status.config(text="处理完成！")

        db_summary = "、".join([f"{db['name']}({len(db['map'])}条)" for db in multi_dbs]) if multi_dbs else "无"
        if not error_list:
            messagebox.showinfo(
                "处理成功",
                f"🎉 全部处理完成！\n\n共成功处理: {len(success_list)} 个文件\n保存位置: {output_dir}\n"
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