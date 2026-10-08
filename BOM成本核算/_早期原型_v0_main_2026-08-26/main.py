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

# ================= 1. 开启 Windows 原生高清 DPI 缩放 =================
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

# ================= 2. 真实路径与配置读取持久化（关键修复） =================
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_FILE = os.path.join(BASE_DIR, "cleaner_config.json")


def load_config():
    default_config = {
        "last_input_dir": r"D:\工作\成本核算-脚本版\原始数据",
        "last_output_dir": r"D:\工作\成本核算-脚本版\核算后数据"
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return {**default_config, **json.load(f)}
        except Exception:
            return default_config
    return default_config


def save_config(input_dir, output_dir):
    try:
        config = {
            "last_input_dir": input_dir,
            "last_output_dir": output_dir
        }
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=4)
    except Exception:
        pass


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


def clean_single_excel(file_path: str, output_path: str):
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

    code_col = None
    code_keywords = ["料品编码", "子项编码", "物料编码", "物料代码", "料号", "子项料号", "编码"]
    for kw in code_keywords:
        if kw in header:
            code_col = header.index(kw) + 1
            break
    if code_col is None:
        code_col = 3

    max_row = ws.max_row
    if max_row < 2:
        raise ValueError("表格数据行为空")

    for r in range(2, max_row + 1):
        code_val = ws.cell(row=r, column=code_col).value
        if is_invalid_part_code(code_val):
            ws.cell(row=r, column=price_col).value = None
            ws.cell(row=r, column=amount_col).value = None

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

    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    orange_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

    for group in groups:
        retained_row = None
        standard_rows = []

        for r in group:
            t_val = str(ws.cell(row=r, column=type_col).value or "").strip()
            if t_val == "标准":
                standard_rows.append(r)

            p_val = ws.cell(row=r, column=price_col).value
            a_val = ws.cell(row=r, column=amount_col).value
            if retained_row is None and ((p_val is not None and str(p_val).strip() != "") or (
                    a_val is not None and str(a_val).strip() != "")):
                retained_row = r

        for r in group:
            if r != retained_row:
                ws.cell(row=r, column=price_col).value = None
                ws.cell(row=r, column=amount_col).value = None

        if retained_row is not None:
            retained_type = str(ws.cell(row=retained_row, column=type_col).value or "").strip()
            if retained_type != "标准":
                if not is_invalid_part_code(ws.cell(row=retained_row, column=code_col).value):
                    ws.cell(row=retained_row, column=price_col).fill = yellow_fill
                    ws.cell(row=retained_row, column=amount_col).fill = yellow_fill
                for s_row in standard_rows:
                    if not is_invalid_part_code(ws.cell(row=s_row, column=code_col).value):
                        ws.cell(row=s_row, column=price_col).fill = yellow_fill
                        ws.cell(row=s_row, column=amount_col).fill = yellow_fill
        else:
            for s_row in standard_rows:
                code_val = ws.cell(row=s_row, column=code_col).value
                if not is_invalid_part_code(code_val):
                    ws.cell(row=s_row, column=price_col).fill = orange_fill
                    ws.cell(row=s_row, column=amount_col).fill = orange_fill

    sum_row = max_row + 1
    amount_col_letter = get_column_letter(amount_col)
    ws.cell(row=sum_row, column=type_col).value = "合计"
    ws.cell(row=sum_row, column=amount_col).value = f"=SUM({amount_col_letter}2:{amount_col_letter}{max_row})"

    auto_fit_sheet(ws)
    wb.save(output_path)


class ModernCostCleanerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("成本核算")
        self.root.geometry("620x400")
        self.root.configure(bg="#F4F6F9")
        self.center_window()

        self.config = load_config()
        self.selected_files = []

        self.setup_styles()
        self.create_widgets()

    def center_window(self):
        self.root.update_idletasks()
        w = 620
        h = 400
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
                f"已选中 {len(files)} 个文件 (所在目录: {os.path.basename(self.config['last_input_dir'])})")
            self.label_status.config(text=f"已就绪: 待处理 {len(files)} 个文件")
            # 实时保存路径记录
            save_config(self.config["last_input_dir"], self.var_output_dir.get().strip())

    def choose_output_dir(self):
        initial_dir = self.var_output_dir.get().strip()
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")

        folder = filedialog.askdirectory(title="选择保存位置文件夹", initialdir=initial_dir)
        if folder:
            self.var_output_dir.set(folder)
            self.config["last_output_dir"] = folder
            # 实时保存路径记录
            save_config(self.config.get("last_input_dir", ""), folder)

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

        # 执行时保存最新路径
        save_config(self.config.get("last_input_dir", ""), output_dir)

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
                clean_single_excel(file_path, output_path)
                success_list.append(file_name)
            except PermissionError:
                error_list.append(f"【{file_name}】: 文件被 Excel/WPS 打开占用，请关闭后重试。")
            except Exception as e:
                error_list.append(f"【{file_name}】: {str(e)}")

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


if __name__ == "__main__":
    root = tk.Tk()
    app = ModernCostCleanerApp(root)
    root.mainloop()