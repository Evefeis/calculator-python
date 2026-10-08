import os
import sys
import json
import ctypes
import warnings
import threading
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

# ================= 2. 路径与配置持久化 =================
if getattr(sys, 'frozen', False):
    # 打包运行环境：优先使用 PyInstaller 运行时临时解压目录
    RESOURCE_DIR = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(sys.executable)))
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    RESOURCE_DIR = os.path.dirname(os.path.abspath(__file__))
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))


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


def is_battery_cell(code_val, name_val) -> bool:
    name_str = str(name_val or "").strip()
    code_str = str(code_val or "").strip()
    if "电芯" in name_str:
        return True
    if code_str.startswith("4CACL"):
        return True
    return False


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

    header_merged = list(ws.merged_cells.ranges)
    for merged_cell in header_merged:
        if merged_cell.min_row == 1:
            ws.unmerge_cells(str(merged_cell))

    cols_to_delete_letters = ['B', 'C', 'E', 'J', 'M', 'N', 'P', 'Q', 'R', 'T', 'V', 'W', 'X', 'Y']
    col_indexes = sorted([openpyxl.utils.column_index_from_string(col) for col in cols_to_delete_letters], reverse=True)
    for col_idx in col_indexes:
        ws.delete_cols(col_idx, 1)

    header = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]

    try:
        type_col = header.index("子项类型") + 1
        price_col = header.index("含税单价") + 1
        amount_col = header.index("价税合计") + 1
    except ValueError:
        raise ValueError(f"未在第 1 行表头中找到关键列。当前识别表头: {header}")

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
    for kw in ["展开级别", "层级", "级别", "BOM层级"]:
        if kw in header:
            level_col = header.index(kw) + 1
            break

    max_row = ws.max_row
    if max_row < 2:
        raise ValueError("表格数据行为空")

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
        sub_rows = get_subordinate_rows(dis_r, max_row, level_map)
        rows_to_clear.update(sub_rows)

    for r in range(2, max_row + 1):
        c_val = ws.cell(row=r, column=code_col).value
        n_val = ws.cell(row=r, column=name_col).value
        if is_battery_cell(c_val, n_val):
            rows_to_clear.add(r)
            sub_rows = get_subordinate_rows(r, max_row, level_map)
            rows_to_clear.update(sub_rows)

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
            p_str = str(p_val).strip() if p_val is not None else ""
            a_str = str(a_val).strip() if a_val is not None else ""
            if (p_str not in ("", "0", "0.0", "0.00")) or (a_str not in ("", "0", "0.0", "0.00")):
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
                if s_row in rows_to_clear:
                    continue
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


# ================= 3. Telegram 桌面端现代美学风格 UI =================
class TelegramStyleCostCleanerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("成本核算与清洗工具")
        self.root.geometry("580x420")
        self.root.configure(bg="#FFFFFF")
        self.center_window()

        self.config = load_config()
        self.selected_files = []

        self.setup_styles()
        self.create_widgets()

    def center_window(self):
        self.root.update_idletasks()
        w = 580
        h = 420
        x = (self.root.winfo_screenwidth() // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    def setup_styles(self):
        self.style = ttk.Style()
        self.style.theme_use("clam")
        # 仿 Telegram 蓝滚动条与进度条
        self.style.configure(
            "TProgressbar",
            troughcolor="#F1F3F5",
            background="#2481CC",
            bordercolor="#F1F3F5",
            lightcolor="#2481CC",
            darkcolor="#2481CC",
            thickness=5
        )

    def create_widgets(self):
        # 整体主容器：大面积纯白留白，干净克制
        main_layout = tk.Frame(self.root, bg="#FFFFFF")
        main_layout.pack(fill="both", expand=True, padx=28, pady=24)

        # 头部标题区块 (类似 Telegram 设置项的大标题)
        header_frame = tk.Frame(main_layout, bg="#FFFFFF")
        header_frame.pack(fill="x", pady=(0, 16))

        tk.Label(
            header_frame, text="数据成本核算与批量自动化清洗",
            font=("Segoe UI", 13, "bold"), bg="#FFFFFF", fg="#222222"
        ).pack(anchor="w")

        tk.Label(
            header_frame, text="自动化智能校验、替代料清理、层级穿透与总价核算",
            font=("Segoe UI", 9), bg="#FFFFFF", fg="#707579"
        ).pack(anchor="w", pady=(2, 0))

        # 区块 1：原始文件选择 (使用极简内边距与细灰色卡片边框)
        card_in = tk.Frame(main_layout, bg="#F8F9FA", highlightbackground="#E1E7EC", highlightthickness=1)
        card_in.pack(fill="x", pady=(0, 10))

        in_inner = tk.Frame(card_in, bg="#F8F9FA")
        in_inner.pack(fill="x", padx=16, pady=12)

        tk.Label(in_inner, text="1. 选择原始数据源文件", font=("Segoe UI", 9, "bold"), bg="#F8F9FA", fg="#4B5661").pack(anchor="w", pady=(0, 6))

        row_in = tk.Frame(in_inner, bg="#F8F9FA")
        row_in.pack(fill="x")

        self.var_input_text = tk.StringVar(value="未选择任何文件（支持多选）")
        self.entry_input = tk.Entry(
            row_in, textvariable=self.var_input_text, state="readonly",
            font=("Segoe UI", 9), bg="#FFFFFF", fg="#707579", relief="flat",
            highlightbackground="#CED4DA", highlightthickness=1
        )
        self.entry_input.pack(side="left", fill="x", expand=True, ipady=4, padx=(0, 10))

        btn_file = tk.Button(
            row_in, text="浏览...", font=("Segoe UI", 9), bg="#FFFFFF", fg="#2481CC",
            activebackground="#EBF3F9", activeforeground="#2481CC", relief="flat",
            highlightbackground="#CED4DA", highlightthickness=1, cursor="hand2", padx=12,
            command=self.choose_files
        )
        btn_file.pack(side="right")

        # 区块 2：保存位置选择
        card_out = tk.Frame(main_layout, bg="#F8F9FA", highlightbackground="#E1E7EC", highlightthickness=1)
        card_out.pack(fill="x", pady=(0, 16))

        out_inner = tk.Frame(card_out, bg="#F8F9FA")
        out_inner.pack(fill="x", padx=16, pady=12)

        tk.Label(out_inner, text="2. 选择清洗后的保存目录", font=("Segoe UI", 9, "bold"), bg="#F8F9FA", fg="#4B5661").pack(anchor="w", pady=(0, 6))

        row_out = tk.Frame(out_inner, bg="#F8F9FA")
        row_out.pack(fill="x")

        self.var_output_dir = tk.StringVar(value=self.config.get("last_output_dir", ""))
        self.entry_output = tk.Entry(
            row_out, textvariable=self.var_output_dir, font=("Segoe UI", 9),
            bg="#FFFFFF", fg="#222222", relief="flat",
            highlightbackground="#CED4DA", highlightthickness=1
        )
        self.entry_output.pack(side="left", fill="x", expand=True, ipady=4, padx=(0, 10))

        btn_dir = tk.Button(
            row_out, text="更改...", font=("Segoe UI", 9), bg="#FFFFFF", fg="#2481CC",
            activebackground="#EBF3F9", activeforeground="#2481CC", relief="flat",
            highlightbackground="#CED4DA", highlightthickness=1, cursor="hand2", padx=12,
            command=self.choose_output_dir
        )
        btn_dir.pack(side="right")

        # 进度条与状态显示
        status_layout = tk.Frame(main_layout, bg="#FFFFFF")
        status_layout.pack(fill="x", pady=(0, 10))

        info_bar = tk.Frame(status_layout, bg="#FFFFFF")
        info_bar.pack(fill="x", pady=(0, 4))

        self.label_status = tk.Label(info_bar, text="准备就绪", font=("Segoe UI", 9), bg="#FFFFFF", fg="#707579")
        self.label_status.pack(side="left")

        self.label_percent = tk.Label(info_bar, text="0%", font=("Segoe UI", 9), bg="#FFFFFF", fg="#707579")
        self.label_percent.pack(side="right")

        self.progress = ttk.Progressbar(status_layout, orient="horizontal", mode="determinate")
        self.progress.pack(fill="x")

        # Telegram 标志性圆角通栏蓝色执行按钮
        self.btn_run = tk.Button(
            main_layout, text="开始处理", command=self.run_process,
            bg="#2481CC", fg="#FFFFFF", activebackground="#1E6FA8", activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2"
        )
        self.btn_run.pack(fill="x", ipady=8)

    def choose_files(self):
        initial_dir = self.config.get("last_input_dir", "")
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")

        files = filedialog.askopenfilenames(
            title="选择要处理的 Excel 文件",
            initialdir=initial_dir,
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        if files:
            self.selected_files = list(files)
            self.config["last_input_dir"] = os.path.dirname(files[0])
            self.var_input_text.set(f"已选择 {len(files)} 个文件")
            self.label_status.config(text=f"已就绪: 待处理 {len(files)} 个文件")
            save_config(self.config["last_input_dir"], self.var_output_dir.get().strip())

    def choose_output_dir(self):
        initial_dir = self.var_output_dir.get().strip()
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")

        folder = filedialog.askdirectory(title="选择结果保存文件夹", initialdir=initial_dir)
        if folder:
            self.var_output_dir.set(folder)
            self.config["last_output_dir"] = folder
            save_config(self.config.get("last_input_dir", ""), folder)

    def run_process(self):
        if not self.selected_files:
            messagebox.showwarning("提示", "请先选择需要处理的 Excel 文件！")
            return

        output_dir = self.var_output_dir.get().strip()
        if not output_dir:
            messagebox.showwarning("提示", "请指定保存结果的目标文件夹！")
            return

        if not os.path.exists(output_dir):
            try:
                os.makedirs(output_dir)
            except Exception as e:
                messagebox.showerror("错误", f"无法创建文件夹:\n{e}")
                return

        save_config(self.config.get("last_input_dir", ""), output_dir)
        threading.Thread(target=self._worker_process, args=(output_dir,), daemon=True).start()

    def _worker_process(self, output_dir):
        self.root.after(0, lambda: self.btn_run.config(state="disabled", bg="#A4D0F2", text="正在处理..."))
        total = len(self.selected_files)
        self.root.after(0, lambda: self.progress.config(maximum=total, value=0))

        success_list = []
        error_list = []

        for idx, file_path in enumerate(self.selected_files, 1):
            file_name = os.path.basename(file_path)
            self.root.after(0, self._update_ui_progress, idx, total, file_name)

            output_path = os.path.join(output_dir, file_name)
            try:
                clean_single_excel(file_path, output_path)
                success_list.append(file_name)
            except PermissionError:
                error_list.append(f"【{file_name}】: 文件正被占用，请关闭后重试。")
            except Exception as e:
                error_list.append(f"【{file_name}】: {str(e)}")

        self.root.after(0, self._on_finish, success_list, error_list, output_dir)

    def _update_ui_progress(self, idx, total, file_name):
        self.label_status.config(text=f"正在处理 ({idx}/{total}): {file_name}")
        self.label_percent.config(text=f"{int((idx / total) * 100)}%")
        self.progress["value"] = idx

    def _on_finish(self, success_list, error_list, output_dir):
        self.btn_run.config(state="normal", bg="#2481CC", text="开始处理")
        self.label_status.config(text="处理完成")

        if not error_list:
            messagebox.showinfo(
                "成功",
                f"🎉 全部处理完成！\n\n成功文件数: {len(success_list)}\n保存至: {output_dir}"
            )
        else:
            err_msg = "\n".join(error_list[:8])
            if len(error_list) > 8:
                err_msg += f"\n... 等共 {len(error_list)} 个错误"
            messagebox.showerror(
                "运行结果",
                f"成功: {len(success_list)} 个，失败: {len(error_list)} 个\n\n详情:\n{err_msg}"
            )


if __name__ == "__main__":
    root = tk.Tk()
    app = TelegramStyleCostCleanerApp(root)
    root.mainloop()