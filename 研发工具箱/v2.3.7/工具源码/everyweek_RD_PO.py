import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import warnings
from datetime import datetime, timedelta
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# 屏蔽 openpyxl 的样式警告
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


class ProgressWindow:
    """轻量级实时进度条弹窗"""
    def __init__(self, title="数据处理中"):
        self.root = tk.Tk()
        self.root.title(title)
        self.root.geometry("420x130")
        self.root.resizable(False, False)
        self.root.attributes("-topmost", True)  # 保持窗口置顶

        # 居中显示
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        x = (screen_w - 420) // 2
        y = (screen_h - 130) // 2
        self.root.geometry(f"420x130+{x}+{y}")

        self.label_status = tk.Label(self.root, text="准备开始处理...", font=("微软雅黑", 9), anchor="w")
        self.label_status.pack(fill="x", padx=20, pady=(15, 5))

        self.progress = ttk.Progressbar(self.root, orient="horizontal", length=380, mode="determinate")
        self.progress.pack(padx=20, pady=5)

        self.label_percent = tk.Label(self.root, text="0%", font=("微软雅黑", 9), fg="#666666")
        self.label_percent.pack(pady=(0, 10))

    def update(self, current, total, text=""):
        val = int((current / total) * 100) if total > 0 else 0
        self.progress["value"] = val
        if text:
            self.label_status.config(text=text)
        self.label_percent.config(text=f"{val}% ({current}/{total})")
        self.root.update()

    def close(self):
        self.root.destroy()


def select_files():
    root = tk.Tk()
    root.withdraw()
    file_paths = filedialog.askopenfilenames(
        title="请选择需要清洗的Excel文件（可按住Ctrl/Shift多选）",
        filetypes=[("Excel Files", "*.xlsx *.xls")],
    )
    return list(file_paths)


def format_date_value(val):
    if pd.isna(val) or val == "" or str(val).strip() == "":
        return val
    try:
        dt = pd.to_datetime(str(val).replace(".", "-").strip())
        return f"{dt.year}.{dt.month}.{dt.day}"
    except Exception:
        return val


def format_all_dates(df):
    for col in df.columns:
        if any(kw in str(col) for kw in ["日", "时间", "期"]) or pd.api.types.is_datetime64_any_dtype(df[col]):
            df[col] = df[col].apply(format_date_value)
    return df


def filter_by_date(df, date_col="业务日期", days=7):
    today = datetime.now().date()
    start_date = today - timedelta(days=days)
    if date_col not in df.columns:
        return df
    date_series = pd.to_datetime(
        df[date_col].astype(str).str.replace(".", "-", regex=False),
        errors="coerce",
    ).dt.date
    return df[(date_series >= start_date) & (date_series <= today)]


def move_column_between(df, target_col, col_before, col_after):
    if target_col not in df.columns:
        return df
    cols = [c for c in df.columns if c != target_col]
    if col_before in cols:
        insert_idx = cols.index(col_before) + 1
    elif col_after in cols:
        insert_idx = cols.index(col_after)
    else:
        return df
    cols.insert(insert_idx, target_col)
    return df[cols]


def clean_table(df, table_type):
    if "采购订单行.状态" in df.columns:
        if table_type in ["上海"]:
            df = df[df["采购订单行.状态"].astype(str).str.strip() == "已核准"]
        elif table_type in ["仪征委外", "合肥", "合肥委外"]:
            df = df[df["采购订单行.状态"].astype(str).str.strip().isin(["已核准", "开立", "审核中"])]
    if "行状态" in df.columns:
        if table_type in ["仪征", "仪征委外", "合肥", "合肥委外"]:
            df = df[df["行状态"].astype(str).str.strip().isin(["已核准", "开立", "审核中"])]

    if "需求部门" in df.columns:
        dept_keyword = "储能产品研发中心" if table_type == "上海" else "储能系统部-研发"
        df = df[df["需求部门"].astype(str).str.contains(dept_keyword, na=False)]

    if "料品名称" in df.columns:
        df = df[~df["料品名称"].astype(str).str.contains("认证费|测试费", regex=True, na=False)]

    if "采购业务员.名称" in df.columns:
        df = df[~df["采购业务员.名称"].astype(str).str.contains("米云豪", na=False)]

    df = filter_by_date(df, date_col="业务日期", days=7)

    drop_cols_map = {
        "上海": ["单据类型", "采购订单行.行号", "料品名称", "料品规格", "MPN", "品牌", "未入库数量", "计价单位", "采购订单行.最终价(原币)", "需求部门", "采购订单行.描述性弹性域.公共段3(特殊要求（用途）)", "采购订单行.立账条件"],
        "仪征": ["单据类型", "未入库数量", "计价单位", "最终价(原币)", "需求部门", "(特殊要求)", "采购订单行.立账条件"],
        "仪征委外": ["单据类型", "MPN", "品牌", "未入库数量", "计价单位", "最终价(原币)", "需求部门", "(特殊要求)", "采购订单行.立账条件"],
        "合肥": ["单据类型", "MPN", "品牌", "未入库数量", "计价单位", "最终价(原币)", "需求部门", "(特殊要求)", "采购订单行.立账条件"],
        "合肥委外": ["单据类型", "MPN", "品牌", "未入库数量", "计价单位", "最终价(原币)", "需求部门", "(特殊要求)", "采购订单行.立账条件"],
    }

    cols_to_drop = [c for c in drop_cols_map[table_type] if c in df.columns]
    df = df.drop(columns=cols_to_drop)
    df = format_all_dates(df)

    if table_type == "上海":
        df = move_column_between(df, "实体扩展字段.公共段9(备注)", "需求人员", "要求交货日期")
    elif table_type in ["仪征", "仪征委外"]:
        df = move_column_between(df, "发货地", "需求人", "需求时间")
    elif table_type in ["合肥", "合肥委外"]:
        df = move_column_between(df, "实体扩展字段.公共段9(备注)", "需求人", "要求交货日期")

    # 【v2.3.7 追加】表尾补一列**空白**「交期」，导出后人工填。
    #   为什么留空：表里的「要求交货日期 / 需求时间」是我们自己提的要求日期，
    #   不等于供应商给的实际交期，自动带过去会被误读成已确认的交期。
    #   为什么放最后一步：format_all_dates 已跑完 —— 它按列名含「日/时间/期」判断
    #   要不要格式化成日期，「交期」带个「期」字，早放进去只会白跑一遍。
    if "交期" not in df.columns:
        df = df.copy()
        df["交期"] = ""
    return df


def match_table_type(name):
    target_sheets = ["仪征委外", "合肥委外", "上海", "仪征", "合肥"]
    for key in target_sheets:
        if key in name:
            return key
    return None


def format_worksheet(ws):
    header_font = Font(name="微软雅黑", size=10, bold=True, color="1F2937")
    header_fill = PatternFill(start_color="EAEEF3", end_color="EAEEF3", fill_type="solid")
    data_font = Font(name="微软雅黑", size=10, color="1F2937")
    # 【v2.3.7 追加】表格边框改成**黑色**（原来是跟表头底色配套的浅灰 #D1D5DB，
    #   打印 / 截图都偏淡）。要调深浅只改这一个常量。
    #   ★ 必须写 8 位 ARGB：openpyxl 对 6 位色值会在前面补 "00"，
    #   "000000" 会变成 "00000000"（alpha=00），部分渲染器当没边框。
    border_color = "FF000000"
    thin_border = Border(
        left=Side(style="thin", color=border_color),
        right=Side(style="thin", color=border_color),
        top=Side(style="thin", color=border_color),
        bottom=Side(style="thin", color=border_color),
    )

    ws.row_dimensions[1].height = 26
    for row_idx in range(2, ws.max_row + 1):
        ws.row_dimensions[row_idx].height = 20

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.border = thin_border
            if cell.row == 1:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
            else:
                cell.font = data_font
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)

    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value is not None:
                val_str = str(cell.value)
                val_len = sum(2 if ord(char) > 127 else 1 for char in val_str)
                if val_len > max_len:
                    max_len = val_len
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 60)


def main():
    file_paths = select_files()
    if not file_paths:
        return

    output_order = ["上海", "仪征", "仪征委外", "合肥", "合肥委外"]
    collected_data = {k: [] for k in output_order}

    # 启动进度条窗口
    progress_bar = ProgressWindow(title="正在清洗订单数据")
    total_files = len(file_paths)

    for idx, file_path in enumerate(file_paths, start=1):
        filename = os.path.basename(file_path)
        progress_bar.update(idx - 1, total_files, text=f"正在读取: {filename}...")

        file_matched_type = match_table_type(filename)
        try:
            excel_file = pd.ExcelFile(file_path)
            sheet_names = excel_file.sheet_names
        except Exception as e:
            continue

        for orig_sheet in sheet_names:
            sheet_matched_type = match_table_type(orig_sheet)
            matched_type = sheet_matched_type or file_matched_type

            if matched_type:
                try:
                    df = pd.read_excel(file_path, sheet_name=orig_sheet, skiprows=1)
                except Exception:
                    continue

                if df.empty:
                    continue

                df.columns = df.columns.astype(str).str.strip()
                cleaned_df = clean_table(df, matched_type)
                if not cleaned_df.empty:
                    collected_data[matched_type].append(cleaned_df)

        progress_bar.update(idx, total_files, text=f"已完成清洗: {filename}")

    progress_bar.update(total_files, total_files, text="正在合并并格式化输出文件...")

    has_data = any(len(df_list) > 0 for df_list in collected_data.values())
    if not has_data:
        progress_bar.close()
        messagebox.showwarning("提示", "未在所选文件中提取到符合条件的有效数据！")
        return

    output_dir = r"D:\工作\每周研发订单处理\处理后数据"
    os.makedirs(output_dir, exist_ok=True)

    today_str = datetime.now().strftime("%Y.%m.%d")
    output_filename = f"{today_str}研发订单.xlsx"
    output_path = os.path.join(output_dir, output_filename)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name in output_order:
            df_list = collected_data[sheet_name]
            if df_list:
                merged_df = pd.concat(df_list, ignore_index=True)
                merged_df.to_excel(writer, sheet_name=sheet_name, index=False)
                ws = writer.sheets[sheet_name]
                format_worksheet(ws)

    # 处理完毕，关闭进度条
    progress_bar.close()


if __name__ == "__main__":
    main()