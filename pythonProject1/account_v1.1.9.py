import os
import re
import sys
import json
import ctypes
import datetime
import warnings
import threading
import subprocess
import tkinter as tk
from copy import copy
from collections import OrderedDict
from decimal import Decimal, ROUND_HALF_UP
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl.styles import PatternFill, Alignment, Font, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ================= 1. 开启 Windows 原生高清 DPI 缩放 =================
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

# 取「当前活动窗口」，用于判断主窗口是不是被切到后台（气泡要不要收起）。
# 64 位下必须显式声明 restype，否则窗口句柄被截断成 32 位。
try:
    _u32 = ctypes.windll.user32
    _u32.GetParent.restype = ctypes.c_void_p
    _u32.GetParent.argtypes = [ctypes.c_void_p]
    _u32.GetForegroundWindow.restype = ctypes.c_void_p
    _u32.GetForegroundWindow.argtypes = []
except Exception:
    _u32 = None

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

# ================= 2. 路径与配置持久化 =================
# 【v1.1.7】两条路径必须分开，别混：
#   BASE_DIR     = 程序（.py 或 exe）所在目录 —— 可写、用户能自己替换文件。
#                  cleaner_config.json 写这里；品类字典也优先找这里。
#   RESOURCE_DIR = PyInstaller 用 --add-data 打进来的资源目录（onefile 下是临时解压目录
#                  sys._MEIPASS，每次启动都是新的、只读）。源码运行时为 None。
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
    RESOURCE_DIR = getattr(sys, "_MEIPASS", None)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    RESOURCE_DIR = None

CONFIG_FILE = os.path.join(BASE_DIR, "cleaner_config.json")

# ================= 2.1 【v1.1.8 新增】USD 含税系数 =================
# 规则：数据表「币种」列的值为 USD 的行，其「含税单价」与「价税合计」都乘以本系数。
# 为什么：ERP 里 USD 结算的金额是**未含税**的，×1.13 才是含税口径（13% 税率）——
#         不折算就等于拿一个不含税的美元数字去和 CNY 行的含税单价比大小。
# 位置：折算在第 7.5 步执行，必须同时早于
#   · 第 8 步 select_retained_row() —— 「按最低价核算」要同口径比价，否则 USD 会假性胜出；
#   · 第 9.5 步备份原始含税单价 —— 第 10.5 步会拿那份备份把价格**还原回去**，
#     折算插在备份之后会被原样冲掉。
# 【v1.1.9】纯版本号升级：把原先落在 1.1.8 下的两项改动（「不勾总览不写品类列」
#   与「系数 1.3→1.13」）一并归入 1.1.9，计算逻辑与 1.1.8 完全一致，故 1.1.8 原样归档。
# 按用户 2026-10-08 要求：系数写死在代码里（不进 cleaner_config.json、不做界面开关）。
# ★ 2026-10-22 用户更正：系数是 **1.13**（13% 增值税），不是 1.3。
USD_TAX_FACTOR = 1.13

# 认作 USD 的币种写法（去空格、转大写后比较；真实数据里只有 CNY / USD 两种）
USD_CURRENCY_ALIASES = ("USD", "US$", "$", "美元")


def load_config():
    default_config = {
        "last_input_dir": r"D:\工作\成本核算-脚本版\原始数据",
        "last_output_dir": r"D:\工作\成本核算-脚本版\核算后数据",
        "keep_all_prices": False,
        "keep_lowest_price": False,
        # 【v1.1.7 新增】是否在每份核算结果里多出一张「总览」sheet
        "make_summary": False,
        # 【v1.1.7 新增】品类字典（品类映射-成本口径.xlsx）路径；留空则按默认顺序自动找
        "category_dict_path": ""
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return {**default_config, **json.load(f)}
        except Exception:
            return default_config
    return default_config


def save_config(input_dir, output_dir, keep_all_prices=None, keep_lowest_price=None,
                make_summary=None):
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
        if make_summary is None:
            make_summary = config.get("make_summary", False)
        config["make_summary"] = bool(make_summary)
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


def sheet_real_last_row(ws, hard_cap=200000):
    """
    取 sheet 里**真正有内容的**最后一行。

    为什么不能直接用 `ws.max_row`：ERP 导出的某些 sheet 会因为「整列刷过格式」
    把维度写成 `A1:M1048576`（260727 的 US5000 sheet 就是这样），
    openpyxl 于是认为有 1048576 行。后面所有 `range(2, max_row+1)` 与
    `ws.columns` 都会去创建上百万个空 Cell —— 内存爆掉、卡死。

    做法：直接用 openpyxl 解析时留下的 `_cells`（键 = XML 里真实存在的格子），
    取「值不为 None」的最大行号；拿不到就退回 max_row（原行为）。
    """
    last = 0
    try:
        for (r, _c), cell in ws._cells.items():
            if cell.value is not None and r > last:
                last = r
    except Exception:
        last = 0
    if not last:
        last = ws.max_row or 1
    return max(1, min(int(last), hard_cap))


def auto_fit_sheet(ws, last_row=None):
    """自适应列宽 + 统一行高。

    【v1.1.7 修正】原来用 `for col in ws.columns` 与 `range(1, ws.max_row+1)`，
    遇到 max_row 被格式撑到 1048576 的表会把空 Cell 全部实例化 -> 直接卡死。
    改成按「真实最后一行」显式按行列遍历，正常表的结果与原来逐项一致。
    """
    last_row = sheet_real_last_row(ws) if last_row is None else last_row
    last_col = max(1, min(ws.max_column, 200))
    for col_idx in range(1, last_col + 1):
        max_len = 0
        col_letter = get_column_letter(col_idx)
        for row_idx in range(1, last_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.alignment = Alignment(vertical="center", wrap_text=False)
            if cell.value is not None:
                val_str = str(cell.value)
                if not val_str.startswith("="):
                    for line in val_str.split("\n"):
                        w = get_display_width(line)
                        if w > max_len:
                            max_len = w
        adjusted_width = max(max_len + 3, 10)
        ws.column_dimensions[col_letter].width = min(adjusted_width, 60)

    for row_idx in range(1, last_row + 1):
        ws.row_dimensions[row_idx].height = 26 if row_idx == 1 else 22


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


def is_pcba_part(code_val, name_val) -> bool:
    """
    判断是否为 PCBA 物料（【v1.1.6】用于给 PCBA 及其下属物料做颜色标注）。

    判定口径（与真实报表核对过，22 份报表共 53 个 PCBA 行，两条口径完全一致）：
      - 料品编码含 PCBA（真实数据里都是 2PCBA01-xxxxx 这种以 2PCBA 开头的编码）
      - 或 料品名称含 PCBA（真实数据里名称就是 "PCBA"）
    只认编码与名称两列，不看规格 —— 避免规格里偶然出现 PCBA 字样造成误标。
    """
    code = str(code_val or "").strip().upper()
    name = str(name_val or "").strip().upper()
    return ("PCBA" in code) or ("PCBA" in name)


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


# ============ 2.5 品类字典 / 容量 / 总览 sheet（【v1.1.7 新增】）============
#
# 【v1.1.7 重做】分类口径改为「成本分析」口径 —— **单层 11 类**，对齐成本分析基准表
#   （260831-11FB20000ZA-20001.xlsx 的 sheet2「成本分析」）：
#   PCBA / 包材 / 电气 / 电芯 / 辅材 / 结构 / 连接器 / 铜铝排 / 线束 / 消防 / 集成母排
#   不再使用采购口径的「一级 + 二级」两级结构（那个体系的字典是旧的
#   「品类-采购员划分.xlsx」，已弃用不再读：一级 18 个、二级 108 个、三级 297 个，
#   与成本口径不同名，混用会串行）。
CATEGORY_DICT_NAME = "品类映射-成本口径.xlsx"
CATEGORY_DICT_SHEET = "品类映射"
CATEGORY_DICT_HEADER_ROW = 3          # 表头在第 3 行，映射条目从第 4 行开始
#   条目类型白名单 —— 不在名单里的行会被忽略（防止表里写备注/计算公式的行被当规则读进来）。
#   「手填校准」= 260923 按 260727 表内分类列逐条校准出来的料号级规则；
#   「校准新增」= 同一次校准里补的、源表根本没有的前缀规则（前缀级模式才用）。
CATEGORY_DICT_VALID_TYPES = ("完整编码", "7位精确", "7位多数派", "手填校准", "校准新增", "5位兜底")

# 成本分析表的固定品类与次序（总览 sheet 照此输出，不涉及的留空显示「/」）
CATEGORY_FIXED_ORDER = ["PCBA", "包材", "电气", "电芯", "辅材", "结构",
                        "连接器", "铜铝排", "线束", "消防", "集成母排"]

# 程序自动写出的品类列列名（源表自带品类列时就地补，不再追加一列）
# 【v1.1.8】只在勾了「核算总览」时才写：品类列是总览的统计依据，不生成总览就没必要
#           改动源表的列清单（下游工具按列序取数时不会因为多一列而错位）。
CATEGORY_COL_HEADER = "品类"

# 映射表 / 表内品类列里的旧叫法 -> 成本分析表的叫法
# （实测：映射来源表用「结构件」「铜排」；260727 那份的对比列里还用过「电池」）
CATEGORY_NAME_ALIAS = {"结构件": "结构", "铜排": "铜铝排", "电池": "电芯"}

_CATEGORY_MAP_CACHE = {}
_CATEGORY_DICT_USED_PATH = None      # 本次实际用到的字典路径（写进总览说明②，便于追溯）


def category_dict_candidates():
    """
    品类字典的查找顺序（**顺序即优先级**）。

    排序原则：**用户能直接改的排前面，打包冻结在 exe 里的只做最后兜底。**
    字典是随成本口径演进的业务数据，不该被冻结的副本锁死；而包内那份的作用是
    「exe 拷到一台干净的电脑上、外面什么都没有，也必须能出总览」。

      1. cleaner_config.json 的 category_dict_path（最高优先，用户随时改）
      2. 程序同目录（BASE_DIR）—— 源码是 .py 旁边，打包后是 exe 旁边。
         **换字典不用重新打包**，直接把新 xlsx 覆盖到 exe 旁边即可
      3. D:\\工作\\成本核算-脚本版\\_品类映射 —— 这台机器上长期维护的位置
      4. 桌面 —— 用户手工丢桌面上也能用
      5. 程序同目录的 _品类映射 子目录 —— 想跟其它映射文件一起归置时用
      6. 打包内置副本（RESOURCE_DIR = sys._MEIPASS，--add-data 打进来的）
         —— 最后一层兜底，保证换电脑零配置可用

    注意第 2 与第 6 的关系：exe 旁边放一份就能覆盖包内旧版；包内那份只在
    「1~5 全都没有」时才生效。实际用的是哪一份，会记在 _CATEGORY_DICT_USED_PATH 里，
    一份都没找到时会在「总览」的异常提示里列出全部查找位置，不用猜。
    """
    cands = []
    try:
        cfg_path = (load_config().get("category_dict_path") or "").strip()
    except Exception:
        cfg_path = ""
    if cfg_path:
        cfg_path = os.path.expandvars(os.path.expanduser(cfg_path))
        if not os.path.isabs(cfg_path):
            cfg_path = os.path.join(BASE_DIR, cfg_path)
        cands.append(cfg_path)

    cands.append(os.path.join(BASE_DIR, CATEGORY_DICT_NAME))
    cands.append(os.path.join(r"D:\工作\成本核算-脚本版\_品类映射", CATEGORY_DICT_NAME))
    cands.append(os.path.join(os.path.expanduser("~"), "Desktop", CATEGORY_DICT_NAME))
    cands.append(os.path.join(BASE_DIR, "_品类映射", CATEGORY_DICT_NAME))
    if RESOURCE_DIR:
        cands.append(os.path.join(RESOURCE_DIR, CATEGORY_DICT_NAME))

    # 去重但保序
    seen, out = set(), []
    for p in cands:
        key = os.path.normcase(os.path.normpath(p))
        if key not in seen:
            seen.add(key)
            out.append(p)
    return out


def describe_category_dict_search():
    """把查找过的位置列成多行文本，用于「找不到字典」时告诉用户该放哪儿。"""
    lines = []
    for i, p in enumerate(category_dict_candidates(), 1):
        mark = "✔ 已找到" if os.path.exists(p) else "找不到"
        lines.append(f"   {i}. [{mark}] {p}")
    return "\n".join(lines)


def find_category_dict():
    """返回第一个存在的品类字典路径；都找不到返回 None。"""
    for p in category_dict_candidates():
        try:
            if p and os.path.exists(p):
                return p
        except Exception:
            continue
    return None


def load_category_dict(path=None, use_cache=True):
    """
    读取品类映射表，返回 `[(前缀, 品类)]` —— **已按前缀长度降序排好**，
    配合 `lookup_category()` 实现「最长前缀优先」匹配。

    映射表结构（由 `gen_category_dict_v1.1.7.py` 从成本分析基准表抽取）：
      sheet「品类映射」，表头在第 3 行；第 1 列 = 料品编码前缀，第 2 列 = 品类，
      第 3 列 = 条目类型。前缀有三档，**靠串长天然决定优先级**（查找时从长到短、命中即止）：

        · **完整编码**（如 `5WRPY01-20913`）—— 化解 7 位前缀跨品类的情况
        · **7 位**（如 `5STPT04`，即料品编码「-」前整段）—— 主力，实测基本唯一
        · **5 位兜底**（如 `1PACA`，1 位数字 + 4 位字母）—— 同族出现新三级段时兜住

      品类值用映射表里的原叫法（结构件 / 铜排），输出时由 `CATEGORY_NAME_ALIAS`
      转成成本分析口径（结构 / 铜铝排）。

    **用户往这个表里加行即可扩充品类，加完立刻生效**（无需改代码、无需重新打包）：
      想精确指定某个料号 -> 填完整编码；想指定某一族（三级段）-> 填 7 位；
      想兜一整族（含将来新增的三级段）-> 填 5 位；第 3 列的「条目类型」照着填即可。

    读不到（文件不存在/格式异常）时返回空列表，调用方据此在总览里给出提示。

    顺带把「这次实际用的是哪一份字典」记到 `_CATEGORY_DICT_USED_PATH`，
    换电脑 / 换字典后排障时一眼能看出用的是哪份，不用猜（不再写进总览表）。
    """
    global _CATEGORY_DICT_USED_PATH
    path = path or find_category_dict()
    if not path:
        _CATEGORY_DICT_USED_PATH = None
        return []
    _CATEGORY_DICT_USED_PATH = path
    if use_cache and path in _CATEGORY_MAP_CACHE:
        return _CATEGORY_MAP_CACHE[path]

    entries = []
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb[CATEGORY_DICT_SHEET] if CATEGORY_DICT_SHEET in wb.sheetnames else wb[wb.sheetnames[0]]
        for r in range(CATEGORY_DICT_HEADER_ROW + 1, ws.max_row + 1):
            pre = ws.cell(row=r, column=1).value
            cat = ws.cell(row=r, column=2).value
            typ = ws.cell(row=r, column=3).value
            if pre is None or cat is None:
                continue
            pre = str(pre).strip().upper()
            cat = str(cat).strip()
            typ = "" if typ is None else str(typ).strip()
            # 只认四种条目类型；表尾夹着的「固定品类清单 / 品类为空的举例」等说明行全部跳过
            if not pre or not cat or typ not in CATEGORY_DICT_VALID_TYPES:
                continue
            entries.append((pre, cat))
        wb.close()
    except Exception:
        return []

    # 长的排前面 -> 最长前缀优先
    entries.sort(key=lambda e: -len(e[0]))
    if use_cache:
        _CATEGORY_MAP_CACHE[path] = entries
    return entries


def lookup_category(entries, code):
    """
    拿料品编码去映射表里做**最长前缀匹配**，返回成本分析口径的品类名。

    · 大小写不敏感 —— 真实数据里同族料号既有全大写（ACCCC01）也有数字加字母混写（1PACA01）。
    · 匹配不到返回 None，调用方把它计入「未分类清单」交由用户补字典，
      **不做任何猜测性归类**：品类归错比缺一类更难被发现。
    """
    c = str(code or "").strip().upper()
    if not c or not entries:
        return None
    for pre, cat in entries:
        if c.startswith(pre):
            return CATEGORY_NAME_ALIAS.get(cat, cat)
    return None


# ---- 【v1.1.7 新增】「表内分类列优先」 ------------------------------------
# 有些表自带品类列：ERP 导出的 13 列模板叫「分类」，人工维护的 BOM 表叫「品类」
# （工程师手填）。这是最权威的一手信息，比拿编码前缀去猜准，所以：
#     表内有值 -> 用表内的；表内为空 -> 才回落品类映射表做前缀匹配。
# 依据：260727 那份文件里，自带品类列与字典有 30 处不一致，且同一 7 位前缀
# （如 5STPT03）在不同产品线上本来就分属不同品类 —— 前缀法有硬天花板，
# 表内列能直接绕开。用户拍板「差异项以表内为准」。
INLINE_CATEGORY_HEADERS = ("品类", "分类", "料品分类", "物料分类")


def normalize_category(val):
    """把表内品类列的值归一成成本口径的 11 类之一；认不出来返回 None。

    只认成本口径的取值 —— 表里填了别的东西（旧系统名、备注文字）时宁可不认，
    让该行回落字典，也不要凭空造出一个不在固定次序里的品类。
    """
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    s = CATEGORY_NAME_ALIAS.get(s, s)
    return s if s in CATEGORY_FIXED_ORDER else None


def find_inline_category_col(header):
    """在表头（列名列表，1-based 顺序）里找自带品类列；返回列号或 None。"""
    for i, name in enumerate(header, 1):
        if name in INLINE_CATEGORY_HEADERS:
            return i
    return None


# ---- 容量计算：电芯行 + 用量逐级连乘，且只走「标准」路径 ----
RE_CELL_AH = re.compile(r"(\d+(?:\.\d+)?)\s*Ah", re.I)
RE_CELL_V = re.compile(r"(\d+(?:\.\d+)?)\s*V(?!\w)", re.I)

# 名称里带这些词的多半不是电芯本体（电芯隔热垫、电芯泡棉…），别拿来算容量
# 【v1.1.7 补充】再加一批「模组/包」级别的词：`电芯模组`、`电池包` 是上一级装配体，
#   把它当一颗粒算会把容量放大成大礼包（软包电池那条尤其容易踩）。
CELL_NAME_NOISE = ("隔热", "泡棉", "隔板", "胶带", "标签", "护套", "支架", "托盘", "箱体", "盖板",
                   "模组", "电池包", "电池箱", "电池组", "电池柜", "电池架", "电池管理", "PACK")

# 名字里出现这两个词才有资格是电芯本体
CELL_NAME_KEYWORDS = ("电芯", "电池")


def is_battery_cell_body(code_val, name_val) -> bool:
    """
    判断是不是**电芯本体**（算容量只认本体）。

    与 is_battery_cell 的区别：后者是给「清价格」用的（宁滥勿缺），
    这里要求更严 —— 名称含「电芯」时还要排除隔热垫/泡棉之类的附属件，
    避免把「电芯隔热垫」的用量也算成一节电芯。

    【v1.1.7 补充】US5000 这类产品的电芯叫「A732_软包电池_3.2V/100Ah」，
    名字里是「电池」而不是「电芯」。但「电池」这个词太泛（电池采样线束、电池箱…），
    所以只写「电池」的行**必须自带电压与 Ah** 才认 —— 认错会把容量算飞。
    """
    code = str(code_val or "").strip().upper()
    if code.startswith("4CACL"):
        return True
    name = str(name_val or "").strip()
    up = name.upper()
    if not any(k in up for k in CELL_NAME_KEYWORDS):
        return False
    if any(k in up for k in CELL_NAME_NOISE):
        return False
    if "电芯" in up:
        return True
    return bool(RE_CELL_V.search(name) and RE_CELL_AH.search(name))


def parse_cell_spec(spec_text, name_text):
    """
    从电芯的「规格」解析 (电压V, 容量Ah)；规格解析不出来时从名称兜底。

    三级兜底，顺序不能反：
      1. 规格列里同时有 V 与 Ah                     -> 直接用；
      2. **名称里同时有 V 与 Ah**（A732_软包电池_3.2V/100Ah）-> 用名称里的；
      3. 真实数据里 `4CACL01-20013`（磷酸铁锂电芯-PCWX314）**全表规格为空**，
         所以再兜底：磷酸铁锂按 3.2V，名称里最后一串 2~3 位数字当作 Ah
         （…PCWX314 -> 314Ah、…LP392 -> 392Ah）。这条兜底用 M7、M1D 两族产品的
         标称容量交叉验证过（261.248 / 126.605，与标称 261 / 126 kWh 一致）。
    返回 (None, None) 表示识别不了，调用方会在总览里列出来提醒人工核对。
    """
    spec = str(spec_text or "")
    ah_list = RE_CELL_AH.findall(spec)
    v_list = RE_CELL_V.findall(spec)
    if ah_list and v_list:
        return float(v_list[0]), float(ah_list[0])

    name = str(name_text or "")
    # 【v1.1.7 补充】名称里直接写了电压与 Ah 的，最可靠，优先用：
    #   `A732_软包电池_3.2V/100Ah` -> (3.2, 100)
    ah_n = RE_CELL_AH.findall(name)
    v_n = RE_CELL_V.findall(name)
    if ah_n and v_n:
        return float(v_n[0]), float(ah_n[0])

    nums = re.findall(r"(\d{2,3})", name)
    if not nums:
        return None, None
    joined = (name + spec).upper()
    if "磷酸铁锂" in joined or "LFP" in joined:
        return 3.2, float(nums[-1])
    return None, None


def compute_capacity(ws, level_map, code_col, name_col, spec_col, type_col, qty_col, max_row,
                     qty_relative=False):
    """
    算出 BOM 的标称容量（Wh）。

        容量 = Σ_有效电芯行 [ 电压V × 容量Ah × 颗数 ]
        颗数 = 电芯的用量 ×（必要时乘各级父件用量）

    【用量口径】这张表用的是哪一列，直接决定要不要连乘（真实数据核对过）：
      - 「实际用量」是 **ERP 累计口径**：已经含了各级父件（M1D 电芯 9→63、M7 电芯 13→130，
        中间层的 7/5 都被算进去了）→ **直接用，不能再乘父件**，否则会重复放大（曾把 126kWh 算成 43425kWh）。
      - 「标准用量」是 **相对直接父件的口径** → 必须乘上各级父件的标准用量。
    qty_relative=False 表示取到的列是累计口径（实际用量）；True 表示相对口径（标准用量）。

    【关键规则，用户拍板】电芯只看「标准」路径：
      同一层里可能既有标准半成品、又有它的替代半成品，两边下面都挂着电芯
      （如 M1D：`M1D鹏程模组A_自动线` 是标准、`M1D鹏程模组A_手动线` 是替代）。
      替代的那条相当于标准的备份，**不参与容量计算**。
      判定实现：一条电芯行算数，当且仅当「它自己 + 它到根的每一个祖先」的
      子项类型都不等于「替代」。

    返回 (容量Wh, 明细list, 提示list)；明细用于人工核对（总览表里已不再输出，
    见 build_overview_sheet 的「v1.1.7 修订」说明），提示list 会以异常提示的形式进总览。
    """
    def _lv(r):
        v = level_map.get(r)
        return v if isinstance(v, int) and v < 999 else None

    def _ancestors(r):
        """向上取祖先行号（每层取最近的一个）。"""
        out = []
        cur_lv = _lv(r)
        if cur_lv is None:
            return out
        for j in range(r - 1, 1, -1):
            lj = _lv(j)
            if lj is None or lj >= cur_lv:
                continue
            if not out or _lv(out[-1]) > lj:
                out.append(j)
        out.reverse()
        return out

    def _ttype(r):
        if type_col is None:
            return ""
        return str(ws.cell(row=r, column=type_col).value or "").strip()

    def _qty(r):
        if qty_col is None:
            return None
        return parse_number(ws.cell(row=r, column=qty_col).value)

    capacity = 0.0
    detail = []
    warnings = []

    for r in range(2, max_row + 1):
        code = str(ws.cell(row=r, column=code_col).value or "").strip()
        name = str(ws.cell(row=r, column=name_col).value or "").strip()
        if not code or code == "合计":
            continue
        if not is_battery_cell_body(code, name):
            continue

        spec = ""
        if spec_col is not None:
            spec = str(ws.cell(row=r, column=spec_col).value or "").strip()

        anc = _ancestors(r)
        is_standard_path = (_ttype(r) != "替代") and all(_ttype(j) != "替代" for j in anc)

        mult = 1.0
        if qty_relative:
            for j in anc:
                q = _qty(j)
                if q:
                    mult *= q
        own_qty = _qty(r) or 0.0
        count = own_qty * mult

        volt, ah = parse_cell_spec(spec, name)
        wh = (volt * ah * count) if (volt and ah) else 0.0
        if is_standard_path:
            capacity += wh

        detail.append(dict(row=r, code=code, name=name, spec=spec,
                           volt=volt, ah=ah, qty=own_qty, count=count,
                           wh=wh, counted=is_standard_path))

        if is_standard_path and (volt is None or ah is None):
            warnings.append(f"{code} {name} 的规格里没有电压/容量，未能计入容量，请人工核对")

    return capacity, detail, warnings


def _find_col(header, names, default=None):
    for n in names:
        if n in header:
            return header.index(n) + 1
    return default


def build_overview_sheet(wb, data_ws, category_map, source_name="", generated_at=None,
                         capacity_override=None, inline_categories=None, use_formulas=True):
    """
    在 wb 里（重新）生成一张「总览」sheet：按**成本口径品类**汇总核算后的价格。

    版式（【v1.1.7 修订，9/24】按用户要求只留结果，不再铺说明文字）：
      ① 标题「成本分析（按品类汇总）」
      ② 异常提示 —— **只在有异常时才有这一块**（正常表一行都没有）：
         没读到品类映射表 / 没识别到电芯 / 电芯规格缺电压或容量
      ③ **主表：品类 / 总价（含税）/ WH成本** —— 固定 11 个品类按 sheet2 的次序输出，
         本期没有成本的品类显示「/」（不写 0，免得被读成「零成本」），最后一行总计
      ④ 未分类合计（总计 − Σ品类行）
      ⑤ 底部指标块：wh成本 / 容量 两行（照 sheet2 末尾）
      ⑥ 未分类清单：编码在映射表里匹配不到前缀的行，这些金额不进任何品类

    > 此前还有「产品名称 / 编码 / 数据来源 / 生成时间 | 容量(Wh) / 容量(kWh) / 单WH成本 /
    > 电芯颗数」信息块、「电芯构成明细」和「口径说明①~⑥」三大段，9/24 按用户要求全部去掉。
    > 那些元信息不再写进结果表，需要时由调用方从**返回值**里取
    > （capacity_wh / total / data_rows / categories / unmatched / n_inline / n_by_dict …）。

    口径：
      - **总价 = 该品类所有行「价税合计」之和，标准行与替代行都计入**
        （与 sheet2 对齐实测：只算标准行是 2030.58，会少 5.13）
      - **品类优先取表内自带品类列**（inline_categories，ERP 的「分类」列或人工表手填的
        「品类」列），表内为空的行才回落 `lookup_category()` 做最长前缀匹配；
        两处都匹配不到的不猜，进未分类清单
      - WH成本 = 该品类总价 ÷ 容量(Wh)

    :param inline_categories: 【v1.1.7 新增】{料品编码: 品类}，来自数据表自带的品类列。
                              传 None 或空 dict 时行为与不带此参数完全一致（纯字典口径）。
    """
    header = [str(data_ws.cell(row=1, column=c).value or "").strip()
              for c in range(1, data_ws.max_column + 1)]
    _ic = find_inline_category_col(header)
    inline_col_name = header[_ic - 1] if _ic else None

    code_col = _find_col(header, ["料品编码", "子项编码", "物料编码", "物料号"], 3)
    name_col = _find_col(header, ["料品名称", "子项名称", "物料名称", "品名"], 5)
    spec_col = _find_col(header, ["规格"])
    type_col = _find_col(header, ["子项类型", "类型"])
    level_col = _find_col(header, ["展开级别", "层级", "级别"], 2)
    qty_col = _find_col(header, ["实际用量", "实际耗用", "用量", "数量", "标准用量"])
    amount_col = _find_col(header, ["价税合计", "金额"])
    # 用量口径：「标准用量 / 基本用量」是相对直接父件的，要连乘；「实际用量」是 ERP 累计口径，直接用
    qty_name = header[qty_col - 1] if qty_col else ""
    qty_relative = qty_name in ("标准用量", "基本用量")
    if amount_col is None:
        raise ValueError("表头里找不到「价税合计」列，无法生成总览")

    # 真实最后一行（不能写死 ws.max_row，见 sheet_real_last_row）
    max_row = sheet_real_last_row(data_ws)

    # ---- 【v1.1.7 新增】主表金额写成 SUMIF 公式，改品类即时联动 ----
    #  数据表里既然有「品类」列（程序自动写出来的、且带下拉），总览就该**引用**它而不是
    #  抄一份静态数字 —— 否则用户在数据表里把某行品类从「辅材」改成「结构」之后，
    #  总览还是旧数，得整份重跑，很容易忘。
    #  公式形状：SUMIF(数据表!品类列, 总览的品类名, 数据表!价税合计列)，0 显示「/」。
    amount_col_letter = get_column_letter(amount_col) if amount_col else None
    _cat_col_idx = find_inline_category_col(header)
    use_formula = bool(use_formulas and _cat_col_idx and amount_col_letter)
    rng_cat = rng_amt = None
    #  【区间末端】必须落在**最后一条数据行**上，不能是 max_row。
    #   max_row 是「合计」行，它自己的价税合计也是个合计值 → 把它圈进 SUM/SUMIF 里，
    #   等于把总数再加一遍：260831 实测 总计 2035.71718 变成 4071.43436（正好 2 倍）。
    #   下面等 data_rows 算出来再拼区间，_last 就是最后一条数据行。

    # 层级映射（与主流程同一套解析口径）
    level_map = {}
    for r in range(2, max_row + 1):
        raw = data_ws.cell(row=r, column=level_col).value
        digits = "".join(filter(str.isdigit, str(raw))) if raw is not None else ""
        level_map[r] = int(digits) if digits else 999

    # 数据行（跳过合计行与空行）
    data_rows = []
    for r in range(2, max_row + 1):
        v = data_ws.cell(row=r, column=code_col).value
        if v is None:
            continue
        code = str(v).strip()
        if not code or code == "合计":
            continue
        data_rows.append(r)
    if not data_rows:
        raise ValueError("表里没有数据行，无法生成总览")

    # 公式区间：第 2 行 → 最后一条数据行（合计行被 data_rows 排除掉了，天然不会被圈进来）
    if use_formula:
        _ref = "'%s'" % str(data_ws.title).replace("'", "''")
        _cl = get_column_letter(_cat_col_idx)
        _last = data_rows[-1]
        rng_cat = f"{_ref}!${_cl}$2:${_cl}${_last}"
        rng_amt = f"{_ref}!${amount_col_letter}$2:${amount_col_letter}${_last}"

    root_row = data_rows[0]
    root_code = str(data_ws.cell(row=root_row, column=code_col).value or "").strip()
    root_name = str(data_ws.cell(row=root_row, column=name_col).value or "").strip()

    # ---- 容量 ----
    capacity, cell_detail, cell_warnings = compute_capacity(
        data_ws, level_map, code_col, name_col, spec_col, type_col, qty_col, max_row,
        qty_relative=qty_relative)
    if capacity_override is not None:
        capacity = float(capacity_override)

    # ---- 按「成本口径品类」汇总 ----
    # 口径（与成本分析基准表 sheet2 逐格对齐）：该品类**所有行**的「价税合计」直接相加 ——
    # 标准和替代行都计入（实测：只算标准行是 2030.58，会少 5.13）。
    # 品类取值顺序：【表内自带品类列】 > 【映射表最长前缀匹配】 > 未分类清单。
    inline = {}
    for k, v in (inline_categories or {}).items():
        cat0 = normalize_category(v)
        if k and cat0:
            inline[str(k).strip()] = cat0
    agg = OrderedDict()      # 品类 -> [金额, 行数]
    unmatched = []
    total = 0.0
    n_inline = n_by_dict = 0
    for r in data_rows:
        code = str(data_ws.cell(row=r, column=code_col).value or "").strip()
        amt = parse_number(data_ws.cell(row=r, column=amount_col).value) or 0.0
        total += amt
        # 品类取值优先级与公式一致：数据表「品类」列（唯一事实来源） > 表内映射 > 字典
        cat = None
        if _cat_col_idx:
            cat = normalize_category(data_ws.cell(row=r, column=_cat_col_idx).value)
        if not cat:
            cat = inline.get(code)
        if cat:
            n_inline += 1
        else:
            cat = lookup_category(category_map, code)
            if cat:
                n_by_dict += 1
        if cat is None:
            if abs(amt) > 1e-12:
                unmatched.append((code, str(data_ws.cell(row=r, column=name_col).value or "").strip(), amt))
            continue
        rec = agg.setdefault(cat, [0.0, 0])
        rec[0] += amt
        rec[1] += 1

    # 固定 11 类的次序（照 sheet2）；字典里出现的新品类接在已知品类之后，不丢
    known = [c for c in CATEGORY_FIXED_ORDER]
    extra = [c for c in agg if c not in known]
    cat_order = known + extra

    # ---- 写 sheet ----
    sheet_title = "总览"
    if sheet_title in wb.sheetnames:
        del wb[sheet_title]
    ws = wb.create_sheet(sheet_title)

    c_head = PatternFill("solid", start_color="0066CC")
    c_sub = PatternFill("solid", start_color="EAF1FB")
    c_total = PatternFill("solid", start_color="D6E4F7")
    c_mini = PatternFill("solid", start_color="E2E8F0")
    thin = Side(style="thin", color="BFC9D6")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    f_title = Font(name="微软雅黑", size=13, bold=True, color="1E293B")
    f_head = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    f_label = Font(name="微软雅黑", size=10, bold=True, color="475569")
    f_text = Font(name="微软雅黑", size=10, color="1E293B")
    f_note = Font(name="微软雅黑", size=9, color="64748B")
    f_total = Font(name="微软雅黑", size=10, bold=True, color="0F172A")

    def put(r, c, val, font=None, fill=None, align=None, fmt=None, border=False):
        cell = ws.cell(row=r, column=c)
        cell.value = val
        if font:
            cell.font = font
        if fill:
            cell.fill = fill
        if align:
            cell.alignment = align
        if fmt:
            cell.number_format = fmt
        if border:
            cell.border = box
        return cell

    al_w = Alignment(horizontal="left", vertical="center")
    al_c = Alignment(horizontal="center", vertical="center")
    al_r = Alignment(horizontal="right", vertical="center")
    al_w_top = Alignment(horizontal="left", vertical="top", wrap_text=False)

    gen_at = generated_at or datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    l2_decimal, l3_decimal = ("#,##0.0000", None)
    # 金额格式不固定小数位（`#` 不补零）—— 成本分析基准表里的值小数位不一
    # （491.77748 / 67.25 / 191.2127 并存），固定 4 位会把 491.77748 显示成 491.7775，与基准表对不上。
    money_fmt = "#,##0.######"
    # WH成本同理：基准表存的是完整值（0.101428829520089），固定 6 位会截断。
    # 这里不 round、只放宽格式 —— Excel 自己按 15 位有效数字显示，正好与基准表一致。
    wh_fmt = "0.#################"

    r = 1
    put(r, 1, "成本分析（按品类汇总）", f_title)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    ws.row_dimensions[r].height = 30
    r += 2

    # 【v1.1.7 修订，9/24】这里原先有「产品名称 / 编码 / 数据来源 / 生成时间 |
    #   容量(Wh) / 容量(kWh) / 单WH成本 / 电芯颗数」信息块与「电芯构成明细」两段，
    #   按用户要求全部去掉 —— 结果表只留结论，元信息改由函数返回值带给调用方。
    #   只留下**异常提示**：正常表一行都不出现；出现就说明这份表有问题、需要人看一眼。
    warn_font = Font(name="微软雅黑", size=10, color="C00000")

    def _warn(text, font=None):
        nonlocal r
        put(r, 1, text, font or warn_font)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        r += 1

    if not category_map and not inline:
        _warn(f"⚠ 未能读到品类映射表「{CATEGORY_DICT_NAME}」，且本表没有自带品类列，"
              f"本次未做分类汇总。已查找以下位置：")
        for line in describe_category_dict_search().splitlines():
            _warn(line, f_note)
        _warn("   把映射表放到「程序同目录」即可（exe 旁边），"
              "或在 cleaner_config.json 里用 category_dict_path 指定完整路径。", f_note)
    if not cell_detail:
        _warn("⚠ 本表未识别到电芯（4CACL* / 名称含「电芯」的物料），容量为 0，单WH成本以「/」表示。")
    for w in cell_warnings:
        _warn(f"⚠ {w}")
    r += 1

    # ---- 主表（版式与成本分析基准表 sheet2「成本分析」一致）----
    head_row = r
    for ci, name in enumerate(["品类", "总价（含税）", "WH成本"], 1):
        put(r, ci, name, f_head, c_head, al_c, border=True)
    ws.row_dimensions[r].height = 24
    r += 1

    cat_first_row = r
    # 底部「容量」单元格的行号 —— 版式是确定的：
    #   表头 R → N 个品类行 → 总计 → 未分类合计 → 空行 → wh成本 → 容量
    #   => 容量在第 R + N + 5 行。先算出来，品类行的 WH成本 公式才能引用它。
    cap_row = head_row + len(cat_order) + 5
    for cat in cat_order:
        put(r, 1, cat, f_text, None, al_w, border=True)
        if use_formula:
            # 总价：SUMIF 到数据表的「品类」列；0 显示「/」（免得被读成「零成本」）
            put(r, 2, f'=IF(SUMIF({rng_cat},$A{r},{rng_amt})=0,"/",SUMIF({rng_cat},$A{r},{rng_amt}))',
                f_text, None, al_r, money_fmt, border=True)
            # WH成本：本行总价 ÷ 容量；总价是「/」文本时 ISNUMBER 为假 -> 同样显示「/」
            put(r, 3, f'=IF(ISNUMBER($B{r}),$B{r}/$B${cap_row},"/")',
                f_text, None, al_r, wh_fmt, border=True)
        else:
            amt = agg.get(cat, [0.0, 0])[0]
            if abs(amt) <= 1e-12:
                # 本期没有该品类的成本 -> 显示「/」而不是 0（与 sheet2 一致，也免得被读成「零成本」）
                put(r, 2, "/", f_text, None, al_c, border=True)
                put(r, 3, "/", f_text, None, al_c, border=True)
            else:
                put(r, 2, round(amt, 6), f_text, None, al_r, money_fmt, border=True)
                if capacity > 0:
                    put(r, 3, amt / capacity, f_text, None, al_r, wh_fmt, border=True)
                else:
                    put(r, 3, "/", f_text, None, al_c, border=True)
        r += 1
    cat_last_row = r - 1

    put(r, 1, "总计", f_total, c_total, al_w, border=True)
    if use_formula:
        put(r, 2, f"=SUM({rng_amt})", f_total, c_total, al_r, money_fmt, border=True)
    else:
        put(r, 2, round(total, 6), f_total, c_total, al_r, money_fmt, border=True)
    total_row = r
    if use_formula or capacity > 0:
        put(r, 3, f'=IF(ISNUMBER($B{total_row}),$B{total_row}/$B${cap_row},"/")',
            f_total, c_total, al_r, wh_fmt, border=True)
    else:
        put(r, 3, "/", f_total, c_total, al_c, border=True)
    r += 1

    # 未分类合计（动态）：总计 − Σ品类行。数据表里改了品类，这一行会实时告诉你还剩多少没归类。
    put(r, 1, "未分类合计（随数据表品类调整实时变化）", f_note, None, al_w)
    put(r, 2, (f"=$B${total_row}-SUM($B${cat_first_row}:$B${cat_last_row})" if use_formula
               else round(total - sum(agg.get(c, [0.0, 0])[0] for c in cat_order), 6)),
        f_note, None, al_r, money_fmt)
    r += 2

    # ---- 底部指标块（照 sheet2 末尾的 wh成本 / 容量 两行）----
    put(r, 1, "wh成本", f_label, None, al_w)
    put(r, 2, (f'=IF($B${cap_row}>0,$B${total_row}/$B${cap_row},"/")' if use_formula
               else ((total / capacity) if capacity > 0 else "/")),
        f_text, None, al_r, wh_fmt if (use_formula or capacity > 0) else None)
    r += 1
    put(r, 1, "容量", f_label, None, al_w)
    put(r, 2, round(capacity, 4), f_text, None, al_r, money_fmt)
    r += 2

    # ---- 未分类清单（映射表覆盖不到的行，列出来让用户补字典）----
    if unmatched:
        put(r, 1, f"未分类清单（料品编码在「{CATEGORY_DICT_NAME}」里匹配不到前缀，且源表也没给品类，共 {len(unmatched)} 行 / "
                  f"{round(sum(u[2] for u in unmatched), 4)} 元 —— 这些金额未计入上表任何品类，"
                  f"在数据表「品类」列里选一个类别即可计入）", f_label)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        r += 1
        for ci, name in enumerate(["料品编码", "料品名称", "金额（含税）"], 1):
            put(r, ci, name, f_head, c_mini, al_c, border=True)
            ws.cell(row=r, column=ci).font = Font(name="微软雅黑", size=10, bold=True, color="1E293B")
        r += 1
        for code, name, amt in sorted(unmatched, key=lambda x: -x[2]):
            put(r, 1, code, f_text, None, al_w, border=True)
            put(r, 2, name, f_text, None, al_w, border=True)
            put(r, 3, round(amt, 6), f_text, None, al_r, money_fmt, border=True)
            r += 1
        r += 1

    # 【v1.1.7 修订，9/24】这里原先有「口径说明：①…⑥」一整段（金额口径 / 品类判定规则 /
    #   容量口径 / 电芯只算标准路径 / WH成本与品类次序 / 活公式说明 / 未分类清单是快照），
    #   按用户要求整段去掉 —— 结果表只留数字，不再铺说明文字。
    #   上面「未分类合计」那一行已经承担了「当前还剩多少没归类」的信息；
    #   字典路径等排障信息只在真出问题时，由上面的「②异常提示」输出。

    for col_letter, width in (("A", 30), ("B", 22), ("C", 18), ("D", 20), ("E", 12)):
        ws.column_dimensions[col_letter].width = width
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = ws.cell(row=head_row + 1, column=1)

    # 【v1.1.7 修订】元信息（产品名称/编码/来源/生成时间）不再写进总览表，
    #   需要的话从这里取；capacity_wh 与 total 也一并回给调用方。
    return dict(capacity_wh=capacity, total=total, data_rows=len(data_rows),
                categories=len(agg), l1_count=len(cat_order),
                unmatched=len(unmatched), total_row=total_row, capacity_warnings=cell_warnings,
                n_inline=n_inline, n_by_dict=n_by_dict, inline_col=inline_col_name,
                root_code=root_code, root_name=root_name,
                source_name=source_name, generated_at=gen_at)


# ---- ERP 导出数据表识别：表头行不再写死第 38 行 ----
# 【v1.1.7 修正】真实数据有两种导出模板，表头位置不同，写死行号会把表头删掉：
#   · 25 / 26 列模板 —— 表头在第 38 行（上面 37 行是产品信息、标题与空行；真实数据 24 份都是这种）；
#   · 13 列模板   —— 表头在第 1 行（只保留展开级别/料品编码/子项类型/分类/用量/价格等关键列，
#                    260727 文件里的 US5000 sheet 就是这种）。
# 统一改成「扫前 120 行找同时含这三个列名的行」，两种模板都对得上。
DATA_HEADER_KEYWORDS = ("子项类型", "含税单价", "价税合计")
DATA_HEADER_SCAN_LIMIT = 120


def sheet_header_row(ws, keywords=DATA_HEADER_KEYWORDS, scan_limit=DATA_HEADER_SCAN_LIMIT):
    """在一张 sheet 里找出「ERP 导出模板」的表头行号；找不到返回 None。"""
    if ws is None:
        return None
    limit = min(ws.max_row or 0, scan_limit)
    last_col = ws.max_column or 0
    for r in range(1, limit + 1):
        vals = {str(ws.cell(row=r, column=c).value or "").strip()
                for c in range(1, last_col + 1)}
        if all(k in vals for k in keywords):
            return r
    return None


def list_data_sheets(wb):
    """列出工作簿里所有「ERP 导出模板」sheet 的 (sheet名, 表头行号)，按工作簿内顺序。"""
    out = []
    for name in wb.sheetnames:
        hr = sheet_header_row(wb[name])
        if hr is not None:
            out.append((name, hr))
    return out


def clean_single_excel(file_path: str, output_path: str, keep_all_prices: bool = False,
                       keep_lowest: bool = False, make_summary: bool = False,
                       sheet_name: str = None, drop_other_data_sheets: bool = False):
    """
    :param keep_all_prices: 是否保留所有含税单价
                            True  —— 含税单价列不做删减（整组均无取值者除外），
                                     价税合计只保留被取用行的数据；
                            False —— 含税单价与价税合计同步按规则清空（v1.1.4 行为）
    :param keep_lowest:     是否按最低价核算
                            True  —— 同一组的标准料与替代料中，取含税单价最低的一行作为取用行；
                            False —— 原规则：取组内第一个有价格的物料（标准优先）
    :param make_summary:    【v1.1.7 新增 / v1.1.8 起联动品类列】是否在输出文件里多出
                            一张「总览」sheet，并把品类值写进数据表的「品类」列（带下拉）
                            True  —— 按品类字典汇总核算后的价格，算出容量与单 WH 成本
                                     （详见 build_overview_sheet），同时补「品类」列；
                            False —— 输出与 v1.1.6 完全一致（只有数据表、不加「品类」列，
                                     表内自带的品类/分类列也不补值、不挂下拉）
    :param sheet_name:      【v1.1.7 新增】指定处理工作簿里的哪一张 sheet。
                            None —— 自动找：工作簿里只有一张 ERP 导出表时用它，
                                    一张都找不到或多于一张都会抛 ValueError（批量请走 clean_workbook）
    :param drop_other_data_sheets: 【v1.1.7 新增】True 时把工作簿里**其他** ERP 导出表删掉。
                            只在「一个工作簿里有 2 张以上导出表、每张各出一份文件」时用，
                            这样每份输出里只有本次清洗的那张数据表 + 它的总览，
                            不会出现「同一份文件里另一张数据表没清洗」的误导。

    被取用行的价税合计（两种模式都生效）不再沿用原始数据的值，一律按公式重算：
        价税合计 = 含税单价 × 数量
    其中数量在该行被取用为替代料时，已先同步为同组标准料的数量。
    小数位与含税单价保持一致（单价 4 位小数 -> 金额同样 4 位；单价不足 2 位时按 2 位保留），
    四舍五入（Excel 口径）。
    仅当该行含税单价为正数、且数量列可解析出数值时才重算，否则保持原值。

    【v1.1.8】USD 折算（常开，界面上没有开关）：
      「币种」列值为 USD 的行，含税单价与价税合计都 ×1.13 —— ERP 里 USD 结算的金额是
      不含税的，乘完才是含税口径（13% 税率）。折算在第 8 步取价**之前**完成，所以
      「按最低价核算」比的是折算后的含税单价；折算后的价税合计仍由第 10.8 步按
      「含税单价 × 数量」重算，所以含税单价与价税合计都**恰好**是原值的 1.13 倍
      （单价按「原位数 + 2 位」修约，十进制下 ×1.13 最多多两位小数，属无损）。
      表里没有「币种」列时整段跳过。

    【v1.1.6】另外两件事：
      - 列处理：保留「采购时间」「币种」两列，删除「生效日期」列
        （原表里“采购时间”就是最近一次采购时间，替代原来的生效日期）；
      - 颜色标注：PCBA 本体行及其全部下级行的「料品编码」「料品名称」涂浅蓝，
        便于核查整块 PCBA 的物料成本（价格列不动，保留黄/橙成本高亮）。
        若 PCBA 本身就是这份 BOM 的顶层成品（整表都是它的下级），则不涂 —— 没有区分度。
    """
    wb = openpyxl.load_workbook(file_path)

    # 0. 【v1.1.7 新增】选表：一个工作簿里可能有 0 / 1 / 多张 ERP 导出表
    if sheet_name is not None:
        if sheet_name not in wb.sheetnames:
            wb.close()
            raise ValueError(f"工作簿里没有名为「{sheet_name}」的 sheet，"
                             f"现有：{'、'.join(wb.sheetnames)}")
        ws = wb[sheet_name]
    else:
        _cand = list_data_sheets(wb)
        if not _cand:
            wb.close()
            raise ValueError(
                "没有找到 ERP 导出模板的表头行（需要同一行里同时出现"
                f"「{'」「'.join(DATA_HEADER_KEYWORDS)}」三个列名）。"
                f"当前工作簿的 sheet：{'、'.join(wb.sheetnames)}")
        if len(_cand) > 1:
            wb.close()
            raise ValueError(
                f"工作簿里有 {len(_cand)} 张 ERP 导出表（{'、'.join(n for n, _ in _cand)}），"
                "无法自动确定处理哪一张 —— 批量处理请走 clean_workbook()，"
                "或显式传 sheet_name。")
        ws = wb[_cand[0][0]]

    # 0.5 一个工作簿出多份文件时，只留本次的这张数据表
    if drop_other_data_sheets:
        for _n, _hr in list_data_sheets(wb):
            if _n != ws.title:
                del wb[_n]

    # 表头行：25/26 列模板在第 38 行，13 列模板在第 1 行，按列名自动定位（原先写死 37 行）
    header_row = sheet_header_row(ws)
    if header_row is None:
        wb.close()
        raise ValueError(f"sheet「{ws.title}」里找不到 ERP 导出模板的表头行"
                         f"（需要同时含「{'」「'.join(DATA_HEADER_KEYWORDS)}」）。")

    # 1. 清除图片
    if hasattr(ws, '_images'):
        ws._images.clear()

    # 2. 解除表头行之前所有行的合并（原写死「前 37 行」）
    merged_ranges = list(ws.merged_cells.ranges)
    for merged_cell in merged_ranges:
        if merged_cell.min_row < header_row:
            ws.unmerge_cells(str(merged_cell))

    # 3. 删除表头行之前的所有行（38 行表头 → 删 37 行；第 1 行表头 → 一行都不删）
    if header_row > 1:
        ws.delete_rows(1, header_row - 1)

    # 4. 解除当前第 1 行（表头）的合并单元格
    header_merged = list(ws.merged_cells.ranges)
    for merged_cell in header_merged:
        if merged_cell.min_row == 1:
            ws.unmerge_cells(str(merged_cell))

    # 5. 【按表头名称动态删除列】：精准删除“标准用量”，保留“实际用量”
    # 【v1.1.6 调整】
    #   - 保留「采购时间」（了解最新采购时间），删除「生效日期」—— 采购时间列替代生效日期列
    #   - 「币种」列保留（不再删除）
    # 需删除的目标表头列表
    target_delete_headers = [
        "标准用量", "基本用量",
        "子项项次", "类型", "成品编码", "替代类型",
        "是否生效", "生效日期", "失效日期",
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

    # 【v1.1.7 修正】不能写死 ws.max_row —— 有些 sheet 的维度被格式撑到 1048576
    # （260727 的 US5000 就是），拿它去 range() 会创建上百万个空 Cell 直接卡死。
    max_row = sheet_real_last_row(ws)
    if max_row < 2:
        raise ValueError("表格数据行为空")

    # 6.5 【v1.1.7 新增】把表内自带的品类列读成 {料品编码: 品类}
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
            _safe_print(f"  · 检测到表内品类列「{header[inline_cat_col - 1]}」，"
                        f"{len(inline_categories)} 个料品带品类（将优先于品类映射表）")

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

    # 7.5 【v1.1.8 新增】USD 折算：币种 = USD 的行，含税单价与价税合计都 × USD_TAX_FACTOR
    #      插入位置是刻意的（第 8 步取价之前、第 9.5 步备份之前）：
    #        · 早于第 8 步 —— 「按最低价核算」是拿含税单价横向比价，USD 行是不含税金额，
    #          不先折算就会因为数字偏小假性胜出；先折算才同口径。
    #        · 早于第 9.5 步 —— 勾选「保留所有含税单价」时会备份原始单价，第 10.5 步
    #          拿它还原含税单价；插在备份之后，折算结果会被原样冲掉。
    #      这里乘过 1.13 的价税合计只是兜底：第 10.8 步仍按「含税单价 × 数量」统一重算
    #      （只有数量/单价缺失、重算不了的行才沿用此处乘好的值），所以两种路径下
    #      结果都恰好是原值的 1.13 倍。单价按「原位数 + 2 位」修约（无损，见下）。
    currency_col = None
    for _kw in ["币种", "货币", "币别", "结算币种"]:
        if _kw in header:
            currency_col = header.index(_kw) + 1
            break

    n_usd_rows = 0
    if currency_col is None:
        _safe_print("  · 表里没有「币种」列，跳过 USD 折算")
    else:
        for r in range(2, max_row + 1):
            cur_val = ws.cell(row=r, column=currency_col).value
            cur_str = str(cur_val if cur_val is not None else "").strip().upper()
            if cur_str not in USD_CURRENCY_ALIASES:
                continue
            price_cell = ws.cell(row=r, column=price_col)
            _p = parse_number(price_cell.value)
            if _p is not None:
                # 【小数位】按「原单价位数 + 2」修约：
                #   十进制下 ×1.13 = ×113/100，乘积最多只多出 2 位小数，
                #   所以保留 orig+2 位是**无损**的（结果恰好等于真值），
                #   同时顺手抹掉浮点尾巴（17.65244*1.13 -> 19.9472572）。
                #   不这样做的话，金额会与「原值 × 1.13」差半个末位。
                #   注：×1.3 时代只需 +1 位（×13/10）；换成 1.13 后分母是 100，故 +2。
                price_cell.value = round_like_price(_p * USD_TAX_FACTOR, price_cell.value,
                                                    decimals_of(price_cell.value) + 2)
            amount_cell = ws.cell(row=r, column=amount_col)
            _a = parse_number(amount_cell.value)
            if _a is not None:
                # 金额的小数位参照**折算后的含税单价**（与第 10.8 步同一口径）——
                # 不能拿金额自己当参照：Excel 存下来的金额常带浮点尾巴
                # （如 353.04879999999997），按它取位数会把这个尾巴保留下来。
                amount_cell.value = round_like_price(_a * USD_TAX_FACTOR, price_cell.value)
            n_usd_rows += 1
        _safe_print(f"  · 币种=USD 的 {n_usd_rows} 行已按 ×{USD_TAX_FACTOR} 折算"
                    f"（含税单价 + 价税合计，列「{header[currency_col - 1]}」）")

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

    # 10.9 【v1.1.6 新增】PCBA 及其下属物料颜色标注
    #      目的：一块 PCBA 的成本是由它下面一堆料件累加出来的，核查时要能一眼圈出
    #            “这块板子一共涉及哪些物料”。所以把 PCBA 本体行 + 其全部下级行的
    #            「料品编码」「料品名称」两列涂浅蓝。
    #      为什么只涂这两列：含税单价 / 价税合计 上已经有黄色（取用替代料）和
    #            橙色（整组无值）两种成本高亮，涂到那里会把它们盖掉。
    #      例外：PCBA 本身就是这份 BOM 的顶层成品时（表格第一行数据行，如
    #            260901-2PCBA01-xxxxx.xlsx 这类整份就是一块板子的报表），它的
    #            “全部下级”就是整张表，涂了等于全表变蓝、没有区分度 —— 跳过不涂。
    #            这种情况表内更深的 PCBA（板子上的子模块）照旧正常标注。
    #      放在最后一步执行，保证不会反过来被其它步骤覆盖。
    pcba_fill = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
    pcba_rows = set()
    for r in range(2, max_row + 1):
        code_val = ws.cell(row=r, column=code_col).value
        name_val = ws.cell(row=r, column=name_col).value
        if not is_pcba_part(code_val, name_val):
            continue
        if r == 2:
            continue                        # 顶层成品就是 PCBA -> 整表都是它的下级，不涂
        pcba_rows.add(r)                                              # PCBA 本体行
        pcba_rows.update(get_subordinate_rows(r, max_row, level_map))  # 及其所有下级

    for r in sorted(pcba_rows):
        ws.cell(row=r, column=code_col).fill = pcba_fill
        ws.cell(row=r, column=name_col).fill = pcba_fill

    # 10.95 【v1.1.7 新增 / v1.1.8 起跟随「核算总览」开关】自动输出「品类」列 + 下拉可选
    #       目的：以前品类要靠人工在源表里填；现在程序按规则自己算一列写出来，
    #             并且做成**下拉**（Excel 数据验证），人工复核时直接选、不用手打，
    #             避免把「辅材」打成「辅材 」这类脏值让总览漏统计。
    #       取值顺序与总览一致：表内自带品类列（inline_categories） > 品类映射表前缀匹配。
    #       源表本来就有品类列（ERP「分类」/人工表「品类」）时不搬家，就地补齐空值；
    #       没有就在末尾追加一列。
    #       新建列是「凭空多出来」的，没有源表样式（看着没框线、字体也对不上），
    #       样式统一放到第 11.2 步（auto_fit_sheet 之后）照抄左邻列，这里只写值。
    #       【v1.1.8 修订】整段只在勾选「核算总览」时执行 —— 不勾总览的报表不该被
    #             多加一列「品类」（列清单跟 v1.1.6 完全一致，交给下游工具时不会
    #             因为多一列而错位）。源表本来就自带品类列时不增不减，但同样只在
    #             勾了总览时才补写空值 + 挂下拉。
    category_entries = []
    category_col = find_inline_category_col(header)
    cat_col_created = False
    if make_summary:
        category_entries = load_category_dict()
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
            cell = ws.cell(row=r, column=category_col)
            cell.value = cat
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
            pass          # 下拉只是便利功能，失败不影响数据表

    # 11. 尾行合计公式与列宽适配
    sum_row = max_row + 1
    amount_col_letter = get_column_letter(amount_col)
    ws.cell(row=sum_row, column=type_col).value = "合计"
    ws.cell(row=sum_row, column=amount_col).value = f"=SUM({amount_col_letter}2:{amount_col_letter}{max_row})"

    auto_fit_sheet(ws)

    # 11.2 【v1.1.7 修正】给自动新建的「品类」列补齐表格样式
    #      新建的列在源表里并不存在，不带任何样式 —— 表现是「没有框线、字体也对不上」，
    #      跟左边 12 列摆在一起很扎眼。
    #      做法：把**左邻列**（源表最后一列）的字体 / 边框 / 对齐照抄过来，这样无论源表用
    #            Calibri 还是微软雅黑、细线还是双线，新列都自动跟它一致，不必写死样式。
    #      只抄这三项 + 表头底纹，不抄价格列上的成本高亮（见下），也不抄数字格式 ——
    #            价格列带黄色（取用替代料）/ 橙色（整组无值）高亮，品类是文本，
    #            抄过来会变成花斑，还会把金额的显示格式串进来。
    #      为什么放在这里而不是第 10.95 步：auto_fit_sheet 会把全表对齐重刷一遍，
    #            提前设好的对齐会被它盖掉，抄到的也不是源表真实样式。
    #      源表本来就带品类列（ERP「分类」/人工表「品类」）时整段跳过 —— 它有自己的样式。
    #      【v1.1.8 修订】配合第 10.95 步：不勾总览就没有新建列，这里自然整段不执行。
    if make_summary and cat_col_created:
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

    # 11.5 【v1.1.7 新增】总览 sheet：按「成本口径品类」汇总 + 容量 / 单WH成本
    #      勾选了「核算总览」才生成；生成失败不影响数据表本身（异常写进总览里提示）
    #      品类取值顺序：表内自带品类列（inline_categories） > 品类映射表前缀匹配
    #      主表金额写成 SUMIF 公式（引用数据表的品类列 / 价税合计列）——
    #      这样在数据表里改一个品类，「总览」的金额会自动跟着变，不用重新跑一遍。
    if make_summary:
        try:
            build_overview_sheet(wb, ws, category_entries,
                                 source_name=os.path.basename(str(output_path)),
                                 inline_categories=inline_categories)
        except Exception as e:
            try:
                if "总览" in wb.sheetnames:
                    del wb["总览"]
                err_ws = wb.create_sheet("总览")
                err_ws.cell(row=1, column=1).value = f"总览生成失败：{e}"
            except Exception:
                pass

    wb.save(output_path)


# ================= 3. 选项说明文案（鼠标悬浮在「?」上时显示） =================
HELP_PRICE_TITLE = "保留所有含税单价"
HELP_PRICE_TEXT = (
    "含税单价列不做删减（保留原始单价）；价税合计只保留被取用行的数据。\n"
    "例外：若某组的标准料及其替代料都没有取到价格，该组含税单价同样不保留。"
)

HELP_LOWEST_TITLE = "按最低价核算"
HELP_LOWEST_TEXT = (
    "同一组的标准料与替代料放在一起比价，取含税单价最低的一行作为取用行（价格相同取靠前的一行）；\n"
    "未取用的替代料及其下级价格照旧清空。\n"
    "取到替代料的价格时，该替代料的数量会自动对齐同组标准料的数量。\n"
    "「币种 = USD」的行会先 ×1.13 折算成含税口径，再参与比价。"
)

HELP_SUMMARY_TITLE = "核算总览"
HELP_SUMMARY_TEXT = (
    "勾选后，每份核算结果里会多出一张「总览」sheet，并给数据表补一列「品类」（带下拉）；"
    "不勾选则数据表保持原来的列，不添加「品类」列、也不改动表里自带的品类/分类列。\n\n"
    "【汇总方式】按「成本口径品类」汇总，固定 11 类、次序固定：\n"
    "  PCBA / 包材 / 电气 / 电芯 / 辅材 / 结构 / 连接器 / 铜铝排 / 线束 / 消防 / 集成母排。\n"
    "总价 = 该品类所有行「价税合计」之和（标准行与替代行都计入）；"
    "本期没有成本的品类显示「/」。\n"
    "品类从哪来：优先用表里自带的品类列（ERP 的「分类」列 / 人工表手填的「品类」列）；"
    "表里没有或为空的行，才拿料品编码去「品类映射-成本口径.xlsx」做最长前缀匹配"
    "（完整编码 → 7 位「-」前整段 → 5 位兜底）；都匹配不到的不做猜测性归类，"
    "而是列进总览的「未分类清单」，补表内列或往映射表里加一行即可生效。\n\n"
    "【品类列可选可改】勾选后，结果的数据表里会自动补一列「品类」并带下拉（11 类任选）；"
    "源表本来就带品类/分类列的，直接在原列上补齐空值、不多加列。"
    "把某一行的品类改成别的，总览里的各类金额、WH成本、总计、未分类合计会立刻跟着变"
    "（总览用的是活公式，不用重新跑脚本）。\n\n"
    "【容量】= Σ 电芯行[ 电压 × 容量Ah × 颗数 ]。颗数按用量列的口径取：\n"
    "  · 若表里是「实际用量」——这是 ERP 累计口径，已经含了各级父件，直接用，不再连乘；\n"
    "  · 若表里是「标准用量 / 基本用量」——这是相对直接父件的口径，要乘上各级父件用量。\n"
    "电芯只算「标准」路径 —— 同一层里替代半成品下的电芯（如 …_手动线 之于 …_自动线）不计入容量。\n\n"
    "【WH成本】= 该品类总价 ÷ 容量(Wh)，单位 元/Wh。\n\n"
    "品类映射表默认从脚本同目录 / D:\\工作\\成本核算-脚本版\\_品类映射 / 桌面 依次查找，"
    "也可以在 cleaner_config.json 里用 category_dict_path 指定。"
)

HELP_COMMON_TITLE = "价税合计 / 输出列 / PCBA 标注"
HELP_COMMON_TEXT = (
    "【两个选项都不勾（默认）】含税单价与价税合计同步按规则取用组内首个有价格的物料（标准优先）；"
    "未被取用的物料两列均清空。\n\n"
    "【价税合计】被取用行的价税合计 = 含税单价 × 数量（取到替代料时数量已对齐同组标准料）；"
    "金额的小数位与含税单价保持一致（单价不足 2 位时按 2 位）。\n\n"
    "【USD 折算】表里「币种」列写 USD 的行，含税单价与价税合计都自动 ×1.13 —— "
    "ERP 里 USD 结算的金额是不含税的，乘完才是含税口径（13% 税率）。折算发生在取价之前，"
    "所以「按最低价核算」比的是折算后的含税单价。表里没有「币种」列时不做折算。\n\n"
    "【输出列】保留「采购时间」（替代原来的生效日期）与「币种」两列。\n\n"
    "【颜色标注】PCBA 及其下属物料的「料品编码 / 料品名称」标浅蓝，便于核查整块板子的物料成本"
    "（PCBA 本身就是顶层成品、整表都是它下级时不标）；含税单价 / 价税合计 上的黄色 = 取用的替代料，"
    "橙色 = 整组都没有价格。\n\n"
    "【总览】勾选「核算总览」后，结果里会多一张「总览」sheet：按成本口径的 11 个品类"
    "（PCBA / 包材 / 电气 / 电芯 / 辅材 / 结构 / 连接器 / 铜铝排 / 线束 / 消防 / 集成母排）"
    "汇总总价与 WH成本，并给出总计、未分类合计和容量。表里只放结果，不铺说明文字；"
    "只有出问题时（没读到品类映射表 / 没识别到电芯）才会在表头下方多出一行提示。"
)


# ================= 4. 悬浮说明（? 徽标 + 气泡） =================
class HelpTip:
    """挂在「?」徽标上的鼠标悬浮说明气泡：深底白字，自动避让屏幕边缘。"""

    _live = []          # 当前活着的所有气泡：弹新的先把旧的收掉，避免糊成一片

    def __init__(self, widget, title, text, wraplength=430, delay=200):
        self.widget = widget
        self.title = title
        self.text = text
        self.wraplength = wraplength
        self.delay = delay
        self._job = None
        self._tip = None

    def _cancel(self):
        if self._job is not None:
            try:
                self.widget.after_cancel(self._job)
            except Exception:
                pass
            self._job = None

    def schedule(self, _event=None):
        """鼠标移上来：稍等一下再弹（避免扫过时乱闪）。"""
        self._cancel()
        try:
            self._job = self.widget.after(self.delay, self.show)
        except Exception:
            self.show()

    def show(self):
        if self._tip is not None:
            return
        self._job = None
        for other in list(HelpTip._live):      # 同一时刻只留一个气泡
            if other is not self:
                other.hide()
        tip = tk.Toplevel(self.widget)
        tip.wm_overrideredirect(True)          # 去掉系统标题栏，只留气泡本体
        try:
            tip.attributes("-topmost", True)
        except Exception:
            pass
        shell = tk.Frame(tip, bg="#0F172A", highlightthickness=1, highlightbackground="#334155")
        shell.pack()
        if self.title:
            tk.Label(shell, text=self.title, font=("微软雅黑", 9, "bold"),
                     bg="#0F172A", fg="#FFFFFF", justify="left", anchor="w").pack(
                anchor="w", padx=12, pady=(9, 2))
        tk.Label(shell, text=self.text, font=("微软雅黑", 8), bg="#0F172A", fg="#E2E8F0",
                 justify="left", anchor="w", wraplength=self.wraplength).pack(
            anchor="w", padx=12, pady=(0, 9))
        tip.update_idletasks()

        w, h = tip.winfo_reqwidth(), tip.winfo_reqheight()
        sw, sh = tip.winfo_screenwidth(), tip.winfo_screenheight()
        x = self.widget.winfo_rootx() + self.widget.winfo_width() + 6
        y = self.widget.winfo_rooty() - 6
        if x + w > sw - 8:
            x = max(8, sw - w - 8)
        if y + h > sh - 8:
            y = max(8, sh - h - 8)
        tip.geometry(f"+{int(x)}+{int(y)}")
        self._tip = tip
        HelpTip._live.append(self)

    def hide(self, _event=None):
        self._cancel()
        if self._tip is not None:
            try:
                self._tip.destroy()
            except Exception:
                pass
            self._tip = None
        try:
            HelpTip._live.remove(self)
        except ValueError:
            pass

    def toggle(self, _event=None):
        if self._tip is not None:
            self.hide()
        else:
            self.show()

    def bind(self):
        self.widget.bind("<Enter>", self.schedule, add="+")
        self.widget.bind("<Leave>", self.hide, add="+")
        self.widget.bind("<Button-1>", self.toggle, add="+")   # 点一下也能固定住说明


class HelpBadge(tk.Canvas):
    """小圆形「?」徽标：鼠标移上去弹说明，点一下可固定 / 收起。"""

    def __init__(self, parent, bg, title, text, size=17, wraplength=430):
        super().__init__(parent, width=size, height=size, bg=bg, bd=0,
                         highlightthickness=0, cursor="hand2", takefocus=0)
        self._ring = self.create_oval(1, 1, size - 1, size - 1, fill="#E8EEF6", outline="#C7D2DE")
        self.create_text(size / 2.0, size / 2.0 + 0.5, text="?", font=("微软雅黑", 8, "bold"),
                         fill="#0066CC")
        self.tip = HelpTip(self, title, text, wraplength=wraplength)
        self.bind("<Enter>", lambda e: self.itemconfig(self._ring, fill="#D6E4F5"), add="+")
        self.bind("<Leave>", lambda e: self.itemconfig(self._ring, fill="#E8EEF6"), add="+")
        self.tip.bind()


# ================= 5. 高清现代扁平 UI 界面 =================
class ModernCostCleanerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("成本核算 v1.1.9")
        self.root.configure(bg="#F4F6F9")

        # 【v1.1.7 修正】先把窗口藏起来再搭界面。
        # tk.Tk() 一返回，Windows 就已经把这个窗口映射到屏幕上了 —— 默认 200x200、贴在屏幕左上角
        # （本机 2560x1440 上是 +38+38）。而搭界面 + 算尺寸要 80~200ms，这段时间用户看到的就是
        # 「左边闪一下小白框」，等 center_window() 把它挪到屏幕中央才变成正式界面。
        # 全程 withdraw 还顺带省掉可见窗口的实时重绘：实测 206ms → 85ms，那下卡顿也是它。
        root.withdraw()

        self.config = load_config()
        self.selected_files = []

        self.setup_styles()
        self.create_widgets()
        # 【v1.1.6 调整】界面内容高度恒定（说明都收进「?」气泡里），因此窗口尺寸可以钉死，
        #               拖动缩放只会多出一块空白，索性禁掉。要放开就把这行删掉。
        self.root.resizable(False, False)
        self.center_window()

        # 位置尺寸都定好了，这时才让窗口出现 —— 不会再出现「先画在别处、再跳过去」的过程
        root.deiconify()

    def center_window(self):
        """
        窗口按「内容需要多大就多大」定尺寸，不再用固定高度兜底 ——
        固定高度正是「不勾选选项后下面空出一大块」的原因。
        """
        self.root.update_idletasks()
        w = max(640, self.root.winfo_reqwidth())
        h = self.root.winfo_reqheight()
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
        # 【v1.1.6 调整】原来铺在卡片里的一大段说明会随勾选状态变高变矮，窗口高度却是固定的，
        #               不勾选时下面就会空出一块。现在说明改成「?」徽标的鼠标悬浮气泡，
        #               卡片内容高度恒定、界面不再随勾选跳动。
        card3 = tk.Frame(self.root, bg="#FFFFFF", highlightbackground="#E2E8F0", highlightthickness=1)
        card3.pack(fill="x", padx=20, pady=5)

        title_row = tk.Frame(card3, bg="#FFFFFF")
        title_row.pack(fill="x", padx=14, pady=(10, 6))

        tk.Label(title_row, text="3. 处理选项", font=font_title, bg="#FFFFFF", fg="#1E293B").pack(side="left")
        self.badge_common = HelpBadge(title_row, "#FFFFFF", HELP_COMMON_TITLE, HELP_COMMON_TEXT,
                                      wraplength=460)
        self.badge_common.pack(side="left", padx=(7, 0))

        chk_row = tk.Frame(card3, bg="#FFFFFF")
        chk_row.pack(fill="x", padx=12, pady=(0, 12))

        self.var_keep_all_prices = tk.BooleanVar(value=bool(self.config.get("keep_all_prices", False)))
        self.chk_keep_prices = tk.Checkbutton(
            chk_row, text="保留所有含税单价", variable=self.var_keep_all_prices,
            font=font_text, bg="#FFFFFF", fg="#0F172A",
            activebackground="#FFFFFF", activeforeground="#0F172A",
            selectcolor="#FFFFFF", anchor="w", cursor="hand2",
            padx=0, command=self.on_toggle_options
        )
        self.chk_keep_prices.pack(side="left")

        # 说明入口：鼠标悬停 / 点击「?」显示这个选项的详细说明
        self.badge_keep_prices = HelpBadge(chk_row, "#FFFFFF", HELP_PRICE_TITLE, HELP_PRICE_TEXT,
                                           wraplength=430)
        self.badge_keep_prices.pack(side="left", padx=(6, 0))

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

        self.badge_keep_lowest = HelpBadge(chk_row, "#FFFFFF", HELP_LOWEST_TITLE, HELP_LOWEST_TEXT,
                                           wraplength=430)
        self.badge_keep_lowest.pack(side="left", padx=(6, 0))

        # ---- v1.1.7 新增：核算总览（在结果里多出一张「总览」sheet）----
        self.var_make_summary = tk.BooleanVar(value=bool(self.config.get("make_summary", False)))
        self.chk_make_summary = tk.Checkbutton(
            chk_row, text="核算总览", variable=self.var_make_summary,
            font=font_text, bg="#FFFFFF", fg="#0F172A",
            activebackground="#FFFFFF", activeforeground="#0F172A",
            selectcolor="#FFFFFF", anchor="w", cursor="hand2",
            padx=0, command=self.on_toggle_options
        )
        self.chk_make_summary.pack(side="left", padx=(26, 0))

        self.badge_make_summary = HelpBadge(chk_row, "#FFFFFF", HELP_SUMMARY_TITLE, HELP_SUMMARY_TEXT,
                                            wraplength=430)
        self.badge_make_summary.pack(side="left", padx=(6, 0))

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

        # 切到别的程序 / 按 Esc 时收起所有气泡，免得悬浮说明赖在别人界面上面
        self.help_badges = [b for b in (getattr(self, "badge_common", None),
                                        getattr(self, "badge_keep_prices", None),
                                        getattr(self, "badge_keep_lowest", None),
                                        getattr(self, "badge_make_summary", None)) if b is not None]
        self.root.bind("<FocusOut>", self._on_root_focus_out, add="+")
        self.root.bind("<Escape>", self._hide_help_tips, add="+")

    def _hide_help_tips(self, _event=None):
        for badge in getattr(self, "help_badges", []):
            badge.tip.hide()

    def _is_foreground(self) -> bool:
        """当前系统活动窗口是不是本程序（拿不到信息时按 True，宁可留着气泡也别误收）。"""
        if _u32 is None:
            return True
        try:
            client = int(self.root.winfo_id())
            parent = _u32.GetParent(ctypes.c_void_p(client))
            frame = int(parent) if parent else client
            fg = int(_u32.GetForegroundWindow() or 0)
            return fg in (frame, client)
        except Exception:
            return True

    def _on_root_focus_out(self, _event=None):
        """
        主窗口失去焦点时收起气泡。

        注意：气泡本身是一个新 Toplevel，它出现的一瞬间也会让主窗收到 FocusOut ——
        所以这里判断的是「真正的活动窗口还是不是本程序」，而不是看事件本身，
        否则一悬停就会把自己的气泡关掉。
        """
        if not self._is_foreground():
            self._hide_help_tips()

    def refresh_option_hint(self):
        """
        【v1.1.6 起已无实际工作】选项说明改为「?」悬浮气泡（HelpBadge），不再有会变高矮的提示文本。
        保留这个空方法只为兼容老测试脚本的调用，别在这里再往界面塞文字。
        """
        return

    def on_toggle_options(self):
        keep_prices = bool(self.var_keep_all_prices.get())
        keep_lowest = bool(self.var_keep_lowest.get())
        make_summary = bool(self.var_make_summary.get())
        self.config["keep_all_prices"] = keep_prices
        self.config["keep_lowest_price"] = keep_lowest
        self.config["make_summary"] = make_summary
        save_config(self.config.get("last_input_dir", ""), self.var_output_dir.get().strip(),
                    keep_prices, keep_lowest, make_summary)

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
                        self.var_keep_all_prices.get(), self.var_keep_lowest.get(),
                        self.var_make_summary.get())

    def choose_output_dir(self):
        initial_dir = self.var_output_dir.get().strip()
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")

        folder = filedialog.askdirectory(title="选择保存位置文件夹", initialdir=initial_dir)
        if folder:
            self.var_output_dir.set(folder)
            self.config["last_output_dir"] = folder
            save_config(self.config.get("last_input_dir", ""), folder,
                        self.var_keep_all_prices.get(), self.var_keep_lowest.get(),
                        self.var_make_summary.get())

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
        make_summary = bool(self.var_make_summary.get())
        self.config["keep_all_prices"] = keep_all_prices
        self.config["keep_lowest_price"] = keep_lowest
        self.config["make_summary"] = make_summary
        save_config(self.config.get("last_input_dir", ""), output_dir, keep_all_prices, keep_lowest,
                    make_summary)

        # 勾了总览但找不到品类映射表时先提示一声（不阻断核算，只是不会出分类汇总）
        if make_summary and not find_category_dict():
            messagebox.showwarning(
                "提示",
                f"勾选了「核算总览」，但没找到品类映射表「{CATEGORY_DICT_NAME}」。\n\n"
                f"已查找以下位置：\n{describe_category_dict_search()}\n\n"
                "把映射表放到「程序同目录」即可（源码就是 .py 旁边，exe 就是 exe 旁边）；"
                "或在 cleaner_config.json 里用 category_dict_path 指定完整路径。\n\n"
                "本次仍会正常核算，只是总览里不做分类汇总。"
            )

        threading.Thread(target=self._worker_process,
                         args=(output_dir, keep_all_prices, keep_lowest, make_summary),
                         daemon=True).start()

    def _worker_process(self, output_dir, keep_all_prices, keep_lowest=False, make_summary=False):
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
                clean_single_excel(file_path, output_path, keep_all_prices, keep_lowest, make_summary)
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


# ================= 6. 无界面自检（打包后排查用） =================
SELFTEST_FILE = "成本核算_selftest.txt"
SELFTEST_XLSX = "成本核算_selftest_总览.xlsx"

# 自检样例的期望值：3.2V × 314Ah × 10 颗 = 10048 Wh；金额 50 + 20 = 70 元
_SELFTEST_EXPECT_WH = 10048.0
_SELFTEST_EXPECT_TOTAL = 70.0


def _selftest_overview(category_map):
    """
    在内存里造一份迷你 BOM，跑通 build_overview_sheet 并落盘。

    这一步是「功能性冒烟」：证明在**冻结环境**里
      读 xlsx（openpyxl）→ 查品类映射表 → 算容量 → 按成本口径品类汇总 → 写 xlsx
    整条链路都能跑。只打印路径信息是不够的 —— 路径对但 openpyxl 没打进去一样白搭。
    """
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "默认文档"
    ws.append(["行号", "展开级别", "料品编码", "子项类型", "料品名称", "规格", "单位名称",
               "实际用量", "采购时间", "币种", "含税单价", "价税合计"])
    # 顶层成品（无金额）
    ws.append([1, 0, "SELFTEST-0001", "", "自检用测试成品", "", "PCS", 1, "", "CNY", None, None])
    # 电芯：3.2V × 314Ah（规格列留空，走名称兜底）× 10 颗 = 10048 Wh
    ws.append([2, 1, "4CACL01-20013", "标准", "磷酸铁锂电芯-PCWX314", "", "PCS", 10,
               "", "CNY", 5, 50])
    # 再放一条能命中映射表的物料，验证分类汇总
    code_pre = category_map[0][0] if category_map else "10001"
    ws.append([3, 1, f"{code_pre}-SELFTEST", "标准", "自检测试物料", "", "PCS", 2,
               "", "CNY", 10, 20])

    info = build_overview_sheet(wb, ws, category_map, source_name="(自检内置样例)")
    out = os.path.join(BASE_DIR, SELFTEST_XLSX)
    wb.save(out)
    return info, out


def _safe_print(text):
    """
    打包成 --windowed 后有两种情况会让 print 抛异常、把退出码搞成 1：
      · sys.stdout 是 None（真无控制台时，CPython 会静默忽略，这种其实没事）
      · sys.stdout 编码是 GBK（从管道启动时），编不出报告里的 ✔ / ✘ —— 这个会真的抛
        UnicodeEncodeError。所以先原样打，失败就切成 UTF-8 + replace 再来一次。
    """
    for attempt in (0, 1):
        try:
            if attempt == 1 and sys.stdout is not None:
                sys.stdout.reconfigure(encoding="utf-8", errors="replace")
            print(text)
            return
        except Exception:
            continue


def run_selftest():
    """
    `成本核算v1.1.9.exe --selftest` 会把冻结环境的关键信息写到 exe 同目录的
    成本核算_selftest.txt，并把同样内容打到 stdout（有控制台时）。

    为什么要它：打包成 --windowed 的 exe 没有控制台，一旦界面起不来 / 找不到资源，
    只能瞎猜。有了它就能直接看到「资源目录在哪、字典命中了哪一份、配置目录能不能写」，
    并且会真跑一遍总览生成，把结果落成 成本核算_selftest_总览.xlsx 供人工打开确认。
    """
    lines = []
    add = lines.append
    add("成本核算 v1.1.9 自检")
    add("=" * 70)
    add(f"时间            : {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    add(f"Python          : {sys.version.split()[0]}  ({'64' if sys.maxsize > 2**32 else '32'} 位)")
    add(f"sys.executable  : {sys.executable}")
    add(f"是否冻结        : {getattr(sys, 'frozen', False)}")
    add(f"sys._MEIPASS    : {getattr(sys, '_MEIPASS', '(无)')}")
    add(f"BASE_DIR        : {BASE_DIR}          ← 程序目录（配置写这里）")
    add(f"RESOURCE_DIR    : {RESOURCE_DIR or '(无，源码运行)'}   ← 打包资源目录")
    add(f"CONFIG_FILE     : {CONFIG_FILE}")
    add(f"工作目录 cwd    : {os.getcwd()}")

    # 配置目录可写？（装到 Program Files 时程序目录不可写，save_config 会静默失败）
    try:
        probe = os.path.join(BASE_DIR, ".write_test.tmp")
        with open(probe, "w") as f:
            f.write("x")
        os.remove(probe)
        add("程序目录可写    : 是")
    except Exception as e:
        add(f"程序目录可写    : 否（{type(e).__name__}）—— 配置保存会失败")

    try:
        import openpyxl as _ox
        add(f"openpyxl        : {_ox.__version__}")
    except Exception as e:
        add(f"openpyxl        : 导入失败 {e}  ← 没这个跑不了")

    add("")
    add("品类映射表查找：")
    hit = find_category_dict()
    for line in describe_category_dict_search().splitlines():
        add(line)
    cat_map = []
    if hit:
        cat_map = load_category_dict(hit, use_cache=False)
        add(f"→ 命中：{hit}")
        add(f"→ 映射条目数：{len(cat_map)}"
            + ("（正常，约 100+）" if len(cat_map) > 60 else "  ← 偏少，检查是不是选错了文件"))
    else:
        add("→ 未命中：把「%s」放到上面任一位置（首选程序同目录）" % CATEGORY_DICT_NAME)

    add("")
    add("功能性冒烟（在冻结环境里真跑一遍总览生成）：")
    smoke_ok = False
    try:
        info, out = _selftest_overview(cat_map)
        wh, tot = info["capacity_wh"], info["total"]
        ok_wh = abs(wh - _SELFTEST_EXPECT_WH) < 0.01
        ok_tot = abs(tot - _SELFTEST_EXPECT_TOTAL) < 0.01
        smoke_ok = ok_wh and ok_tot and bool(cat_map)
        add(f"    容量 = {wh}（期望 {_SELFTEST_EXPECT_WH}）{'✔' if ok_wh else '✘'}")
        add(f"    总计 = {tot}（期望 {_SELFTEST_EXPECT_TOTAL}）{'✔' if ok_tot else '✘'}")
        add(f"    命中品类 {info['categories']} 个 / 固定输出 {info['l1_count']} 行 / "
            f"未分类 {info['unmatched']} 行；映射条目 {len(cat_map)} 条"
            f"{'✔' if cat_map else '✘ 映射表为空，分类汇总没做'}")
        add(f"    样例已落盘：{out}")
        add("    → " + ("读写 xlsx / 查字典 / 容量计算 / 汇总 全部正常"
                       if smoke_ok else "存在异常，见上面 ✘ 项"))
    except Exception as e:
        import traceback
        add(f"    ✘ 失败：{type(e).__name__}: {e}")
        for t in traceback.format_exc().splitlines()[-6:]:
            add("      " + t)

    add("")
    add("自检结论        : " + ("全部正常 ✔" if (hit and smoke_ok) else "有问题 ✘，见上面 ✘ 项"))
    add("自检结束")

    text = "\n".join(lines)
    try:
        out = os.path.join(BASE_DIR, SELFTEST_FILE)
        with open(out, "w", encoding="utf-8") as f:
            f.write(text)
        _safe_print(f"[自检报告已写入] {out}")
    except Exception as e:
        _safe_print(f"[自检报告写入失败] {e}")
    _safe_print(text)
    return text


if __name__ == "__main__":
    if "--selftest" in sys.argv[1:]:
        run_selftest()
        sys.exit(0)
    root = tk.Tk()
    # 【v1.1.7 修正】紧跟着就藏起来：哪怕只早几毫秒，也能保证窗口从没在默认位置（屏幕左上角
    # 200x200）露过面。等 ModernCostCleanerApp 把界面搭好、尺寸定好，它会自己 deiconify。
    root.withdraw()
    app = ModernCostCleanerApp(root)
    root.mainloop()
