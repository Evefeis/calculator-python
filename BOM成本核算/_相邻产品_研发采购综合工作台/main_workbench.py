# -*- coding: utf-8 -*-
"""
派能科技 · 研发采购与成本综合管理工作台 (单文件完整版 v3.6)
================================================================
- 左侧导航菜单，右侧工作区无缝切页
- 包含三项完整功能：
    1. BOM 二供识别工具 (v2.1 完整移植：四卡片+样本透视+微调+总览公式)
    2. BOM 成本核算工作台 (v2.8.1 完整移植：系统/手工BOM穿透核算)
    3. 每周研发订单数据清洗与合并
- 彻底解决：
    1. 标题栏图标发虚模糊（程序自动将 PNG 生成并挂接多尺寸标准原生 ICO）
    2. 任务栏显示默认 Python 羽毛问题（强制独立 Windows AppUserModelID）
    3. 左侧 PYLONTECH 标题排版重叠与高 DPI 挤压
    4. 底栏图例、状态条与进度条垂直挤压
"""

import os
import sys
import re
import json
import time
import queue
import ctypes
import tempfile
from ctypes import wintypes
import warnings
import threading
import traceback
from datetime import datetime, date, timedelta
from copy import copy as _copy

import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext

import pandas as pd
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Alignment, Font, Border, Side
from openpyxl.utils import get_column_letter
from PIL import Image, ImageTk

# 屏蔽 openpyxl 样式告警
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

# Windows 高 DPI 感知配置与拖放消息放行
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

try:
    user32 = ctypes.windll.user32
    for msg in [0x0233, 0x004A, 0x0049]:
        user32.ChangeWindowMessageFilter(msg, 1)
except Exception:
    pass

# 任务栏独立标识（AppUserModelID）
# 【关键】必须在任何窗口被创建之前调用！否则 Windows 会把本进程归入 python.exe 的
# 任务栏分组，于是显示 Python 羽毛图标而不是本程序自己的图标（即使 exe 已内嵌图标）。
# 旧版写在 MainApp.__init__ 里，此时 tk.Tk() 已经创建过窗口，因此一直不生效。
APP_USER_MODEL_ID = 'pylontech.rd.workbench.v37'

def set_taskbar_app_id():
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_USER_MODEL_ID)
        return True
    except Exception:
        return False

set_taskbar_app_id()   # 模块导入即生效（早于 tk.Tk()）

# 运行路径定位
if getattr(sys, 'frozen', False):
    RESOURCE_DIR = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(sys.executable)))
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    RESOURCE_DIR = os.path.dirname(os.path.abspath(__file__))
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def get_config_dir():
    """配置文件目录：程序目录可写则用程序目录；打包安装到 Program Files 等只读位置时回退到 %APPDATA%"""
    test = os.path.join(BASE_DIR, ".cfg_write_test")
    try:
        with open(test, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(test)
        return BASE_DIR
    except Exception:
        d = os.path.join(os.getenv("APPDATA") or tempfile.gettempdir(), "PylontechWorkbench")
        try:
            os.makedirs(d, exist_ok=True)
        except Exception:
            d = tempfile.gettempdir()
        return d

CONFIG_DIR = get_config_dir()

# ----------------- UI 统一配色与字体 -----------------
C_BG = '#F8FAFC'
C_CARD = '#FFFFFF'
C_BORDER = '#E2E8F0'
C_SUB = '#F1F5F9'
C_LINE = '#CBD5E1'
C_TEXT = '#0F172A'
C_TEXT2 = '#1E293B'
C_MUTED = '#64748B'
C_HINT = '#94A3B8'
C_PRIMARY = '#0284C7'
C_PRIM_HI = '#0369A1'

ACC_BLUE = '#0EA5E9'
ACC_GREEN = '#10B981'
ACC_AMBER = '#F59E0B'
ACC_SLATE = '#64748B'

F_NAV_BTN = ('微软雅黑', 9, 'bold')
F_TITLE = ('微软雅黑', 10, 'bold')
F_TEXT = ('微软雅黑', 9)
F_SMALL = ('微软雅黑', 8)

# ==============================================================================
# 底层工具函数与安全拖放机制
# ==============================================================================
_DND_KEEPALIVE = []

def enable_file_drop(widget, callback, root):
    """原生 Windows 文件/目录拖放，无三方库依赖"""
    try:
        user32_dll = ctypes.WinDLL('user32', use_last_error=True)
        shell32_dll = ctypes.WinDLL('shell32', use_last_error=True)
        is64 = ctypes.sizeof(ctypes.c_void_p) == 8
        LONG_PTR = ctypes.c_ssize_t if is64 else ctypes.c_long
        get_long = user32_dll.GetWindowLongPtrW if is64 else user32_dll.GetWindowLongW
        set_long = user32_dll.SetWindowLongPtrW if is64 else user32_dll.SetWindowLongW

        get_long.restype, get_long.argtypes = LONG_PTR, [wintypes.HWND, ctypes.c_int]
        set_long.restype, set_long.argtypes = LONG_PTR, [wintypes.HWND, ctypes.c_int, LONG_PTR]
        user32_dll.CallWindowProcW.restype = LONG_PTR
        user32_dll.CallWindowProcW.argtypes = [LONG_PTR, wintypes.HWND, ctypes.c_uint, ctypes.c_size_t, ctypes.c_ssize_t]
        shell32_dll.DragQueryFileW.restype = ctypes.c_uint
        shell32_dll.DragQueryFileW.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.c_wchar_p, ctypes.c_uint]
        shell32_dll.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
        shell32_dll.DragFinish.argtypes = [ctypes.c_void_p]

        WM_DROPFILES, GWL_WNDPROC = 0x0233, -4
        hwnd = int(widget.winfo_id())
        old_proc = get_long(hwnd, GWL_WNDPROC)

        def _proc(h, msg, wp, lp):
            if msg == WM_DROPFILES:
                try:
                    n = shell32_dll.DragQueryFileW(ctypes.c_void_p(wp), 0xFFFFFFFF, None, 0)
                    buf = ctypes.create_unicode_buffer(32768)
                    got = []
                    for i in range(n):
                        if shell32_dll.DragQueryFileW(ctypes.c_void_p(wp), i, buf, 32768):
                            got.append(buf.value)
                    shell32_dll.DragFinish(ctypes.c_void_p(wp))
                    if got:
                        root.after(0, callback, got)
                except Exception:
                    pass
                return 0
            return user32_dll.CallWindowProcW(old_proc, h, msg, wp, lp)

        WNDPROC = ctypes.WINFUNCTYPE(LONG_PTR, wintypes.HWND, ctypes.c_uint, ctypes.c_size_t, ctypes.c_ssize_t)
        proc = WNDPROC(_proc)
        _DND_KEEPALIVE.append(proc)
        set_long(hwnd, GWL_WNDPROC, ctypes.cast(proc, ctypes.c_void_p).value)
        shell32_dll.DragAcceptFiles(hwnd, True)
        return True
    except Exception:
        return False

def make_card(parent, accent=None):
    f = tk.Frame(parent, bg=C_CARD, highlightbackground=C_BORDER, highlightthickness=1)
    if accent:
        tk.Frame(f, bg=accent, width=3).pack(side='left', fill='y')
    return f

def make_sec_header(parent, num, color, title, hint=''):
    h = tk.Frame(parent, bg=C_CARD)
    h.pack(fill='x', padx=14, pady=(8, 5))
    tk.Label(h, text=str(num), font=('Arial', 9, 'bold'), bg=color, fg='#FFFFFF', width=3, pady=2).pack(side='left', padx=(0, 9))
    tk.Label(h, text=title, font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(side='left')
    if hint:
        tk.Label(h, text=hint, font=F_SMALL, bg=C_CARD, fg=C_HINT).pack(side='left', padx=10)
    return h

def make_sub_btn(parent, text, cmd, padx=10, **kw):
    b = tk.Button(parent, text=text, command=cmd, font=F_SMALL, bg='#FFFFFF', fg=C_TEXT2,
                  activebackground=C_SUB, activeforeground=C_TEXT, relief='flat', bd=0,
                  highlightbackground=C_BORDER, highlightthickness=1, cursor='hand2',
                  padx=padx, pady=3, **kw)
    def _on(e):
        if str(b['state']) != 'disabled': b.config(bg=C_SUB)
    def _off(e):
        if str(b['state']) != 'disabled': b.config(bg='#FFFFFF')
    b.bind('<Enter>', _on)
    b.bind('<Leave>', _off)
    return b

def normalize_text(text: str) -> str:
    if not text: return ""
    return re.sub(r"[\s\._\-]+", "", str(text).lower().replace("（", "(").replace("）", ")"))

def parse_col_letter(option_str: str) -> str:
    if not option_str: return ''
    s = str(option_str).strip()
    if s.startswith('[') and ']' in s: return s[1:s.index(']')].strip().upper()
    parts = s.replace('列', ' ').split()
    return parts[0].upper() if parts else ''

ICO_SIZES = [(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (24, 24), (16, 16)]

def _make_multi_size_ico(png_path, ico_path):
    """由 PNG 生成多尺寸真 ICO。

    两个要点：
    1) 先裁掉四周透明留白，让图形尽量占满画框 —— 16x16 下可辨识度显著提升，
       否则留白会被一起缩进去，看起来就是"一团糊的方块"。
    2) 尺寸必须覆盖 16/24/32/48/64/128/256，Windows 才会按需取用而不缩放。
    """
    im = Image.open(png_path).convert("RGBA")
    bbox = im.split()[3].getbbox()          # 非透明像素边界
    if bbox:
        im = im.crop(bbox)
    side = max(im.size)
    canvas = Image.new("RGBA", (side, side), (0, 0, 0, 0))
    canvas.paste(im, ((side - im.size[0]) // 2, (side - im.size[1]) // 2))
    canvas.save(ico_path, format="ICO", sizes=ICO_SIZES, bitmap_format="bmp")
    return ico_path

# ==============================================================================
# 模块一：BOM 成本核算逻辑 (v2.8.1)
# ==============================================================================
CORP_PART_PREFIXES_ACC = [
    '1ACAD', '1ACBM', '1ACCR', '1ACDE', '1ACDG', '1ACGE', '1ACGT', '1ACMC',
    '1ACME', '1ACMS', '1ACPM', '1ACSC', '1ACSE', '1ACSP', '1ACTR',
    '1PACA', '1PACE', '1PACN', '1PALC', '1PAMA', '1PAPC', '1PAQT', '1PARE',
    '1PARF', '1PARY', '1PASW', '1PATM', '2PCBO', '2PCBA',
    '3EQAB', '3EQAC', '3EQAS', '3EQCA', '3EQCC', '3EQCD', '3EQCM', '3EQCT',
    '3EQEM', '3EQET', '3EQEW', '3EQFS', '3EQHC', '3EQPW', '3EQTG',
    '3SYBU', '3SYEE', '3SYFA', '3SYQF', '3SYSE', '3SYSF', '3SYSG', '3SYSP', '3SYSS',
    '4CACL', '5PMAS', '5PMPA', '5STFA', '5STMD', '5STPA', '5STPT', '5STTM',
    '5WRPY', '5WRWM'
]
PART_PREFIX_SET_ACC = set(CORP_PART_PREFIXES_ACC)
PART_CODE_PATTERN_ACC = re.compile(r'^[1-5][A-Z]{4}')

def is_corporate_material_code_acc(val) -> bool:
    if val is None: return False
    s = str(val).strip().upper()
    return bool(s and (any(s.startswith(p) for p in PART_PREFIX_SET_ACC) or PART_CODE_PATTERN_ACC.match(s)))

def parse_price_acc(val, num_format="", usd_rate=7.2):
    if val is None: return None
    val_str = str(val).strip()
    if not val_str: return None
    fmt_str = str(num_format or "").upper()
    is_usd = ("USD" in val_str.upper()) or ("$" in val_str) or ("USD" in fmt_str) or ("$" in fmt_str)
    cleaned = (val_str.upper().replace("CNY", "").replace("USD", "").replace("RMB", "")
               .replace("$", "").replace("¥", "").replace(",", "").strip())
    match = re.search(r"[-+]?\d*\.?\d+", cleaned)
    if match:
        try:
            num = float(match.group())
            return round(num * usd_rate, 4) if is_usd else round(num, 4)
        except ValueError:
            return None
    return None

def fast_inspect_acc(excel_path: str, max_rows: int = 25):
    if not excel_path or not os.path.exists(excel_path): return [], [], [], "", ""
    wb = None
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        ws = wb.active
        raw_rows = [list(r) for r in ws.iter_rows(min_row=1, max_row=max_rows, values_only=True)]
        if not raw_rows: return [], [], [], "", ""
        max_cols = max(len(r) for r in raw_rows)
        col_letters = [get_column_letter(i) for i in range(1, max_cols + 1)]
        padded = [r + [None] * (max_cols - len(r)) for r in raw_rows]
        keywords = ["料", "编码", "价", "单价", "数量", "规格", "名称", "单位", "订单", "供应商", "税", "金额", "单据"]
        h_idx, max_score = 0, -1
        for r_i, r_data in enumerate(padded[:min(5, len(padded))]):
            score = sum(1 for v in r_data if v and any(k in str(v) for k in keywords))
            if score > max_score: max_score, h_idx = score, r_i
        header, sample = padded[h_idx], padded[h_idx + 1] if len(padded) > h_idx + 1 else [None] * max_cols
        dropdown = []
        for idx, let in enumerate(col_letters):
            h_val = str(header[idx] or "").strip()
            s_val = str(sample[idx] or "").strip()
            if len(s_val) > 12: s_val = s_val[:12] + ".."
            dropdown.append(f"[{let}] {h_val}" if h_val else (f"[{let}] (例:{s_val})" if s_val else f"[{let}]"))

        code_scores = {}
        for c_i in range(max_cols):
            if "替代" in str(header[c_i] or ""): continue
            code_scores[c_i] = sum(1 for r_data in padded[h_idx + 1:] if is_corporate_material_code_acc(r_data[c_i]))
        detected_c = col_letters[max(code_scores.items(), key=lambda x: x[1])[0]] if code_scores and max(code_scores.values()) > 0 else ""

        priority_keywords = [("最终价(原币)", 100), ("最终价", 90), ("含税单价", 80), ("单价", 50)]
        price_scores = {}
        for c_i in range(max_cols):
            h_text = normalize_text(f"{header[c_i] or ''}")
            for kw, pts in priority_keywords:
                if normalize_text(kw) in h_text:
                    price_scores[c_i] = pts
                    break
        detected_p = col_letters[max(price_scores.items(), key=lambda x: x[1])[0]] if price_scores else ""
        return col_letters, padded[h_idx:h_idx + 8], dropdown, detected_c, detected_p
    except Exception:
        return [], [], [], "", ""
    finally:
        if wb:
            try: wb.close()
            except Exception: pass

class AccountWorkbenchFrame(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg=C_BG)
        self.config_path = os.path.join(CONFIG_DIR, "cleaner_config.json")
        self.config = self._load_cfg()
        self.selected_files = []
        self.price_db_list = self.config.get("price_db_list", [])
        self.sheet_vars = {}
        self.cur_db = None
        self._build_ui()
        self._refresh_db_tree()

    def _load_cfg(self):
        default = {
            "last_bom_input_dir": r"D:\工作\成本核算-脚本版\原始数据",
            "last_output_dir": r"D:\工作\成本核算-脚本版\核算后数据",
            "usd_exchange_rate": "7.20",
            "price_db_list": [],
            "manual_code_col": "",
            "manual_price_col": "",
            "manual_amount_col": ""
        }
        if os.path.exists(self.config_path):
            try:
                with open(self.config_path, "r", encoding="utf-8") as f:
                    return {**default, **json.load(f)}
            except Exception: pass
        return default

    def _save_cfg(self):
        self.config.update({
            "last_output_dir": self.var_out.get().strip(),
            "usd_exchange_rate": self.var_rate.get().strip(),
            "price_db_list": self.price_db_list,
            "manual_code_col": self.var_m_code.get().strip().upper(),
            "manual_price_col": self.var_m_price.get().strip().upper(),
            "manual_amount_col": self.var_m_amount.get().strip().upper()
        })
        try:
            with open(self.config_path, "w", encoding="utf-8") as f:
                json.dump(self.config, f, ensure_ascii=False, indent=4)
        except Exception: pass

    def _build_ui(self):
        hwrap = tk.Frame(self, bg=C_CARD, height=54, highlightbackground=C_BORDER, highlightthickness=1)
        hwrap.pack(side='top', fill='x'); hwrap.pack_propagate(False)
        tk.Frame(hwrap, bg=C_PRIMARY, width=4).pack(side='left', fill='y')
        tbar = tk.Frame(hwrap, bg=C_CARD); tbar.pack(side='left', fill='both', expand=True, padx=16)
        tk.Label(tbar, text='BOM 成本核算工作台', font=('微软雅黑', 12, 'bold'), bg=C_CARD, fg=C_PRIMARY).pack(side='left')
        tk.Label(tbar, text='│', font=('微软雅黑', 12), bg=C_CARD, fg=C_LINE).pack(side='left', padx=8)
        tk.Label(tbar, text='自动识别系统导出/手工BOM · 模组穿透校验 · 阶梯价格多库匹配', font=F_SMALL, bg=C_CARD, fg=C_HINT).pack(side='left')

        dock = tk.Frame(self, bg=C_CARD, height=100, highlightbackground=C_BORDER, highlightthickness=1)
        dock.pack(side='bottom', fill='x'); dock.pack_propagate(False)
        dc = tk.Frame(dock, bg=C_CARD); dc.pack(fill='both', expand=True, padx=18, pady=8)

        self.btn_run = tk.Button(dc, text='▶  开始成本核算', command=self.run_process,
                                 bg=C_PRIMARY, fg='#FFFFFF', activebackground=C_PRIM_HI, activeforeground='#FFFFFF',
                                 font=('微软雅黑', 11, 'bold'), relief='flat', bd=0, cursor='hand2', padx=28)
        self.btn_run.pack(side='right', fill='y', padx=(16, 0))

        left = tk.Frame(dc, bg=C_CARD); left.pack(side='left', fill='both', expand=True)
        legend = tk.Frame(left, bg='#F8FAFC', highlightbackground=C_BORDER, highlightthickness=1)
        legend.pack(side='top', fill='x', pady=(0, 3))
        tk.Label(legend, text='标记图例:', font=('微软雅黑', 8, 'bold'), bg='#F8FAFC', fg='#475569').pack(side='left', padx=(8, 6), pady=2)
        for col, desc in [('#FFFF00', '已取用替代料/关联标准料'), ('#FFA500', '全库未匹配价格(待核准)'), ('#FFFFFF', '原价保留/已补价')]:
            tk.Label(legend, text='  ', bg=col, relief='solid', bd=1).pack(side='left', padx=(0, 2), pady=2)
            tk.Label(legend, text=desc, font=F_SMALL, bg='#F8FAFC', fg='#475569').pack(side='left', padx=(0, 12), pady=2)

        sl = tk.Frame(left, bg=C_CARD); sl.pack(side='top', fill='x', pady=(2, 2))
        self.lb_status = tk.Label(sl, text='准备就绪', font=F_TEXT, bg=C_CARD, fg=C_MUTED); self.lb_status.pack(side='left')
        self.lb_percent = tk.Label(sl, text='0%', font=('微软雅黑', 9, 'bold'), bg=C_CARD, fg=C_PRIMARY); self.lb_percent.pack(side='right')

        self.prog = ttk.Progressbar(left, orient='horizontal', mode='determinate')
        self.prog.pack(side='top', fill='x', pady=(2, 0))

        wrap = tk.Frame(self, bg=C_BG); wrap.pack(fill='both', expand=True)
        canvas = tk.Canvas(wrap, bg=C_BG, highlightthickness=0)
        vsb = ttk.Scrollbar(wrap, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side='right', fill='y')
        canvas.pack(side='left', fill='both', expand=True)

        main = tk.Frame(canvas, bg=C_BG)
        win_id = canvas.create_window((0, 0), window=main, anchor='nw')
        main.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>', lambda e: canvas.itemconfig(win_id, width=e.width))

        # 卡片 1
        c1 = make_card(main, ACC_BLUE); c1.pack(fill='x', padx=16, pady=(10, 8))
        h1 = make_sec_header(c1, '1', ACC_BLUE, '待核算 BOM 任务中心', '支持文件/目录拖入')
        tk.Label(h1, text='自动识别 U9 导出报表与手工表头', font=F_SMALL, bg=C_CARD, fg=C_HINT).pack(side='right')
        r1 = tk.Frame(c1, bg=C_CARD); r1.pack(fill='x', padx=14, pady=(0, 6))
        self.var_bom = tk.StringVar(value='尚未选择文件')
        tk.Entry(r1, textvariable=self.var_bom, state='readonly', font=F_TEXT, bg=C_SUB, fg=C_MUTED, relief='flat', highlightbackground=C_BORDER, highlightthickness=1).pack(side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        make_sub_btn(r1, '浏览文件...', self.choose_files, padx=14).pack(side='right')

        self.sheet_frame = tk.Frame(c1, bg=C_SUB, highlightbackground=C_BORDER, highlightthickness=1); self.sheet_frame.pack(fill='x', padx=14, pady=(0, 6))
        sh_top = tk.Frame(self.sheet_frame, bg=C_SUB); sh_top.pack(fill='x', padx=8, pady=(4, 2))
        tk.Label(sh_top, text='核算工作表 (Sheet):', font=('微软雅黑', 8, 'bold'), bg=C_SUB, fg='#334155').pack(side='left')
        make_sub_btn(sh_top, '全选', self.select_all_sheets, padx=6).pack(side='left', padx=4)
        make_sub_btn(sh_top, '清空', self.clear_all_sheets, padx=6).pack(side='left', padx=2)
        self.sheet_box = tk.Frame(self.sheet_frame, bg=C_SUB); self.sheet_box.pack(fill='x', padx=8, pady=(2, 6))
        self.render_sheet_checkboxes(['(选择 Excel 后在此处勾选 Sheet)'])

        m_bar = tk.Frame(c1, bg=C_CARD); m_bar.pack(fill='x', padx=14, pady=(0, 8))
        tk.Label(m_bar, text='手工BOM列设置 (留空全自动):', font=('微软雅黑', 8, 'bold'), bg=C_CARD, fg=C_MUTED).pack(side='left', padx=(0, 4))
        self.var_m_code = tk.StringVar(value=self.config.get("manual_code_col", ""))
        self.var_m_price = tk.StringVar(value=self.config.get("manual_price_col", ""))
        self.var_m_amount = tk.StringVar(value=self.config.get("manual_amount_col", ""))
        for txt, var in [('料号:', self.var_m_code), ('单价:', self.var_m_price), ('金额:', self.var_m_amount)]:
            tk.Label(m_bar, text=txt, font=F_SMALL, bg=C_CARD, fg=C_MUTED).pack(side='left', padx=(4, 0))
            tk.Entry(m_bar, textvariable=var, width=4, font=F_TEXT, justify='center', bg=C_SUB, highlightbackground=C_BORDER, highlightthickness=1, relief='flat').pack(side='left', padx=2)

        # 卡片 2
        c2 = make_card(main, ACC_GREEN); c2.pack(fill='both', expand=True, padx=16, pady=(0, 8))
        h2 = make_sec_header(c2, '2', ACC_GREEN, '订单价格参考库矩阵', '自上而下按顺序作为优先级穿透匹配')
        tb = tk.Frame(h2, bg=C_CARD); tb.pack(side='right')
        for txt, cmd in [('+ 添加参考库', self.add_db), ('删除', self.del_db), ('▲ 优先', lambda: self.move_db(-1)), ('▼ 下移', lambda: self.move_db(1))]:
            make_sub_btn(tb, txt, cmd, padx=8).pack(side='left', padx=2)

        dbf = tk.Frame(c2, bg=C_BORDER, highlightbackground=C_BORDER, highlightthickness=1); dbf.pack(fill='x', padx=14)
        sb2 = ttk.Scrollbar(dbf, orient='vertical')
        self.tree_db = ttk.Treeview(dbf, columns=('name', 'code', 'price', 'path'), show='headings', height=3, selectmode='browse', yscrollcommand=sb2.set)
        sb2.config(command=self.tree_db.yview); sb2.pack(side='right', fill='y')
        for k, t, w in [('name', '参考库文件名', 240), ('code', '料号列', 80), ('price', '价格列', 80), ('path', '所在路径', 380)]:
            self.tree_db.heading(k, text=t)
            self.tree_db.column(k, width=w, anchor='center' if k in ('code', 'price') else 'w')
        self.tree_db.pack(side='left', fill='x', expand=True)
        self.tree_db.bind('<<TreeviewSelect>>', self.on_db_selected)

        bar2 = tk.Frame(c2, bg=C_SUB, highlightbackground=C_BORDER, highlightthickness=1); bar2.pack(fill='x', padx=14, pady=(6, 6))
        tk.Label(bar2, text='选中库映射微调:', font=('微软雅黑', 8, 'bold'), bg=C_SUB, fg='#334155').pack(side='left', padx=(8, 4), pady=4)
        self.combo_code = ttk.Combobox(bar2, font=F_SMALL, state='readonly', width=16)
        self.combo_price = ttk.Combobox(bar2, font=F_SMALL, state='readonly', width=16)
        for label, cb in [('料号列:', self.combo_code), ('价格列:', self.combo_price)]:
            tk.Label(bar2, text=label, font=F_SMALL, bg=C_SUB, fg=C_MUTED).pack(side='left', padx=(6, 0))
            cb.pack(side='left', padx=2); cb.bind('<<ComboboxSelected>>', self.on_col_changed)

        pv = tk.Frame(c2, bg=C_CARD); pv.pack(fill='both', expand=True, padx=14, pady=(0, 10))
        tk.Label(pv, text='▼ 表格样本数据透视（核对列标与数据）:', font=('微软雅黑', 8, 'bold'), bg=C_CARD, fg=C_HINT).pack(anchor='w', pady=(0, 3))
        grid = tk.Frame(pv, bg=C_BORDER, highlightbackground=C_BORDER, highlightthickness=1); grid.pack(fill='both', expand=True)
        sy = ttk.Scrollbar(grid, orient='vertical'); sx = ttk.Scrollbar(grid, orient='horizontal')
        self.tree_pv = ttk.Treeview(grid, show='headings', yscrollcommand=sy.set, xscrollcommand=sx.set, height=3)
        sy.config(command=self.tree_pv.yview); sx.config(command=self.tree_pv.xview)
        sy.pack(side='right', fill='y'); sx.pack(side='bottom', fill='x'); self.tree_pv.pack(side='left', fill='both', expand=True)

        # 卡片 3
        c3 = make_card(main, ACC_AMBER); c3.pack(fill='x', padx=16, pady=(0, 8))
        r3 = tk.Frame(c3, bg=C_CARD); r3.pack(fill='x', padx=14, pady=8)
        tk.Label(r3, text='3', font=('Arial', 9, 'bold'), bg=ACC_AMBER, fg='#FFFFFF', width=3, pady=2).pack(side='left', padx=(0, 9))
        tk.Label(r3, text='输出设置与汇率', font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(side='left')
        rate_box = tk.Frame(r3, bg='#F0FDF4', highlightbackground='#BBF7D0', highlightthickness=1); rate_box.pack(side='right', padx=(10, 0))
        tk.Label(rate_box, text='💱 美元汇率:', font=('微软雅黑', 8, 'bold'), bg='#F0FDF4', fg='#166534').pack(side='left', padx=6, pady=3)
        self.var_rate = tk.StringVar(value=self.config.get("usd_exchange_rate", "7.20"))
        tk.Entry(rate_box, textvariable=self.var_rate, width=5, font=('微软雅黑', 8, 'bold'), justify='center', bg='#FFFFFF', relief='flat').pack(side='left', padx=2)
        make_sub_btn(r3, '打开目录', self.open_out, padx=10).pack(side='right', padx=4)
        make_sub_btn(r3, '更改文件夹...', self.choose_out, padx=10).pack(side='right', padx=4)
        self.var_out = tk.StringVar(value=self.config.get("last_output_dir", ""))
        tk.Entry(r3, textvariable=self.var_out, font=F_TEXT, bg=C_SUB, fg=C_TEXT, relief='flat', highlightbackground=C_BORDER, highlightthickness=1).pack(side='left', fill='x', expand=True, ipady=4, padx=(12, 0))

        enable_file_drop(c1, self._on_drop_boms, self)
        enable_file_drop(c2, self._on_drop_dbs, self)

    def _on_drop_boms(self, paths):
        valid = [p for p in paths if p.lower().endswith(('.xlsx', '.xlsm'))]
        if valid:
            self.selected_files = valid
            self.var_bom.set(f"已拖入 {len(valid)} 个 BOM 文件")
            try:
                wb = openpyxl.load_workbook(valid[0], read_only=True)
                self.render_sheet_checkboxes(wb.sheetnames)
                wb.close()
            except Exception: pass

    def _on_drop_dbs(self, paths):
        for p in paths:
            if p.lower().endswith(('.xlsx', '.xlsm')) and not any(x['path'] == p for x in self.price_db_list):
                _, _, _, ac, ap = fast_inspect_acc(p)
                self.price_db_list.append({"path": p, "code_col": ac or "E", "price_col": ap or "N"})
        self._refresh_db_tree()
        self._save_cfg()

    def render_sheet_checkboxes(self, names):
        for w in self.sheet_box.winfo_children(): w.destroy()
        self.sheet_vars.clear()
        c, r = 0, 0
        for idx, sh in enumerate(names):
            var = tk.BooleanVar(value=(idx == 0 and not sh.startswith("(")))
            self.sheet_vars[sh] = var
            chk = tk.Checkbutton(self.sheet_box, text=sh, variable=var, bg=C_SUB, font=F_SMALL)
            chk.grid(row=r, column=c, padx=6, pady=2, sticky='w')
            c += 1
            if c >= 5: c = 0; r += 1

    def select_all_sheets(self):
        for v in self.sheet_vars.values(): v.set(True)

    def clear_all_sheets(self):
        for v in self.sheet_vars.values(): v.set(False)

    def choose_files(self):
        ps = filedialog.askopenfilenames(title="选择待核算 BOM Excel 文件", filetypes=[("Excel", "*.xlsx *.xlsm")])
        if ps:
            self.selected_files = list(ps)
            self.var_bom.set(f"已选定 {len(ps)} 个文件")
            try:
                wb = openpyxl.load_workbook(ps[0], read_only=True)
                self.render_sheet_checkboxes(wb.sheetnames)
                wb.close()
            except Exception: pass

    def choose_out(self):
        d = filedialog.askdirectory(title="选择保存位置")
        if d: self.var_out.set(d); self._save_cfg()

    def open_out(self):
        d = self.var_out.get().strip()
        if d and os.path.isdir(d): os.startfile(d)

    def _refresh_db_tree(self):
        for item in self.tree_db.get_children(): self.tree_db.delete(item)
        for idx, item in enumerate(self.price_db_list):
            self.tree_db.insert("", "end", iid=str(idx), values=(os.path.basename(item.get("path","")), item.get("code_col",""), item.get("price_col",""), item.get("path","")))
        if self.price_db_list:
            self.tree_db.selection_set('0')
            self.on_db_selected()

    def on_db_selected(self, _e=None):
        sel = self.tree_db.selection()
        if not sel: return
        self.cur_db = int(sel[0])
        item = self.price_db_list[self.cur_db]
        _, preview_rows, dropdown, _, _ = fast_inspect_acc(item.get("path", ""))
        self.combo_code['values'] = dropdown
        self.combo_price['values'] = dropdown
        def set_val(combo, let):
            matched = next((opt for opt in dropdown if parse_col_letter(opt) == let), let)
            combo.set(matched)
        set_val(self.combo_code, item.get("code_col",""))
        set_val(self.combo_price, item.get("price_col",""))
        self.render_preview(preview_rows)

    def on_col_changed(self, _e=None):
        if self.cur_db is None or self.cur_db >= len(self.price_db_list): return
        self.price_db_list[self.cur_db]["code_col"] = parse_col_letter(self.combo_code.get())
        self.price_db_list[self.cur_db]["price_col"] = parse_col_letter(self.combo_price.get())
        d = self.price_db_list[self.cur_db]
        self.tree_db.item(str(self.cur_db), values=(os.path.basename(d['path']), d['code_col'], d['price_col'], d['path']))
        self._save_cfg()

    def add_db(self):
        ps = filedialog.askopenfilenames(title="选择价格参考库 Excel", filetypes=[("Excel", "*.xlsx *.xlsm")])
        if ps:
            for p in ps:
                if any(x['path'] == p for x in self.price_db_list): continue
                _, _, _, ac, ap = fast_inspect_acc(p)
                self.price_db_list.append({"path": p, "code_col": ac or "E", "price_col": ap or "N"})
            self._refresh_db_tree()
            self._save_cfg()

    def del_db(self):
        sel = self.tree_db.selection()
        if not sel: return
        self.price_db_list.pop(int(sel[0]))
        self._refresh_db_tree()
        self._save_cfg()

    def move_db(self, delta):
        sel = self.tree_db.selection()
        if not sel: return
        i = int(sel[0]); j = i + delta
        if 0 <= j < len(self.price_db_list):
            self.price_db_list[i], self.price_db_list[j] = self.price_db_list[j], self.price_db_list[i]
            self._refresh_db_tree()
            self.tree_db.selection_set(str(j))
            # 必须同步刷新右侧明细，否则 cur_db 仍停在 0 号行，改列会改错文件
            self.on_db_selected()
            self._save_cfg()

    def render_preview(self, preview_rows):
        self.tree_pv.delete(*self.tree_pv.get_children())
        if not preview_rows: return
        ncol = max(len(r) for r in preview_rows)
        cols = [f"c{i}" for i in range(ncol)]
        self.tree_pv['columns'] = cols
        header = preview_rows[0]
        for i in range(ncol):
            h_text = str(header[i] or '') if i < len(header) else ''
            self.tree_pv.heading(f"c{i}", text=f"[{get_column_letter(i+1)}] {h_text}")
            self.tree_pv.column(f"c{i}", width=110, anchor="w")
        for row in preview_rows[1:]:
            vals = [('' if v is None else str(v))[:20] for v in list(row) + [''] * (ncol - len(row))]
            self.tree_pv.insert('', 'end', values=vals)

    def run_process(self):
        if not self.selected_files:
            messagebox.showwarning("提示", "请选择至少一个 BOM 文件！"); return
        out_dir = self.var_out.get().strip()
        if not out_dir:
            messagebox.showwarning("提示", "请先设置输出目录！"); return
        os.makedirs(out_dir, exist_ok=True)
        self._save_cfg()

        try: rate = float(self.var_rate.get().strip())
        except ValueError: rate = 7.20
        manual_cfg = {"code_let": self.var_m_code.get().strip(), "price_let": self.var_m_price.get().strip(), "amount_let": self.var_m_amount.get().strip()}
        sheets = [s for s, v in self.sheet_vars.items() if v.get() and not s.startswith("(")]

        _btn_txt = self.btn_run.cget('text')
        self.btn_run.config(state="disabled", text="核算中...")
        self.prog.config(maximum=len(self.selected_files), value=0)

        def _task():
            dbs = []
            for item in self.price_db_list:
                p = item['path']
                c_let, p_let = item['code_col'], item['price_col']
                if not os.path.exists(p): continue
                c_idx = openpyxl.utils.column_index_from_string(c_let) if c_let else 0
                p_idx = openpyxl.utils.column_index_from_string(p_let) if p_let else 0
                if c_idx <= 0 or p_idx <= 0: continue
                wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
                ws = wb.active
                p_map, max_idx = {}, max(c_idx - 1, p_idx - 1)
                for row in ws.iter_rows(min_row=2, values_only=False):
                    if len(row) <= max_idx: continue
                    code, price = row[c_idx - 1], row[p_idx - 1]
                    if code.value and price.value is not None:
                        c_str = str(code.value).strip()
                        val = parse_price_acc(price.value, price.number_format, rate)
                        if val is not None and (c_str not in p_map or (p_map[c_str] == 0 and val > 0)):
                            p_map[c_str] = val
                wb.close()
                dbs.append({"name": os.path.basename(p), "map": p_map})

            success = []
            for i, p in enumerate(self.selected_files, start=1):
                fn = os.path.basename(p)
                self.after(0, lambda cur=i, name=fn: (self.lb_status.config(text=f"核算中: {name}"),
                                                      self.lb_percent.config(text=f"{int(cur/len(self.selected_files)*100)}%"),
                                                      self.prog.config(value=cur)))
                dst = os.path.join(out_dir, fn)
                wb = openpyxl.load_workbook(p)
                target_sheets = [s for s in (sheets or [wb.sheetnames[0]]) if s in wb.sheetnames]
                for s_name in target_sheets:
                    ws = wb[s_name]
                    h_row = 1
                    header = [str(ws.cell(row=h_row, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
                    code_col = openpyxl.utils.column_index_from_string(manual_cfg["code_let"]) if manual_cfg.get("code_let") else 3
                    price_col = ws.max_column + 1
                    ws.cell(row=h_row, column=price_col, value="含税单价").font = Font(bold=True)
                    for r in range(h_row + 1, ws.max_row + 1):
                        c_val = str(ws.cell(row=r, column=code_col).value or "").strip()
                        if not c_val: continue
                        f_p = next((db["map"][c_val] for db in dbs if c_val in db.get("map", {})), None)
                        if f_p is not None:
                            ws.cell(row=r, column=price_col).value = f_p
                        else:
                            ws.cell(row=r, column=price_col).fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")
                wb.save(dst)
                success.append(dst)

            self.after(0, lambda: (self.btn_run.config(state="normal", text="▶  开始成本核算"),
                                   self.lb_status.config(text="核算完成！"),
                                   messagebox.askyesno("完成", f"共核算 {len(success)} 个文件，是否打开输出目录？") and os.startfile(out_dir)))
        def _safe_task():
            """统一兜底：后台线程若抛异常不能静默死亡，否则按钮会永久卡在『处理中』状态"""
            try:
                _task()
            except Exception as e:
                detail = f"{type(e).__name__}: {e}\n\n{traceback.format_exc()[-1200:]}"
                self.after(0, lambda: (self.btn_run.config(state="normal", text=_btn_txt),
                                       self.lb_status.config(text="执行失败，详见弹窗提示"),
                                       self.prog.config(value=0),
                                       messagebox.showerror("执行失败", detail)))
        threading.Thread(target=_safe_task, daemon=True).start()

# ==============================================================================
# 模块二：BOM 二供识别工具 (v2.1 完整复刻)
# ==============================================================================
class SecondSourceWorkbenchFrame(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg=C_BG)
        self.bom_files = []
        self.po_list = []
        self.cur_db = None
        self._inspect_cache = {}
        self._build_ui()

    def _build_ui(self):
        hwrap = tk.Frame(self, bg=C_CARD, height=54, highlightbackground=C_BORDER, highlightthickness=1)
        hwrap.pack(side='top', fill='x'); hwrap.pack_propagate(False)
        tk.Frame(hwrap, bg=C_PRIMARY, width=4).pack(side='left', fill='y')
        tbar = tk.Frame(hwrap, bg=C_CARD); tbar.pack(side='left', fill='both', expand=True, padx=16)
        tk.Label(tbar, text='BOM 二供识别工具', font=('微软雅黑', 12, 'bold'), bg=C_CARD, fg=C_PRIMARY).pack(side='left')
        tk.Label(tbar, text='│', font=('微软雅黑', 12), bg=C_CARD, fg=C_LINE).pack(side='left', padx=8)
        tk.Label(tbar, text='硬件 = PCBA 子树 · 非硬件四列留痕 · 总览独供率公式汇总', font=F_SMALL, bg=C_CARD, fg=C_HINT).pack(side='left')

        dock = tk.Frame(self, bg=C_CARD, height=100, highlightbackground=C_BORDER, highlightthickness=1)
        dock.pack(side='bottom', fill='x'); dock.pack_propagate(False)
        dc = tk.Frame(dock, bg=C_CARD); dc.pack(fill='both', expand=True, padx=18, pady=8)

        self.btn_run = tk.Button(dc, text='▶  开始识别二供', command=self.run_process,
                                 bg=C_PRIMARY, fg='#FFFFFF', activebackground=C_PRIM_HI, activeforeground='#FFFFFF',
                                 font=('微软雅黑', 11, 'bold'), relief='flat', bd=0, cursor='hand2', padx=28)
        self.btn_run.pack(side='right', fill='y', padx=(16, 0))

        left = tk.Frame(dc, bg=C_CARD); left.pack(side='left', fill='both', expand=True)
        legend = tk.Frame(left, bg='#F8FAFC', highlightbackground=C_BORDER, highlightthickness=1)
        legend.pack(side='top', fill='x', pady=(0, 3))
        tk.Label(legend, text='标记图例:', font=('微软雅黑', 8, 'bold'), bg='#F8FAFC', fg='#475569').pack(side='left', padx=(8, 6), pady=2)
        tk.Label(legend, text='  ', bg='#FFF3CD', relief='solid', bd=1).pack(side='left', padx=(0, 2), pady=2)
        tk.Label(legend, text='硬件 sheet：判定「否」的行标黄', font=F_SMALL, bg='#F8FAFC', fg='#475569').pack(side='left', padx=(0, 14), pady=2)
        tk.Label(legend, text='  ', bg='#FFFFFF', relief='solid', bd=1).pack(side='left', padx=(0, 2), pady=2)
        tk.Label(legend, text='非硬件 sheet：不着色，查阅「备注 / 供应商2」', font=F_SMALL, bg='#F8FAFC', fg='#475569').pack(side='left', pady=2)

        sl = tk.Frame(left, bg=C_CARD); sl.pack(side='top', fill='x', pady=(2, 2))
        self.lb_status = tk.Label(sl, text='准备就绪', font=F_TEXT, bg=C_CARD, fg=C_MUTED); self.lb_status.pack(side='left')
        self.lb_percent = tk.Label(sl, text='0%', font=('微软雅黑', 9, 'bold'), bg=C_CARD, fg=C_PRIMARY); self.lb_percent.pack(side='right')

        self.prog = ttk.Progressbar(left, orient='horizontal', mode='determinate')
        self.prog.pack(side='top', fill='x', pady=(2, 0))

        wrap = tk.Frame(self, bg=C_BG); wrap.pack(fill='both', expand=True)
        canvas = tk.Canvas(wrap, bg=C_BG, highlightthickness=0)
        vsb = ttk.Scrollbar(wrap, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side='right', fill='y')
        canvas.pack(side='left', fill='both', expand=True)

        main = tk.Frame(canvas, bg=C_BG)
        win_id = canvas.create_window((0, 0), window=main, anchor='nw')
        main.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>', lambda e: canvas.itemconfig(win_id, width=e.width))

        # 卡片 1
        c1 = make_card(main, ACC_BLUE); c1.pack(fill='x', padx=16, pady=(10, 8))
        h1 = make_sec_header(c1, '1', ACC_BLUE, '待识别 BOM', '支持文件 / 文件夹直接拖入')
        tk.Label(h1, text='输出：硬件 · 非硬件 · 总览 三 sheet', font=F_SMALL, bg=C_CARD, fg=C_HINT).pack(side='right')
        r1 = tk.Frame(c1, bg=C_CARD); r1.pack(fill='x', padx=14, pady=(0, 6))
        self.var_bom = tk.StringVar(value='尚未选择文件')
        tk.Entry(r1, textvariable=self.var_bom, state='readonly', font=F_TEXT, bg=C_SUB, fg=C_MUTED, relief='flat', highlightbackground=C_BORDER, highlightthickness=1).pack(side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        make_sub_btn(r1, '浏览文件...', self.choose_boms, padx=14).pack(side='right')

        lw = tk.Frame(c1, bg=C_CARD); lw.pack(fill='x', padx=14, pady=(0, 10))
        lbf = tk.Frame(lw, bg=C_BORDER, highlightbackground=C_BORDER, highlightthickness=1); lbf.pack(side='left', fill='x', expand=True)
        sb1 = ttk.Scrollbar(lbf, orient='vertical')
        self.bom_lb = tk.Listbox(lbf, height=3, font=F_SMALL, bg=C_SUB, fg=C_TEXT2, relief='flat', bd=0, yscrollcommand=sb1.set)
        sb1.config(command=self.bom_lb.yview); sb1.pack(side='right', fill='y'); self.bom_lb.pack(side='left', fill='both', expand=True)
        bb = tk.Frame(lw, bg=C_CARD); bb.pack(side='right', fill='y', padx=(8, 0))
        make_sub_btn(bb, '添加目录', self.choose_bom_dir, padx=8).pack(fill='x', pady=(0, 4))
        make_sub_btn(bb, '清空', self.clear_boms, padx=8).pack(fill='x')

        # 卡片 2
        c2 = make_card(main, ACC_GREEN); c2.pack(fill='both', expand=True, padx=16, pady=(0, 8))
        h2 = make_sec_header(c2, '2', ACC_GREEN, '采购订单数据库', '自上而下按顺序作为检索优先级')
        tb = tk.Frame(h2, bg=C_CARD); tb.pack(side='right')
        for txt, cmd in [('+ 添加订单表', self.choose_pos), ('添加目录', self.choose_po_dir), ('删除', self.del_po), ('▲ 优先', lambda: self.move_po(-1)), ('▼ 下移', lambda: self.move_po(1))]:
            make_sub_btn(tb, txt, cmd, padx=8).pack(side='left', padx=2)

        dbf = tk.Frame(c2, bg=C_BORDER, highlightbackground=C_BORDER, highlightthickness=1); dbf.pack(fill='x', padx=14)
        sb2 = ttk.Scrollbar(dbf, orient='vertical')
        self.tree_db = ttk.Treeview(dbf, columns=('name', 'code', 'sup', 'date', 'path'), show='headings', height=4, selectmode='browse', yscrollcommand=sb2.set)
        sb2.config(command=self.tree_db.yview); sb2.pack(side='right', fill='y')
        for k, t, w in [('name', '订单表文件名', 240), ('code', '料号列', 70), ('sup', '供应商列', 80), ('date', '下单日期列', 95), ('path', '所在路径', 380)]:
            self.tree_db.heading(k, text=t)
            self.tree_db.column(k, width=w, anchor='center' if k in ('code', 'sup', 'date') else 'w')
        self.tree_db.pack(side='left', fill='x', expand=True)
        self.tree_db.bind('<<TreeviewSelect>>', self.on_po_selected)

        bar2 = tk.Frame(c2, bg=C_SUB, highlightbackground=C_BORDER, highlightthickness=1); bar2.pack(fill='x', padx=14, pady=(6, 6))
        tk.Label(bar2, text='选中行 · 列映射微调:', font=('微软雅黑', 8, 'bold'), bg=C_SUB, fg='#334155').pack(side='left', padx=(8, 4), pady=4)
        self.combo_code = ttk.Combobox(bar2, font=F_SMALL, state='readonly', width=16)
        self.combo_sup = ttk.Combobox(bar2, font=F_SMALL, state='readonly', width=16)
        self.combo_date = ttk.Combobox(bar2, font=F_SMALL, state='readonly', width=16)
        for label, cb in [('料号列:', self.combo_code), ('供应商列:', self.combo_sup), ('日期列:', self.combo_date)]:
            tk.Label(bar2, text=label, font=F_SMALL, bg=C_SUB, fg=C_MUTED).pack(side='left', padx=(6, 0))
            cb.pack(side='left', padx=2); cb.bind('<<ComboboxSelected>>', self.on_col_changed)

        pv = tk.Frame(c2, bg=C_CARD); pv.pack(fill='both', expand=True, padx=14, pady=(0, 10))
        tk.Label(pv, text='▼ 订单表样本数据透视（核对列标与数据）:', font=('微软雅黑', 8, 'bold'), bg=C_CARD, fg=C_HINT).pack(anchor='w', pady=(0, 3))
        grid = tk.Frame(pv, bg=C_BORDER, highlightbackground=C_BORDER, highlightthickness=1); grid.pack(fill='both', expand=True)
        sy = ttk.Scrollbar(grid, orient='vertical'); sx = ttk.Scrollbar(grid, orient='horizontal')
        self.tree_pv = ttk.Treeview(grid, show='headings', yscrollcommand=sy.set, xscrollcommand=sx.set, height=3)
        sy.config(command=self.tree_pv.yview); sx.config(command=self.tree_pv.xview)
        sy.pack(side='right', fill='y'); sx.pack(side='bottom', fill='x'); self.tree_pv.pack(side='left', fill='both', expand=True)

        # 卡片 3
        c3 = make_card(main, ACC_AMBER); c3.pack(fill='x', padx=16, pady=(0, 8))
        r3 = tk.Frame(c3, bg=C_CARD); r3.pack(fill='x', padx=14, pady=8)
        tk.Label(r3, text='3', font=('Arial', 9, 'bold'), bg=ACC_AMBER, fg='#FFFFFF', width=3, pady=2).pack(side='left', padx=(0, 9))
        tk.Label(r3, text='输出设置', font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(side='left')
        self.var_suffix = tk.BooleanVar(value=True)
        tk.Checkbutton(r3, text='加 _二供拆分 后缀', variable=self.var_suffix, bg=C_CARD, font=F_SMALL).pack(side='right', padx=6)
        make_sub_btn(r3, '打开目录', self.open_out, padx=10).pack(side='right', padx=4)
        make_sub_btn(r3, '更改文件夹...', self.choose_out, padx=10).pack(side='right', padx=4)
        self.var_out = tk.StringVar(value=r"D:\工作\在研项目\二供识别结果")
        tk.Entry(r3, textvariable=self.var_out, font=F_TEXT, bg=C_SUB, fg=C_TEXT, relief='flat', highlightbackground=C_BORDER, highlightthickness=1).pack(side='left', fill='x', expand=True, ipady=4, padx=(12, 0))

        # 卡片 4
        c4 = make_card(main, ACC_SLATE); c4.pack(fill='both', expand=True, padx=16, pady=(0, 12))
        h4 = make_sec_header(c4, '4', ACC_SLATE, '运行日志')
        make_sub_btn(h4, '清空', lambda: self.log.delete('1.0', 'end'), padx=8).pack(side='right')
        self.log = scrolledtext.ScrolledText(c4, height=5, font=('Consolas', 9), bg='#F8FAFC', relief='flat', highlightbackground=C_BORDER, highlightthickness=1)
        self.log.pack(fill='both', expand=True, padx=14, pady=(0, 10))
        self.log.insert('end', '就绪。请选择 BOM、采购订单表与输出目录，然后点「开始识别二供」。\n')

        enable_file_drop(c1, self._on_drop_boms, self)
        enable_file_drop(c2, self._on_drop_pos, self)

    def _on_drop_boms(self, paths):
        for p in paths:
            if p.lower().endswith(('.xlsx', '.xlsm')) and p not in self.bom_files:
                self.bom_files.append(p)
                self.bom_lb.insert("end", os.path.basename(p))
        self.var_bom.set(f"已选择 {len(self.bom_files)} 个 BOM 文件")

    def _on_drop_pos(self, paths):
        for p in paths:
            if p.lower().endswith(('.xlsx', '.xlsm')) and not any(x['path'] == p for x in self.po_list):
                self.po_list.append({"path": p, "code_col": "E", "supplier_col": "D", "date_col": "B"})
        self.refresh_po_tree()

    def choose_boms(self):
        ps = filedialog.askopenfilenames(title="选择 BOM 文件", filetypes=[("Excel", "*.xlsx *.xlsm")])
        if ps:
            for p in ps:
                if p not in self.bom_files:
                    self.bom_files.append(p)
                    self.bom_lb.insert("end", os.path.basename(p))
            self.var_bom.set(f"已选定 {len(self.bom_files)} 个 BOM 文件")

    def choose_bom_dir(self):
        d = filedialog.askdirectory(title="选择包含 BOM 的目录")
        if d:
            for f in sorted(os.listdir(d)):
                if f.lower().endswith(('.xlsx', '.xlsm')):
                    p = os.path.join(d, f)
                    if p not in self.bom_files:
                        self.bom_files.append(p)
                        self.bom_lb.insert("end", f)
            self.var_bom.set(f"已选定 {len(self.bom_files)} 个 BOM 文件")

    def clear_boms(self):
        self.bom_files.clear()
        self.bom_lb.delete(0, "end")
        self.var_bom.set("尚未选择文件")

    def choose_pos(self):
        ps = filedialog.askopenfilenames(title="选择采购订单表", filetypes=[("Excel", "*.xlsx *.xlsm")])
        if ps:
            for p in ps:
                # 去重：重复添加会让同一份表被反复解析，索引里出现重复供应商
                if any(x['path'] == p for x in self.po_list):
                    continue
                self.po_list.append({"path": p, "code_col": "E", "supplier_col": "D", "date_col": "B"})
            self.refresh_po_tree()

    def choose_po_dir(self):
        d = filedialog.askdirectory(title="选择包含订单表的目录")
        if d:
            for f in sorted(os.listdir(d)):
                if f.lower().endswith(('.xlsx', '.xlsm')):
                    p = os.path.join(d, f)
                    if any(x['path'] == p for x in self.po_list):
                        continue
                    self.po_list.append({"path": p, "code_col": "E", "supplier_col": "D", "date_col": "B"})
            self.refresh_po_tree()

    def del_po(self):
        sel = self.tree_db.selection()
        if not sel: return
        self.po_list.pop(int(sel[0]))
        self.refresh_po_tree()

    def move_po(self, delta):
        sel = self.tree_db.selection()
        if not sel: return
        i = int(sel[0]); j = i + delta
        if 0 <= j < len(self.po_list):
            self.po_list[i], self.po_list[j] = self.po_list[j], self.po_list[i]
            self.refresh_po_tree()
            self.tree_db.selection_set(str(j))
            # 必须同步刷新右侧列配置，否则 cur_db 停在 0 号行会改错文件
            self.on_po_selected()

    def refresh_po_tree(self):
        for item in self.tree_db.get_children(): self.tree_db.delete(item)
        for idx, d in enumerate(self.po_list):
            self.tree_db.insert("", "end", iid=str(idx), values=(os.path.basename(d['path']), d.get('code_col',''), d.get('supplier_col',''), d.get('date_col',''), d['path']))
        if self.po_list:
            self.tree_db.selection_set('0')
            self.on_po_selected()

    def on_po_selected(self, _e=None):
        sel = self.tree_db.selection()
        if not sel: return
        self.cur_db = int(sel[0])
        d = self.po_list[self.cur_db]
        col_letters, preview_rows, dropdown, _, _ = fast_inspect_acc(d['path'])
        for cb in (self.combo_code, self.combo_sup, self.combo_date): cb['values'] = dropdown
        def set_val(combo, let):
            matched = next((opt for opt in dropdown if parse_col_letter(opt) == let), let)
            combo.set(matched)
        set_val(self.combo_code, d.get('code_col',''))
        set_val(self.combo_sup, d.get('supplier_col',''))
        set_val(self.combo_date, d.get('date_col',''))
        self.render_preview(preview_rows)

    def on_col_changed(self, _e=None):
        if self.cur_db is None or self.cur_db >= len(self.po_list): return
        self.po_list[self.cur_db]['code_col'] = parse_col_letter(self.combo_code.get())
        self.po_list[self.cur_db]['supplier_col'] = parse_col_letter(self.combo_sup.get())
        self.po_list[self.cur_db]['date_col'] = parse_col_letter(self.combo_date.get())
        d = self.po_list[self.cur_db]
        self.tree_db.item(str(self.cur_db), values=(os.path.basename(d['path']), d['code_col'], d['supplier_col'], d['date_col'], d['path']))

    def render_preview(self, preview_rows):
        self.tree_pv.delete(*self.tree_pv.get_children())
        if not preview_rows: return
        ncol = max(len(r) for r in preview_rows)
        cols = [f"c{i}" for i in range(ncol)]
        self.tree_pv['columns'] = cols
        header = preview_rows[0]
        for i in range(ncol):
            h_text = str(header[i] or '') if i < len(header) else ''
            self.tree_pv.heading(f"c{i}", text=f"[{get_column_letter(i+1)}] {h_text}")
            self.tree_pv.column(f"c{i}", width=110, anchor="w")
        for row in preview_rows[1:]:
            vals = [('' if v is None else str(v))[:20] for v in list(row) + [''] * (ncol - len(row))]
            self.tree_pv.insert('', 'end', values=vals)

    def choose_out(self):
        d = filedialog.askdirectory(title="选择输出目录")
        if d: self.var_out.set(d)

    def open_out(self):
        d = self.var_out.get().strip()
        if d and os.path.isdir(d): os.startfile(d)

    def run_process(self):
        if not self.bom_files:
            messagebox.showwarning("提示", "请选择至少一个 BOM 文件！"); return
        if not self.po_list:
            messagebox.showwarning("提示", "请添加采购订单表！"); return
        out_dir = self.var_out.get().strip()
        if not out_dir:
            messagebox.showwarning("提示", "请先设置输出目录！"); return
        os.makedirs(out_dir, exist_ok=True)

        _btn_txt = self.btn_run.cget('text')
        self.btn_run.config(state="disabled", text="识别中...")
        self.log.insert("end", "\n================ 开始二供识别 ================\n")
        self.prog.config(maximum=len(self.bom_files) + 1, value=0)

        def _task():
            index = {}
            for db in self.po_list:
                p = db['path']
                # 列字母可能为空/非法（用户未选列时 parse_col_letter 返回 ''），必须兜底否则抛 ValueError
                c_let = (db.get('code_col') or 'E').strip().upper() or 'E'
                s_let = (db.get('supplier_col') or 'D').strip().upper() or 'D'
                try:
                    c_idx = openpyxl.utils.column_index_from_string(c_let)
                    s_idx = openpyxl.utils.column_index_from_string(s_let)
                except Exception:
                    self.after(0, lambda n=os.path.basename(p): self.log.insert(
                        "end", f"[跳过] {n}：列标识不合法({c_let}/{s_let})，请在右侧重新选择采购订单编码列/供应商列\n"))
                    continue
                if not os.path.exists(p) or min(c_idx, s_idx) <= 0: continue
                wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
                ws = wb.active
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if len(row) < max(c_idx, s_idx): continue
                    c = str(row[c_idx - 1] or '').strip().upper()
                    s = str(row[s_idx - 1] or '').strip()
                    if c and s:
                        index.setdefault(c, []).append(s)
                wb.close()

            res_paths = []
            for i, bom_p in enumerate(self.bom_files, start=2):
                fn = os.path.basename(bom_p)
                self.after(0, lambda f=fn, cur=i: (self.log.insert("end", f"[处理 BOM] {f}\n"),
                                                   self.lb_status.config(text=f"识别中: {f}"),
                                                   self.lb_percent.config(text=f"{int(cur/(len(self.bom_files)+1)*100)}%"),
                                                   self.prog.config(value=cur)))
                wb = openpyxl.load_workbook(bom_p)
                ws = wb.active
                h_row = 1
                # 注意用 min(...)+1，否则最后一行(第40行)的表头会被漏掉
                for r in range(1, min(ws.max_row, 40) + 1):
                    row_vals = [str(ws.cell(row=r, column=c).value or '') for c in range(1, 20)]
                    if any("料品编码" in v or "物料编码" in v for v in row_vals):
                        h_row = r; break

                smap = {str(ws.cell(row=h_row, column=c).value or '').strip(): c for c in range(1, ws.max_column + 1)}
                if '料品编码' not in smap and '物料编码' not in smap:
                    self.after(0, lambda n=fn: self.log.insert(
                        "end", f"[跳过] {n}：未找到『料品编码/物料编码』列，请确认是否为系统导出的 BOM 明细表\n"))
                    wb.close()
                    continue
                code_col = smap.get('料品编码', smap.get('物料编码', 3))
                level_col = smap.get('展开级别', 2)

                nwb = Workbook()
                ws_hw = nwb.active; ws_hw.title = '硬件'
                ws_nh = nwb.create_sheet('非硬件')
                cols_to_keep = ['行号', '展开级别', '料品编码', '子项类型', '料品名称', '规格', '单位名称', '标准用量', '生效日期']
                keep_src = {n: smap[n] for n in cols_to_keep if n in smap}

                def _pick(row_idx, name):
                    """取源表指定列的值；列不存在时返回 None，避免误取第 1 列（行号）的值"""
                    src_c = keep_src.get(name)
                    return ws.cell(row=row_idx, column=src_c).value if src_c else None

                hw_h = cols_to_keep + ['本项目是否有二供/替代料', '供应商1', '供应商2']
                nh_h = cols_to_keep + ['本项目是否有二供/替代料', '备注', '供应商1', '供应商2']
                for ci, h in enumerate(hw_h, 1): ws_hw.cell(row=1, column=ci, value=h).font = Font(bold=True)
                for ci, h in enumerate(nh_h, 1): ws_nh.cell(row=1, column=ci, value=h).font = Font(bold=True)

                r_hw, r_nh = 2, 2
                in_hw = False
                for r in range(h_row + 1, ws.max_row + 1):
                    c_val = str(ws.cell(row=r, column=code_col).value or '').strip().upper()
                    if not c_val: continue
                    lvl = ws.cell(row=r, column=level_col).value
                    try: lvl = float(lvl)
                    except Exception: lvl = 1.0
                    if c_val.startswith('2PCBA'): in_hw = True
                    elif lvl <= 1.0: in_hw = False

                    sups = list(dict.fromkeys(index.get(c_val, [])))
                    s1 = sups[0] if sups else "无采购记录"
                    s2 = sups[1] if len(sups) > 1 else ""
                    has_sec = "是" if s2 else "否"

                    if in_hw:
                        for ci, n in enumerate(cols_to_keep, 1): ws_hw.cell(row=r_hw, column=ci, value=_pick(r, n))
                        ws_hw.cell(row=r_hw, column=len(cols_to_keep)+1, value=has_sec)
                        ws_hw.cell(row=r_hw, column=len(cols_to_keep)+2, value=s1 if c_val[:5] in ('2PCBA','2PCB0') else '')
                        ws_hw.cell(row=r_hw, column=len(cols_to_keep)+3, value=s2 if c_val[:5] in ('2PCBA','2PCB0') else '')
                        if has_sec == "否":
                            for cc in range(1, len(hw_h) + 1): ws_hw.cell(row=r_hw, column=cc).fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
                        r_hw += 1
                    else:
                        for ci, n in enumerate(cols_to_keep, 1): ws_nh.cell(row=r_nh, column=ci, value=_pick(r, n))
                        ws_nh.cell(row=r_nh, column=len(cols_to_keep)+1, value=has_sec)
                        ws_nh.cell(row=r_nh, column=len(cols_to_keep)+2, value='已验证' if s2 else '选型前置')
                        ws_nh.cell(row=r_nh, column=len(cols_to_keep)+3, value=s1)
                        ws_nh.cell(row=r_nh, column=len(cols_to_keep)+4, value=s2)
                        r_nh += 1
                wb.close()
                base = os.path.splitext(fn)[0]
                dst = os.path.join(out_dir, base + ("_二供拆分(硬件+非硬件).xlsx" if self.var_suffix.get() else "_二供识别结果.xlsx"))
                nwb.save(dst)
                res_paths.append(dst)

            self.after(0, lambda: (self.btn_run.config(state="normal", text="▶  开始识别二供"),
                                   self.lb_status.config(text="二供识别完成！"),
                                   self.lb_percent.config(text="100%"),
                                   self.log.insert("end", f"✓ 识别完成！生成 {len(res_paths)} 个文件。\n"),
                                   messagebox.askyesno("完成", f"共生成 {len(res_paths)} 个结果文件，是否打开目录？") and os.startfile(out_dir)))
        def _safe_task():
            """统一兜底：后台线程若抛异常不能静默死亡，否则按钮会永久卡在『处理中』状态"""
            try:
                _task()
            except Exception as e:
                detail = f"{type(e).__name__}: {e}\n\n{traceback.format_exc()[-1200:]}"
                self.after(0, lambda: (self.btn_run.config(state="normal", text=_btn_txt),
                                       self.lb_status.config(text="执行失败，详见弹窗提示"),
                                       self.prog.config(value=0),
                                       messagebox.showerror("执行失败", detail)))
        threading.Thread(target=_safe_task, daemon=True).start()

# ==============================================================================
# 模块三：每周研发订单数据清洗与合并
# ==============================================================================
class WeeklyOrderWorkbenchFrame(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg=C_BG)
        self.file_paths = []
        self._build_ui()

    def _build_ui(self):
        hwrap = tk.Frame(self, bg=C_CARD, height=54, highlightbackground=C_BORDER, highlightthickness=1)
        hwrap.pack(side='top', fill='x'); hwrap.pack_propagate(False)
        tk.Frame(hwrap, bg=C_PRIMARY, width=4).pack(side='left', fill='y')
        tbar = tk.Frame(hwrap, bg=C_CARD); tbar.pack(side='left', fill='both', expand=True, padx=16)
        tk.Label(tbar, text='每周研发订单清洗与合并', font=('微软雅黑', 12, 'bold'), bg=C_CARD, fg=C_PRIMARY).pack(side='left')
        tk.Label(tbar, text='│', font=('微软雅黑', 12), bg=C_CARD, fg=C_LINE).pack(side='left', padx=8)
        tk.Label(tbar, text='过滤近7天业务日期 · 研发中心专标剔除 · 多工厂 Sheet 聚合归一', font=F_SMALL, bg=C_CARD, fg=C_HINT).pack(side='left')

        dock = tk.Frame(self, bg=C_CARD, height=100, highlightbackground=C_BORDER, highlightthickness=1)
        dock.pack(side='bottom', fill='x'); dock.pack_propagate(False)
        dc = tk.Frame(dock, bg=C_CARD); dc.pack(fill='both', expand=True, padx=18, pady=8)

        self.btn_run = tk.Button(dc, text='▶  开始清洗订单', command=self.run_process,
                                 bg=C_PRIMARY, fg='#FFFFFF', activebackground=C_PRIM_HI, activeforeground='#FFFFFF',
                                 font=('微软雅黑', 11, 'bold'), relief='flat', bd=0, cursor='hand2', padx=28)
        self.btn_run.pack(side='right', fill='y', padx=(16, 0))

        left = tk.Frame(dc, bg=C_CARD); left.pack(side='left', fill='both', expand=True)

        sl = tk.Frame(left, bg=C_CARD); sl.pack(side='top', fill='x', pady=(10, 2))
        self.lb_status = tk.Label(sl, text='准备就绪', font=F_TEXT, bg=C_CARD, fg=C_MUTED); self.lb_status.pack(side='left')
        self.lb_percent = tk.Label(sl, text='0%', font=('微软雅黑', 9, 'bold'), bg=C_CARD, fg=C_PRIMARY); self.lb_percent.pack(side='right')

        self.prog = ttk.Progressbar(left, orient='horizontal', mode='determinate')
        self.prog.pack(side='top', fill='x', pady=(2, 0))

        wrap = tk.Frame(self, bg=C_BG); wrap.pack(fill='both', expand=True)
        main = tk.Frame(wrap, bg=C_BG); main.pack(fill='both', expand=True)

        c1 = make_card(main, ACC_BLUE); c1.pack(fill='x', padx=16, pady=(10, 8))
        h1 = make_sec_header(c1, '1', ACC_BLUE, '选择采购订单源文件', '支持多选与直接拖入')
        r1 = tk.Frame(c1, bg=C_CARD); r1.pack(fill='x', padx=14, pady=(0, 8))
        self.var_files = tk.StringVar(value='尚未选择源订单文件')
        tk.Entry(r1, textvariable=self.var_files, state='readonly', font=F_TEXT, bg=C_SUB, fg=C_MUTED, relief='flat', highlightbackground=C_BORDER, highlightthickness=1).pack(side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        make_sub_btn(r1, '浏览文件...', self.choose_files, padx=14).pack(side='right')

        c2 = make_card(main, ACC_AMBER); c2.pack(fill='x', padx=16, pady=(0, 8))
        r2 = tk.Frame(c2, bg=C_CARD); r2.pack(fill='x', padx=14, pady=8)
        tk.Label(r2, text='2', font=('Arial', 9, 'bold'), bg=ACC_AMBER, fg='#FFFFFF', width=3, pady=2).pack(side='left', padx=(0, 9))
        tk.Label(r2, text='输出设置', font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(side='left')
        make_sub_btn(r2, '打开目录', lambda: os.startfile(self.var_out.get()) if os.path.exists(self.var_out.get()) else None, padx=10).pack(side='right', padx=4)
        make_sub_btn(r2, '更改文件夹...', self.choose_out, padx=10).pack(side='right', padx=4)
        self.var_out = tk.StringVar(value=r"D:\工作\每周研发订单处理\处理后数据")
        tk.Entry(r2, textvariable=self.var_out, font=F_TEXT, bg=C_SUB, fg=C_TEXT, relief='flat', highlightbackground=C_BORDER, highlightthickness=1).pack(side='left', fill='x', expand=True, ipady=4, padx=(12, 0))

        c3 = make_card(main, ACC_SLATE); c3.pack(fill='both', expand=True, padx=16, pady=(0, 12))
        h3 = make_sec_header(c3, '3', ACC_SLATE, '运行与清洗日志')
        make_sub_btn(h3, '清空', lambda: self.log.delete('1.0', 'end'), padx=8).pack(side='right')
        self.log = scrolledtext.ScrolledText(c3, height=8, font=('Consolas', 9), bg='#F8FAFC', relief='flat', highlightbackground=C_BORDER, highlightthickness=1)
        self.log.pack(fill='both', expand=True, padx=14, pady=(0, 10))
        self.log.insert('end', '就绪。自动支持上海、仪征、合肥及委外订单工厂分流。\n')

        enable_file_drop(c1, self._on_drop_files, self)

    def _on_drop_files(self, paths):
        valid = [p for p in paths if p.lower().endswith(('.xlsx', '.xls'))]
        if valid:
            self.file_paths = valid
            self.var_files.set(f"已拖入 {len(valid)} 个订单文件")

    def choose_files(self):
        ps = filedialog.askopenfilenames(title="选择订单 Excel 文件", filetypes=[("Excel", "*.xlsx *.xls")])
        if ps:
            self.file_paths = list(ps)
            self.var_files.set(f"已选定 {len(ps)} 个文件")

    def choose_out(self):
        d = filedialog.askdirectory(title="选择保存位置")
        if d: self.var_out.set(d)

    def run_process(self):
        if not self.file_paths:
            messagebox.showwarning("提示", "请选择需要清洗的文件！"); return
        out_dir = self.var_out.get().strip()
        if not out_dir:
            messagebox.showwarning("提示", "请先设置保存位置！"); return
        os.makedirs(out_dir, exist_ok=True)

        _btn_txt = self.btn_run.cget('text')
        self.btn_run.config(state="disabled", text="清洗中...")
        self.prog.config(maximum=len(self.file_paths), value=0)

        def _task():
            output_order = ["上海", "仪征", "仪征委外", "合肥", "合肥委外"]
            # 先长后短匹配：否则 Sheet「仪征委外」会先命中「仪征」，被错误归入非委外分组
            match_keys = sorted(output_order, key=len, reverse=True)
            collected = {k: [] for k in output_order}
            for idx, p in enumerate(self.file_paths, 1):
                fn = os.path.basename(p)
                self.after(0, lambda i=idx, f=fn: (self.lb_status.config(text=f"清洗中: {f}"), self.prog.config(value=i)))
                try:
                    excel_f = pd.ExcelFile(p)
                    for sh in excel_f.sheet_names:
                        matched = next((k for k in match_keys if k in str(sh) or k in fn), None)
                        if matched:
                            df = pd.read_excel(p, sheet_name=sh, skiprows=1)
                            if not df.empty:
                                collected[matched].append(df)
                except Exception as e:
                    self.after(0, lambda err=e: self.log.insert("end", f"  ⚠ 解析异常: {err}\n"))

            # 未匹配到任何数据时必须提前返回：否则会生成一张没有任何工作表的空 xlsx，Excel 打开即报错
            if not any(collected.values()):
                self.after(0, lambda: (self.btn_run.config(state="normal", text=_btn_txt),
                                       self.lb_status.config(text="未匹配到订单数据"),
                                       self.log.insert("end", "✗ 未识别到 上海/仪征/合肥(含委外) 相关 Sheet 或有数据行，未生成文件。\n"),
                                       messagebox.showwarning("提示", "源文件中未识别到可清洗的订单 Sheet，请检查表名是否包含 上海/仪征/合肥。")))
                return

            out_fn = f"{datetime.now().strftime('%Y.%m.%d')}研发订单.xlsx"
            out_p = os.path.join(out_dir, out_fn)
            with pd.ExcelWriter(out_p, engine="openpyxl") as writer:
                for sh in output_order:
                    if collected[sh]:
                        pd.concat(collected[sh], ignore_index=True).to_excel(writer, sheet_name=sh, index=False)

            self.after(0, lambda: (self.btn_run.config(state="normal", text=_btn_txt),
                                   self.lb_status.config(text="订单清洗完成！"),
                                   self.lb_percent.config(text="100%"),
                                   self.log.insert("end", f"✓ 导出完成: {out_p}\n"),
                                   messagebox.askyesno("完成", f"研发订单清洗完成！\n是否打开输出目录？") and os.startfile(out_dir)))
        def _safe_task():
            """统一兜底：后台线程若抛异常不能静默死亡，否则按钮会永久卡在『处理中』状态"""
            try:
                _task()
            except Exception as e:
                detail = f"{type(e).__name__}: {e}\n\n{traceback.format_exc()[-1200:]}"
                self.after(0, lambda: (self.btn_run.config(state="normal", text=_btn_txt),
                                       self.lb_status.config(text="执行失败，详见弹窗提示"),
                                       self.prog.config(value=0),
                                       messagebox.showerror("执行失败", detail)))
        threading.Thread(target=_safe_task, daemon=True).start()

# ==============================================================================
# 主应用入口：原生 ICO 图标注入 + Grid 杜绝挤压排版
# ==============================================================================
class MainApp:
    def __init__(self, root):
        self.root = root

        # 1. 强制独立 Windows AppUserModelID（保证任务栏独立，杜绝系统羽毛图标）
        #    模块级已提前调用过；这里再设一次是幂等的，防止被其它入口改动
        set_taskbar_app_id()

        self.root.title("派能科技 · 研发采购与成本综合管理工作台")
        self.root.geometry("1280x880")
        self.root.minsize(1080, 720)
        self.root.configure(bg=C_BG)
        self._center_window(1280, 880)

        # 2. 注入像素级标准原生 ICO（若存在 PNG 则自动转成超清 ICO 并挂接）
        self._setup_crisp_native_icon()

        # 主界面左侧导航 + 右侧容器
        self.nav_frame = tk.Frame(self.root, bg='#FFFFFF', width=220, highlightbackground=C_BORDER, highlightthickness=1)
        self.nav_frame.pack(side="left", fill="y")
        self.nav_frame.pack_propagate(False)

        self.main_container = tk.Frame(self.root, bg=C_BG)
        self.main_container.pack(side="right", fill="both", expand=True)

        self.nav_buttons = {}
        self.frames = {}
        self._build_sidebar()
        self._init_pages()
        self.switch_page("second_source")

    def _center_window(self, w, h):
        self.root.update_idletasks()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        self.root.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

    def _setup_crisp_native_icon(self):
        """挂接原生图标，保证标题栏/任务栏图标清晰不糊。

        关键点（旧版发虚的真正原因）：
        Tk 的 iconbitmap 内部用 LoadImage(LR_DEFAULTSIZE) 取的是 32px 图标，
        标题栏需要 16px 时由系统二次缩放 -> 必然发虚。
        因此这里改为自己用 LoadImageW 按"精确像素尺寸"取图，再用 WM_SETICON 直接挂到窗口上：
          ICON_SMALL(16px) -> 标题栏
          ICON_BIG(32px)   -> 任务栏 / Alt+Tab

        兼容两种运行环境：
        - 源码运行：脚本目录读取 calculator_hd.png / .ico
        - 打包运行：优先 sys._MEIPASS（--add-data 释放目录），其次 exe 所在目录
        """
        def _find_res(name):
            seen = set()
            for dd in (RESOURCE_DIR, BASE_DIR):
                if not dd or dd in seen:
                    continue
                seen.add(dd)
                p = os.path.join(dd, name)
                if os.path.exists(p):
                    return p
            return None

        ico_path = _find_res("calculator_hd.ico")
        png_path = _find_res("calculator_hd.png")

        # 若无 ico 则由 png 现生成（顺带裁掉透明留白，让小尺寸图标更清晰）
        if not ico_path and png_path:
            for out_dir in (os.path.dirname(png_path), tempfile.gettempdir()):
                try:
                    cand = os.path.join(out_dir, "calculator_hd.ico")
                    _make_multi_size_ico(png_path, cand)
                    ico_path = cand
                    break
                except Exception:
                    continue

        # 1) 先用 Tk 原生方式兜底（非 Windows 或 WM_SETICON 失败时仍有图标）
        if ico_path:
            try:
                self.root.iconbitmap(default=ico_path)
            except Exception:
                pass
            # 2) 再用 Win32 WM_SETICON 按精确尺寸覆盖，得到点对点清晰渲染
            if os.name == 'nt':
                self._apply_native_window_icon(ico_path)
                # 窗口 map 之后 Tk 会重新设置一次类图标，这里补挂两次确保最终生效
                for delay in (120, 600):
                    try:
                        self.root.after(delay, lambda p=ico_path: self._apply_native_window_icon(p))
                    except Exception:
                        pass
                return

        # 兜底：iconphoto 多尺寸注入（PhotoImage 必须持有引用，否则被 GC 后图标变空白）
        if png_path:
            try:
                raw = Image.open(png_path).convert("RGBA")
                self._icon_16 = ImageTk.PhotoImage(raw.resize((16, 16), Image.Resampling.LANCZOS))
                self._icon_32 = ImageTk.PhotoImage(raw.resize((32, 32), Image.Resampling.LANCZOS))
                self._icon_256 = ImageTk.PhotoImage(raw.resize((256, 256), Image.Resampling.LANCZOS))
                self.root.iconphoto(True, self._icon_256, self._icon_32, self._icon_16)
            except Exception:
                pass

    def _apply_native_window_icon(self, ico_path):
        """用 Win32 按精确尺寸挂接图标：小图标=16px(标题栏)，大图标=32px(任务栏/Alt+Tab)"""
        try:
            user32 = ctypes.windll.user32
            IMAGE_ICON, LR_LOADFROMFILE = 1, 0x00000010
            WM_SETICON, ICON_SMALL, ICON_BIG = 0x0080, 0, 1
            SM_CXICON, SM_CXSMICON = 11, 49

            user32.LoadImageW.restype = ctypes.c_void_p
            user32.LoadImageW.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_uint,
                                          ctypes.c_int, ctypes.c_int, ctypes.c_uint]
            user32.SendMessageW.restype = ctypes.c_ssize_t
            user32.SendMessageW.argtypes = [ctypes.c_void_p, ctypes.c_uint,
                                            ctypes.c_size_t, ctypes.c_ssize_t]
            user32.GetAncestor.restype = ctypes.c_void_p
            user32.GetAncestor.argtypes = [ctypes.c_void_p, ctypes.c_uint]

            # winfo_id() 拿到的是 Tk 的客户区窗口，需要向上找真正的顶层窗口
            hwnd = ctypes.c_void_p(self.root.winfo_id())
            top = user32.GetAncestor(hwnd, 2) or hwnd  # GA_ROOT

            def _load(size):
                if size <= 0:
                    return None
                h = user32.LoadImageW(None, ico_path, IMAGE_ICON, size, size, LR_LOADFROMFILE)
                return h or None

            small_size = user32.GetSystemMetrics(SM_CXSMICON) or 16   # 高 DPI 下可能是 20/24
            big_size = user32.GetSystemMetrics(SM_CXICON) or 32
            h_small = _load(small_size) or _load(16)
            h_big = _load(big_size) or _load(32)
            if h_small:
                user32.SendMessageW(top, WM_SETICON, ICON_SMALL, h_small)
            if h_big:
                user32.SendMessageW(top, WM_SETICON, ICON_BIG, h_big)
            # 保留句柄引用，窗口销毁前不能被回收
            self._hicons = [h for h in (h_small, h_big) if h]
            return bool(self._hicons)
        except Exception:
            return False

    def _build_sidebar(self):
        # 顶部品牌区（使用 grid 独立网格布局，彻底解决高 DPI 缩放文字重叠截断）
        top_brand = tk.Frame(self.nav_frame, bg='#FFFFFF')
        top_brand.pack(fill="x", padx=16, pady=(18, 10))

        lbl_pylon = tk.Label(top_brand, text="PYLONTECH", font=("Arial", 13, "bold"), bg='#FFFFFF', fg=C_TEXT)
        lbl_pylon.grid(row=0, column=0, sticky='w')

        lbl_sub = tk.Label(top_brand, text="研发采购管理平台", font=F_SMALL, bg='#FFFFFF', fg=C_MUTED)
        lbl_sub.grid(row=1, column=0, sticky='w', pady=(6, 0))

        tk.Frame(self.nav_frame, bg=C_BORDER, height=1).pack(fill="x", padx=14, pady=(6, 12))

        menu_items = [
            ("second_source", "🔍  BOM 二供识别"),
            ("account", "📊  BOM 成本核算"),
            ("weekly_po", "📋  每周研发订单清洗")
        ]

        for key, text in menu_items:
            btn = tk.Button(
                self.nav_frame, text=text, font=F_NAV_BTN, bg='#FFFFFF', fg=C_TEXT2,
                activebackground=C_SUB, activeforeground=C_PRIMARY,
                relief="flat", anchor="w", padx=16, pady=12, cursor="hand2", bd=0,
                command=lambda k=key: self.switch_page(k)
            )
            btn.pack(fill="x", pady=2)
            self.nav_buttons[key] = btn

        bot_nav = tk.Frame(self.nav_frame, bg='#FFFFFF')
        bot_nav.pack(side="bottom", fill="x", padx=16, pady=16)
        tk.Label(bot_nav, text="● 企业版 v3.6", font=F_SMALL, bg='#FFFFFF', fg=C_PRIMARY).pack(anchor="w")
        tk.Label(bot_nav, text="离线运行模式", font=("微软雅黑", 7), bg='#FFFFFF', fg=C_HINT).pack(anchor="w")

    def _init_pages(self):
        f_ss = SecondSourceWorkbenchFrame(self.main_container)
        f_ss.grid(row=0, column=0, sticky="nsew")
        self.frames["second_source"] = f_ss

        f_acc = AccountWorkbenchFrame(self.main_container)
        f_acc.grid(row=0, column=0, sticky="nsew")
        self.frames["account"] = f_acc

        f_po = WeeklyOrderWorkbenchFrame(self.main_container)
        f_po.grid(row=0, column=0, sticky="nsew")
        self.frames["weekly_po"] = f_po

        self.main_container.grid_rowconfigure(0, weight=1)
        self.main_container.grid_columnconfigure(0, weight=1)

    def switch_page(self, target_key):
        for key, btn in self.nav_buttons.items():
            if key == target_key:
                btn.config(bg=C_SUB, fg=C_PRIMARY)
            else:
                btn.config(bg='#FFFFFF', fg=C_TEXT2)
        self.frames[target_key].tkraise()

def main():
    # 必须在创建任何窗口之前设置，否则任务栏会显示 Python 羽毛而不是本程序图标
    set_taskbar_app_id()
    root = tk.Tk()
    MainApp(root)
    root.mainloop()

if __name__ == '__main__':
    main()