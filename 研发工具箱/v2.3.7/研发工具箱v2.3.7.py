# -*- coding: utf-8 -*-
"""
派能科技 · 研发工具箱（单文件整合版） v2.3.7
================================================================
左侧选功能 · 右侧直接干活 —— 一个程序里集成三个工具：

    ① BOM 二供识别      ->  BOM二供识别工具.py
    ② BOM 成本核算      ->  account_v2.9.2.py
    ③ 研发订单清洗      ->  everyweek_RD_PO.py

【v1.9 起：三个工具的源码已内联在本文件里（这是你要的「一个文件」）】
    源码以 zlib+base64 压缩存放在文末的 _EMBED_SRC 里，运行时解压后 exec，
    exe 走到哪都不用再带「工具源码」目录里的 .py，也不会去磁盘上找旧版本。
    「工具源码」目录里的三个 .py 就是内嵌源码的**来源**，除换行风格外与之逐字一致
    （磁盘 CRLF / 内嵌 LF），可互相核对；改了来源必须重新内嵌（见 patch_*.py）。
    ⚠ 代价：改上面的原始 .py 不再自动同步到这里。要「改脚本就跟着变」，
      在「设置 → 优先读取外部脚本」打开即可（默认关闭=用内联版本）。

【v2.3.7 更新（同步成本核算 v2.9.2 + USD 折算）】
    · ★ 内嵌的 BOM 成本核算换成 account_v2.9.2
      = v2.9.1 的全部能力（标准 BOM 分析报表 + 手工 BOM 自动展平，13 项全齐）
      + v1.1.8 的「USD 行 ×1.3 折算」。
    · ★ USD 折算：数据表「币种」列写 USD 的行，含税单价与价税合计都自动 ×1.3 ——
      ERP 里 USD 结算的金额是不含税的，乘完才是含税口径。折算发生在取价之前，
      所以「按最低价核算」比的是折算后的含税单价，USD 行不会因数字偏小而假性胜出；
      也发生在备份原始单价之前，勾选「保留所有含税单价」时折算结果不会被还原冲掉。
      表里没有「币种」列时整段跳过。系数 1.3 写死在代码里（无界面开关）。
    · 只影响系统 BOM（标准 BOM）路径；手工 BOM 路径与 v2.9.1 逐字节一致。

【v2.3.6 更新（同步成本核算 v2.9.1 + 修启动观感）】
    · ★ 内嵌的 BOM 成本核算换成 account_v2.9.1
      = v2.9.0 的底子（手工 BOM 补价 / 缩进式自动展平 / 多 sheet / 价格库多选 / 拖放）
      + v1.1.7 的标准 BOM 分析报表（品类列 + 下拉 / 11 类汇总总览 sheet /
      PCBA 标色 / 容量与单 WH 成本 / 未分类清单）。
    · ★ 成本核算页只放 v2.9.1，不再区分「标准 BOM 版 / 综合版」两个脚本。
    · ★ 修「打开先跳一个不在中心的空白框、再跳到中间」：
      tk.Tk() 一返回，Windows 就已经把这个默认窗口映射到屏幕上了（位置是系统层叠位，
      不是居中）。旧代码随后在 _center() 里调 update_idletasks()，把「界面还没搭」
      的空窗口先推到屏幕上画出来；等界面搭完（几百毫秒）才真正挪到中间。
      现在入口先 withdraw、全程不可见，界面全部搭完由 _reveal() 一次性
      deiconify + 居中定位 —— 用户看到的第一帧就是搭好的完整界面。

【v2.3.1 新增（研发订单清洗页）】
    · ★ 按供应商拆分导出：清洗完成后列出所有出现过的供应商（多选下拉筛选器，
      点击后在卡片内展开、带搜索、全选 / 清空 / 确定），勾选后一键导出每个供应商一张
      sheet 的 Excel。
    · sheet 命名：<供应商缩写>研发订单<短日期>，例：旭翊克研发订单9.18。
      · 缩写自动提取（去地域前缀 / 公司后缀 / 行业通用词）；
      · 同目录 supplier_shortnames.json 可手动指定（全名或子串皆可匹配）。
    · sheet 内按账套顺序（上海 → 仪征 → 仪征委外 → 合肥 → 合肥委外）拼接，
      账套之间空一行；某供应商在某账套无订单 → 该段直接跳过。

【v2.3.7 修正（供应商多选下拉）】
    · 原实现是「无边框独立小窗」（`Toplevel` + `overrideredirect(True)`），
      看着像另一个程序；更麻烦的是面板里滚轮完全失灵 —— 成因见
      `MultiSelectDropdown` 类注释（`<MouseWheel>` 只投递给指针正下方那个控件，
      而每行是复选框，事件最终落到全局处理器后被 `return` 掉）。
    · 改为**在同一张卡片里向下展开**（不再有独立窗口），并给面板内每个控件
      递归挂滚轮 + `return 'break'`：鼠标停在列表上滚的就是列表本身，
      也不会穿透到别处。撑开的高度从下方「运行日志」卡片里借。
    · 展开高度按当前窗口实测剩余空间夹取（90 ~ 260 px），矮窗口下也不撑破页面。
    · 外壳版本号不变（仍 v2.3.7）；本次只动外壳自身，内嵌工具源码一个字节都没改。
【v2.3.7 追加（研发订单导出表：黑色边框 + 表尾「交期」列）】
    · 导出表边框原来是浅灰 #D1D5DB（跟表头底色配套），打印和截图都偏淡 → 改**黑色**细线。
      两条导出路径都改：合并总表的 format_worksheet()（在 po 源码里）、
      按供应商拆分的 export_by_supplier()（在外壳里，不吃 format_worksheet）。
    · 表尾补一列**空白**的「交期」：列由 everyweek_RD_PO.clean_table() 追加，所以
      合并总表与按供应商拆分文件都会自动带上（拆分导出的列直接取清洗结果）。
      留空是因为「要求交货日期 / 需求时间」是内部要求日期，不等于供应商给的实际交期。
    · 改动落在内嵌的 po 源码里（工具源码/everyweek_RD_PO.py 同步改了并重新内嵌）。
    · 同时回退上一版给「供应商多选下拉」加的黑色边框（黑框是指导出表，不是下拉）。

【打包（PyInstaller）—— 在装有 openpyxl / pandas / pillow 的环境里执行】
    python 研发工具箱.py --make-spec     # 收集源码 + 生成 spec
    pyinstaller 研发工具箱.spec          # 出 exe
"""

import json
import os
import re
import subprocess
import sys
import threading
import time
import traceback
import queue

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

try:
    import ctypes
except Exception:                                    # 非 Windows 也能跑外壳
    ctypes = None

WINDOWS = sys.platform.startswith('win')

APP_NAME = '研发工具箱'
APP_VERSION = 'v2.3.7'
APP_TITLE = '派能科技 · %s %s' % (APP_NAME, APP_VERSION)
APP_ID = 'pylontech.rd.toolbox.v237'

# ------------------------------------------------------------------ 路径
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
    RESOURCE_DIR = getattr(sys, '_MEIPASS', BASE_DIR)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    RESOURCE_DIR = BASE_DIR

CONFIG_FILE = os.path.join(BASE_DIR, 'toolbox_config.json')


def _writable_dir():
    """配置写不进去（比如装在 Program Files）就退到用户目录。"""
    try:
        probe = os.path.join(BASE_DIR, '.write_test')
        with open(probe, 'w', encoding='utf-8') as f:
            f.write('1')
        os.remove(probe)
        return BASE_DIR
    except Exception:
        d = os.path.join(os.path.expanduser('~'), '.研发工具箱')
        try:
            os.makedirs(d, exist_ok=True)
        except Exception:
            pass
        return d


CONFIG_DIR = _writable_dir()
CONFIG_PATH = os.path.join(CONFIG_DIR, 'toolbox_config.json')

# ------------------------------------------------------------------ Windows 环境
if WINDOWS and ctypes is not None:
    try:                                              # 高 DPI（必须在建窗口前）
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
    try:                                              # 任务栏独立图标（须在建窗口前）
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
    except Exception:
        pass

# ------------------------------------------------------------------ 设计令牌
LIGHT = {
    'bg': '#F1F4F8', 'sidebar': '#FFFFFF', 'card': '#FFFFFF', 'soft': '#F5F7FA',
    'soft2': '#EEF2F7', 'border': '#E5E9F0', 'line': '#D8DEE8', 'sel': '#DBEAFE',
    'text': '#101828', 'text2': '#364152', 'muted': '#667085', 'hint': '#98A2B3',
    'primary': '#2563EB', 'prim_hi': '#1D4ED8', 'sub': '#F3F6FA',
    'ok': '#16A34A', 'warn': '#D97706', 'err': '#DC2626',
    'nav_hover': '#F2F5F9', 'nav_on': '#EAF1FE', 'banner': '#F7F9FC',
    'scroll': '#CBD5E1', 'scroll_hi': '#A9B7C6', 'trough': '#EEF2F7',
    'chip_ok': '#ECFDF5', 'chip_err': '#FEF2F2',
}
DARK = {
    'bg': '#0E1116', 'sidebar': '#141920', 'card': '#1A1F27', 'soft': '#20262F',
    'soft2': '#252C36', 'border': '#2A323D', 'line': '#333C48', 'sel': '#1E3A5F',
    'text': '#E8ECF2', 'text2': '#C3CBD6', 'muted': '#8F9AAB', 'hint': '#6B7688',
    'primary': '#3B82F6', 'prim_hi': '#5B9BFB', 'sub': '#20262F',
    'ok': '#34D399', 'warn': '#FBBF24', 'err': '#F87171',
    'nav_hover': '#1D232C', 'nav_on': '#1B2A40', 'banner': '#171C24',
    'scroll': '#39424F', 'scroll_hi': '#4B5563', 'trough': '#20262F',
    'chip_ok': '#12291F', 'chip_err': '#2A1719',
}

THEME = 'light'
C_ON_ACCENT = '#FFFFFF'

C_BG = C_SIDEBAR = C_CARD = C_SOFT = C_SOFT2 = C_BORDER = C_LINE = C_SEL = ''
C_TEXT = C_TEXT2 = C_MUTED = C_HINT = C_PRIMARY = C_PRIM_HI = C_SUB = ''
C_OK = C_WARN = C_ERR = C_NAV_HOVER = C_NAV_ON = C_BANNER = ''
C_SCROLL = C_SCROLL_HI = C_TROUGH = C_CHIP_OK = C_CHIP_ERR = ''
PILL_TINT = {}

F_H1 = ('微软雅黑', 14, 'bold')
F_TITLE = ('微软雅黑', 11, 'bold')
F_TEXT = ('微软雅黑', 10)
F_SMALL = ('微软雅黑', 9)
F_TINY = ('微软雅黑', 8)
F_MONO = ('Consolas', 9)

_TINT_LIGHT = {'#2563EB': '#EFF4FF', '#0E9F6E': '#ECFDF5', '#D97706': '#FFF7ED',
               '#64748B': '#F1F5F9', '#DC2626': '#FEF2F2'}
_TINT_DARK = {'#2563EB': '#17233A', '#0E9F6E': '#12291F', '#D97706': '#2A2113',
              '#64748B': '#212832', '#DC2626': '#2A1719'}


def is_dark():
    return THEME == 'dark'


def _tint_of(color):
    table = _TINT_DARK if is_dark() else _TINT_LIGHT
    return table.get(str(color).upper(), table['#2563EB'])


def set_theme(name):
    """切换配色（light / dark）。整表替换全局颜色名，调用方负责重建界面。"""
    global THEME, C_BG, C_SIDEBAR, C_CARD, C_SOFT, C_SOFT2, C_BORDER, C_LINE, C_SEL
    global C_TEXT, C_TEXT2, C_MUTED, C_HINT, C_PRIMARY, C_PRIM_HI, C_SUB
    global C_OK, C_WARN, C_ERR, C_NAV_HOVER, C_NAV_ON, C_BANNER
    global C_SCROLL, C_SCROLL_HI, C_TROUGH, C_CHIP_OK, C_CHIP_ERR, PILL_TINT
    THEME = 'dark' if str(name).lower().startswith('dark') else 'light'
    t = DARK if THEME == 'dark' else LIGHT
    C_BG, C_SIDEBAR, C_CARD = t['bg'], t['sidebar'], t['card']
    C_SOFT, C_SOFT2, C_BORDER, C_LINE, C_SEL = (t['soft'], t['soft2'], t['border'],
                                                t['line'], t['sel'])
    C_TEXT, C_TEXT2, C_MUTED, C_HINT = t['text'], t['text2'], t['muted'], t['hint']
    C_PRIMARY, C_PRIM_HI, C_SUB = t['primary'], t['prim_hi'], t['sub']
    C_OK, C_WARN, C_ERR = t['ok'], t['warn'], t['err']
    C_NAV_HOVER, C_NAV_ON, C_BANNER = t['nav_hover'], t['nav_on'], t['banner']
    C_SCROLL, C_SCROLL_HI, C_TROUGH = t['scroll'], t['scroll_hi'], t['trough']
    C_CHIP_OK, C_CHIP_ERR = t['chip_ok'], t['chip_err']
    PILL_TINT = {
        'idle': (C_SOFT, C_HINT, '未加载'),
        'busy': (_tint_of('#D97706'), C_WARN, '准备中'),
        'ok': (C_CHIP_OK, C_OK, '运行中'),
        'err': (C_CHIP_ERR, C_ERR, '未就绪'),
    }
    _alias_fn = globals().get('_alias_table')
    _alias_d = globals().get('COLOR_ALIAS')
    if callable(_alias_fn) and isinstance(_alias_d, dict):
        _alias_d.clear()
        _alias_d.update(_alias_fn())
    for _name in ('_ICON_CACHE', '_IMG_CACHE'):
        _c = globals().get(_name)
        if isinstance(_c, dict):
            _c.clear()


def pill_style(kind):
    return PILL_TINT.get(kind, PILL_TINT['idle'])[:2]


set_theme('light')

# ------------------------------------------------------------------ 工具登记表
TOOLS = [
    {
        'key': 'bom',
        'name': 'BOM 二供识别',
        'icon': 'hierarchy',
        'accent': '#2563EB',
        'file': 'BOM二供识别工具.py',
        'dirs': [r'C:\Users\LENOVO\WorkBuddy\2026-09-10-16-39-04'],
        'kind': 'embed',
        'entry': 'App',
        'desc': 'BOM + 最新采购订单 → 输出硬件 / 非硬件 / 总览三张 sheet',
        'short': '比对采购订单，判定二供',
        'bullets': [
            '硬件 = PCBA 子树，供应商按最近下单倒序回溯；判定为「否」的行整行标黄',
            '非硬件保留「是否有二供 / 备注 / 供应商1 / 供应商2」四列',
            '内嵌模式已关闭原生拖放，请点「浏览文件」；需要拖放请切到「独立窗口」',
        ],
        'assets': ['second_source_config.json', 'part_prefixes.json',
                   'remark_rules.json', 'remark_library.json'],
        'disable_methods': ['_enable_dnd'],
        'bar_markers': ['BOM 二供识别工具'],
    },
    {
        'key': 'cost',
        'name': 'BOM 成本核算',
        'icon': 'calculator',
        'accent': '#0E9F6E',
        'file': 'account_v2.9.2.py',
        'dirs': [r'D:\calculator_python\pythonProject1'],
        'kind': 'embed',
        'entry': 'ModernCostCleanerApp',
        'desc': '系统 BOM / 手工 BOM 逐层穿透，按价格库折算汇率算单套成本',
        'short': '穿透多层 BOM，算单套成本',
        'bullets': [
            '支持多份价格参考库，按从上到下优先级穿透匹配，USD 自动折算',
            '系统 BOM 与手工 BOM 走不同清洗口径，可勾选需要核算的 sheet',
            '内嵌模式已关闭原生拖放，请点「浏览」；需要拖放请切到「独立窗口」',
        ],
        'assets': ['calculator_hd.png', 'calculator_9292643.png',
                   '派能科技LOGO英文彩横.png', 'pylontech_logo.png', 'cleaner_config.json'],
        'disable_methods': ['setup_drag_and_drop'],
        'bar_markers': ['BOM 智能成本核算工作台'],
    },
    {
        'key': 'po',
        'name': '研发订单清洗',
        'icon': 'funnel',
        'accent': '#D97706',
        'file': 'everyweek_RD_PO.py',
        'dirs': [r'D:\calculator_python\pythonProject1'],
        'kind': 'custom',
        'entry': None,
        'desc': '一周内各法人的研发采购订单清洗合并成一份报表',
        'short': '按周清洗合并研发订单',
        'bullets': [
            '按 sheet 名 / 文件名自动识别表类型，只留最近 7 天、只留研发部门',
            '剔除认证费、测试费与指定采购员，统一日期格式并调整列顺序',
            '输出上海 / 仪征 / 仪征委外 / 合肥 / 合肥委外五张 sheet',
        ],
        'assets': [],
        'disable_methods': [],
        'bar_markers': [],
        'default_out': r'D:\工作\每周研发订单处理\处理后数据',
    },
]
TOOLS_BY_KEY = {t['key']: t for t in TOOLS}

# ------------------------------------------------------------------ 配置
DEFAULT_CFG = {
    'theme': 'light',
    'tool_dirs': [],
    'launch_mode': 'embed',
    'prefer_external_source': False,
    'dnd_in_embed': False,
    'unity_theme': True,
    'unity_buttons': True,
    'fresh_tool_lists': True,
    'hide_tool_bars': True,
    'preload_embeds': True,
    'po_out_dir': r'D:\工作\每周研发订单处理\处理后数据',
    'po_files': [],
    'window_geometry': '',
}


_PREFER_EXTERNAL = False


def load_config():
    cfg = dict(DEFAULT_CFG)
    for path in (CONFIG_PATH, CONFIG_FILE):
        try:
            if os.path.exists(path):
                with open(path, 'r', encoding='utf-8') as f:
                    saved = json.load(f)
                if isinstance(saved, dict):
                    cfg.update({k: v for k, v in saved.items() if k in DEFAULT_CFG})
                break
        except Exception:
            pass
    global _PREFER_EXTERNAL
    _PREFER_EXTERNAL = bool(cfg.get('prefer_external_source', False))
    return cfg


def save_config(cfg):
    for path in (CONFIG_PATH, CONFIG_FILE):
        try:
            with open(path, 'w', encoding='utf-8') as f:
                json.dump(cfg, f, ensure_ascii=False, indent=2)
            return True
        except Exception:
            continue
    return False


# ================================================================== v1.9 内联源码
# ╔══════════════════════════════════════════════════════════════════════════╗
# ║ ★★★ 复制时把下面这整段用你 v2.3 里真正的 _EMBED_SRC = {...} 替换掉 ★★★    ║
# ║     （就是那一大坨几千行的 base64 字典，原样粘贴，不要改动其中任何字符）    ║
# ╚══════════════════════════════════════════════════════════════════════════╝
_EMBED_SRC = {
    'bom': ('BOM二供识别工具.py',
      'eNrEvWt3E0fWKPzdv6KfyZslaSKEbr7xjue8xsiEMwYc2xmeHOOjJUttpCBLHrWM4clhLUMw'
      'tsG3TLhfEky4DQHbJASML7DW      +SkTd0v+lL/w7l2X7uqLWm0D5/A8E7eqdu3atWvXrl'
      '27dlV9Iu358x4pXczkCif2SaPloT0tmNLwpz/9af/Rw9LW2szW29vV      5Yvq1M/q64fq'
      'xOs/NqbU2avatcmt9VeV6SnpVDQU+WNjuqHtPf81bK2vaxfmJaz1M0m7M65dW9menKy+fF5d'
      'ug81VhefSNKe      v0pS9e336uTa7+MzlcVnQIO0V9q++4P+rY2vVx9P/T4+u7U6vbX6VF'
      'KyslyWKrcuiC2prH+v/XDn9/HzDQ00ofr4gjp1s2EP      +9cQCUkMY5vU3bG/XVLnL6kT'
      'r9SJJ9vfPtlavVxZe1yZ/pd27SZwg+Y/X9DufYd8kPDf/35NikFu9eXLyvQkUKVNLUD2XkzH'
      '      5J9WtbvvIAFapE5dhwZJQJ26dkW9ejECzdB/RHWEUP/W5k1KVuXKb1gjqR++t2+s78'
      'WkpTd7D3X8e/wRxavjgAoqV29W/rX2      x8aMOv9UnXoA3NNuLKsLj7Q709rtd1vrPwEu'
      'YFpDNCRws43VSZtdXZxB/qu3byPBE08A5R8bt7Q7z7YX31RuL+n4KKP36mil      /yWpDy'
      'a1X5/Ah9DG/yW2MRYSqJ2/po5vIOoZ6MHLKGzXH2p3flTH/6muzau3f9DWlnWmCAjbUGiq77'
      '7bWh3Xni3SktjvHMJe      JootJFi3Vp9Xnj2DkurSq63VWXVhRiz5x8Zt7ZdFaBrICGfk'
      '7a31Oe3OU1oNpCNHr9/jAruibl5FdsZDrO3QTzpfobA6/5P6      9sLW+sPfxy+JgknlMH'
      'Q6r5z+ffzy1uqaOnlRFCpk7+oDkGudNuwSqFt9/cv205nq8jmsVYcmRFP8QIDB4aVX2tUV6S'
      '9SlAvK      XeCY9uNDYDotTP79+7t7Bq9g+EGu+t0msKq6/BAaDVkCh6bUR+c5LRvj2pNF'
      'aCjQohPPMC5KIBHq/Gsymmkf0wR1erayMY54      vj9XebEOolO5dw5KQ59uX32nzrzZnp'
      'hltUTaO/68N9Ld/mdW3/b4tPrDZUSwueRQ5X1JnQOh+qXy40Nk8tr36sQdde0q6cJZ      '
      '6DPEQnu1oTEkVV//Wn03CTVpV19ubX6vjxuQCtpFpu4gpEM3SnEJWq0+eAmqC/pQu7ehLvyM'
      'KurKb9qLe0DUZxJICkrQ8+va      8iyFBRGDQQyjh+g1CkoVhaUCQLQHcEALYRiqUxerry'
      'aARqlZ2tqclWr+A5yACti5V529RL+2F1+pL84DYxuaQDAnnqkTL2As      b61PbL27S4cz'
      'DHKoUFJfXAUaQctBgwkR0Ckb16CgRCmGHgKWsxx1YbbyeIW1W0LJ2Jxladq9SZDgypUn25Pz'
      '0MIftatTdDA3      NIeYIkdebcyjbIFWWdpE3b88j4nPrwP/96rLb7Y3F/ZW377RFi/uVR'
      'd/VicmqD7SfnkHiBHJxEMya6hzPxIpncIR/PA6Zk4+      VV+/AD5DOjBcu/eaVCV24Ip6'
      '/wfsCKrVSCmKBwe00DzkP6hRgIThPvEtEMixzVDCUdtcflZZv6ku3WpoCWHTq9O/QLuAvfpk'
      '      BVjohKRdugRqGEDpVAQjHQfOwiMAgDpA9qAjAMP2+gWQU5Rxrjx0DNDIyt1xqKKhQZ'
      'v+Xp2ZkBL/mTBmMNDLdI4GOBjf1d+u      wfy6tXkVVdvtJVBPUmjkjERByLSwXLn9UpvT'
      'VcDImVxBKafyebkk7emU9owhi+3WACBpqF5+qGNVn99Q7zyRRlKlcnKkJA/l      TstK6G'
      'ulWIA5rSQPp0onk6XRvC0tnxsspUpnWGqDIqeLhUxSKY6W0nISvodyJ0geDkTg6CYyDEiGkQ'
      '/CWH10sXL7mnpxAsb/      9vqN6tID0in3tLnprTc/Vr/drL7+Dud6MGkacsMjxVJZQlz8'
      'u6jwr3+MyqMy/1HSv5QzOkQ5W5JTaCrpCblhHa5cSqXlwVT6      JE8YS5UKAKs0DJWKw2'
      'BjAcNZDvlOKVISP2h2JlWWERsHwd9BPTVIasrI+XKqQa/vZK5Qhu4BPOWTFAlPYhBDubycya'
      'XyxRNB      aVhWlNQJebB4Oigp6VIRejZTlk+XATOU1pkxIhdGzpzOU3T8F8d3rFg6OVgs'
      'njTnhpTyGehSDtSez50oDMsFwLy/WMrIpaDU      WcRf3aky0FbozOXzQak3l5EtaEbLub'
      'yO5YRcBubkR4cLybyM5RoaODtD0CxI4D/9PqivWJJ9QSkN3DpRLJ1p+1KRS8doPrS8      '
      'mAGRa/PxinyBhoZPpD3v+U+qvluAQVqZW1bvfwv4Rs6Us8XCWEg+LePscR3ED7TnK3V+BRQO'
      'KH8UI+BUpjhaBrlnP+RSCQby      mnSkWJBRtskQlUZK0IvS9rebIOIovo8fqfPfQRXt5X'
      'IpNzhalhOlUrEkqcsb1cmXlafXwZoA02X7+lN15QXM+SDr1Xc3tydn      1IkpOteB9odZ'
      'TPvtHA6D3JBISk4hle8jg15IbyP94i8qoYx8qjCKXeYbAxbLBbpWaPORtQLw0sCHrXHCh+ne'
      '8UFD1YvroBfR      tj5ziGsh4KK6MIdzLXBY0qbHQc9QnYO64PVDUAr0J/CxsvldZf3OXu'
      '3yNe3K28rz6epvF7S1BTAspeThxKHu9t5epBpEDCSy      5AcqgRiQxf+SC0BRZyqvyAHa'
      'gP3tvYnkgUM9SL4SGkmVs6FMrlRIDct+/js1qOBfxIJ9nx4tpwbzciBAyvckeo9+2dPBcZhr'
      '      5LRAnbyeQIMMle+47mQSR3oy6VwrR9TQ0N7dnew71NeVgFSf8/LO19Bx9EjnoYPJzk'
      'MEjFf1dTFX8HNMQHxNFU178FiukCmO      KdL2zzekA92HJO3Cj2B/NZRLZ2jjuB4snxmR'
      'FZJCP0NjUDAPKiWbhiEd6pXL3aViGlTXgZFcO4x4uQDf/ijw6XRaHilLCfIn      VyxQtD'
      'p+O8ZRUAmxqIix+xDB6KdMc0ZIpsKUomCb3neFK7EpagINVcAHsozLh7uTMMxBmPU5FGQWvs'
      'HsINOURKc3fQ1CE+nE      hgbHz5epIiKrWUC6cW5r9RZdnFKTjVrWYPfCeCJ9vvoczK7K'
      '3AoaGibbe7ph/5eHuvoOHUl2t/f0Jbt7Ep2H/jPRC1LQT5jh      A8u7/QCIK37sP8w+On'
      'rYx4EE/zjIPg7ylIN97ONwhy+o4zrMsw/3so9ujrS3g39wmN5u9tHXo6PoBnpIKnwk+McR9t'
      'HVwT4O      c5hunvJFH/voSQi4ejp56lfso/cY++g7zOGisH4PYyp+tPOPozw7lviifT+m'
      '4kcH/+hlH5Ra/OBZHQf4x2H+0SfgSvDURB//      OMY+OjnSzzmubp7Vd1BH0fvV/i9Jau'
      '9XiQT76GxnH190so9entWrpxzkH938o5cjjbd3dBIWxPe3dxNc8Y72ji6e3dh9mDYY      '
      'PjCbpfb2sdTePkoAfBw+wD66eUp3H/swON54rKebdAh8HMPUATJFkGV15dIrbfwcrDaJM2XK'
      'bmHiDMrGjyHdPYnD7T1/S/Z8      2UWE+xtaTzalJKlW8+2TfLz2VL6cLBbyZzBN93XAal'
      't0nIDN/A3AneVlEB4KyVgGrH+mXqdWmH9BWDR/o0TOAmUwZRl+lFvn      wXiwOlE46kIx'
      'OVJEvKJrDMY2DGrtzlPtp/HKy/tQE6zQ6dBGNwZxUVCfhIGmnCynSjAfiW3NjiWhGTtpKZQA'
      'iqyFaBNE2s9y      i4v1G/Vz0NWaqwsEOBMNR5v2hFulyvQUWbPDKv4hlDScI5/AyvKJ9u'
      'tVutZSN7/HpZvg+iA+gRreD+36K216FpeVzE0zs724      RhxCa4DX2QdCXB/A2O3zP4nd'
      'SX0jdCn/hBD4HJZX2uIUui24S4TS+96eEF7L8kMKRCtimO+j6QjSYBCk3v5he3zc4gZxcoDw'
      '      EdL7ZXd316FEDxsqwiipXp5XX/+g/fYvdfYW9UJWHn+nXRoHbm/fXECfwvwqCoPeYi'
      '4qrODNpercC+3acmX6DeSri995LK4u      TatvN9Wf3qgPnqKrZOVK3SLajYvqixeV9ZfV'
      '5TWvpBJBNTN+yjJJEseKIF4gQlR4tHvzvMNvAzPV59crzx5trf4CPVx5sKbd      mKssLq'
      'FrYvFnnc8d7X2Jg0d7vrLzmUy14QgZ6oJ/S5g9ITvqnh1zz467Zze6Zze5ZINt4Jbp2izIdm'
      'sWWBtuma6oIdsdtSvH      INuNY2D9uGW6EgbZUffsmHu2O2GuXQnZTe7Zze7ZLW7ZB10z'
      '3Zly0J0pB12ZcjDhmula80H37gBj1i3THXWfK2owj90yXVEf      Trhm1inrTlava6Y76t'
      '46qF27EbLj7tlust192DXTle5udz0E2TH37Lh7tjvdrmOyt8M107VZvQnXzDplXVnS666mYC'
      'Xhlule      c7d7zd11anbtDMhudM9ucs92U5B9Pa6ZLq0mi1u3zDplXThGsmPu2XH37Ea3'
      '7IRrpjvdCXe6E+50J9zpTrjTfcQ1053uI+50      H3Gn+4gr3V0drpmuhB1ud82sU9a1UY'
      'fdheiwuxAddhciyG5yz252z25xye7ucM10ZQpkR92zY+7Zbkz5os8105WwL/pcCYPs      '
      'mHu2O2GuvQXZTe7Zbr3Vk3DNdG11j7vC6HFXGD3uCqPHXWH0JFxb3dPpmunerE73ZnW6N6vT'
      'vVmd7s3qdG/WV66Z7s36yrVZ      vcdcM11RQ7Y7aleOQbYbx/oOu2a6EtbnYklSd7Lggy'
      'MJFJ2Y1G5LMMNQv3ONSkhmbRKpq9ot071sr2tmnbK1WUOzYy7Z1D7S      7jyloU9/bMxU'
      'N59trT3GQJk749VH52i6qQQlZ4dlojsu07HzErugrGMXlB3YeYldUHZgF5Qd3nmJXVB2eBeU'
      '9bkJYZ+rhHf0      uUp44rBrpivqxOE6qF0HT8JlhUqzG92zm9yzm92zW9yzW12zI2H3bH'
      'euRdy5FnHnWsSVa32ume7dSeY+XRbV+eWt1VmrjC7M      qY/OowObpIO8ai/Ow3+3J2bV'
      'hSkeAXrehJVW+hHwRj8S3tjHwNvpNkt1us9Sne6zVKf7LNXZ6zrQOntdBxpkN7lnN7tnuw20'
      '      z3c8TX2+i2nq811MU93HXMjuPubaXd3HXLur+5hrd3Ufc+0uyG50z25yz252z25xz2'
      '51zXbVi5DtzrWIO9ci7lyLuHMt4sa1      voM7lY++gzuXw76DO5VDEj1Ri2zMdJFDkh11'
      'z465Z8ddshMJ10xXwhIJV8ISCVfCOttdM11r7mx3rfmLTtdMV9RfdNZB7dqo      Lzpdud'
      '2bcM10JazXndu97tzuTdQhzEUdkewm9+xm9+wW9+xW12wXdUSy3bkWcedaxJVrna6Z7v110D'
      'WzTln3vu52zXRH3e2O      utc1szZqGrvlllm7LA312p21pr75VZ1fqW2zEdw7VPK0TPSj'
      'UhT7eNi723fa2u72nXOoe6f+DFomtosy8V2UaXSM5aF5TR+T      91QVfjTsLR8Ve+vHxE'
      '71uPd+JKGeH4kexL3rFa037I07by3t3R2WqTl5kuzIh1+2U7yxj8c8ahp+LNwfs9u5YfrRsH'
      '9UrlNF      +9GwN35U7E0fFXvzR8Xe8lGxt3487IcP7FRhHd7pNgAtE91FmdguysR3UaZx'
      'F2WadlGmeRdlWnZRpnXnZXY+te/USMUSO5ec      nRuppExsF2V2LDndfTsvsQsO9O2CA3'
      '274EDfbjiw87HT3bfzsdN3eOclXFarJDu6C5SxXZSJu5PRuAuUO+RfX3vfjkceOWu1      '
      '4xK7qWWnHUHKxHZRJr7TMscO77zEzjlwbKeiuL+75/NuMeZjf29foosl0HMr5IiKNjON54TW'
      'HtGrbfBY+bu7gEc8P7S1cUOd      mGrQj5/wo57JA4neDqlNUoqlspzx1zqmEpROymfa8n'
      'IhKJXkU3JJkdv6SqNyoKHhQKKz/cuuvmTfsaPWQ0R45li/psYnnOEz      DiRNVa68oKeU'
      '2NGabyfUi79p91bVpR+qi0+0S5vqPJ6Edbo1wu2kX9eh/T3tPV8Zp2sGzyTTxQwe0PtGP+bL'
      'z6aEwyz+hl6K      0n5g/+HeSEukpb33WPv/2NPDzzmKRzuwBF3NTc6qD2b51VAz2tyT6u'
      'zC1iZeVMJA9wBsY8SK46BQLS3EUvdESbIZ/DCtMkok      m/3eQxJozcDlrbW5aDgaC4Vb'
      'Q5G4dv1h9fFP2zcf0OztW1cqj9bxjoy5H9W589rtl9q1lermMl4WQs48GaaipcYY0UB4hc7z'
      '      G4e7j0jSwQPRxi+a4one/36wx1qkN0xop+r45xvq3GU8t7W2oN1990V87xeN2tWJ7V'
      't3KnOTkImn6a4vbd+/gYf3H50DdgEN      5Pap9WvqJXLU+dYFKF59vYxm8PpDylNLlRiy'
      'D1XGG+1dcYtlI5sizaZyNJQaKSX8VB/cwvNf0zNWoCNiP9v1ugUuGvEGF496      hIt5g2'
      'tq9AjXVB+O9J9XuGaPcK3e4KJhD3AI6BEu4gEuhiIe9QgX8wYXb/UG1xT3CNfoDa652SNciw'
      'c44F8s7BEu4g2uMe4R      rtEjXLNHOA/tjRMBrAOHUeJe5IXDtXqDi4c9wBEt5xGu0SNc'
      'k0e4Zo9wLR7hWr3BRTzyJRLxCBerDxf1KAdknDd5g2v0gs+L      XmNwXtpB4Fq8wUUjHu'
      'E81BtHfR/1CBf3CNfiDa4ufXiYAvuNOlpW/wUGMxh82zf/tbV61wLaQ6yfKG2KujBXWX+uTj'
      'xRX4zT      Kw7U5Q114qGlDIab6+LzudQYCg8PW0D6mLFJRigeDAcL9sU5dWLWAU6XCHe4'
      'qM7x+nBRj/ioRHiA81pvs0e4Fo9wrd7gYh7b      G/PYjljcI1yjNzhq4XmA88iXuEe+NH'
      'rkS6NHfE0e29HsFc4j/5q9yJU+Q3iAc5UDdgYjCgatq+Zihxxw+Lq2l5120C1LFziM      '
      'fw7XswAYXJTX6wZ3jOqh5nr1HvPWDg4X9wjX6BGuyRucu14T4Dy2I+qxHVGP7Yh6bUe9/ug0'
      'rbBr9y+Hi3vDV5d/HC7iES7q      ES7mEc5rOxo9wjV5hPPYH+7zlgDX6g0u5qE/Yl7GEY'
      'dr9QbnpT9iHvlCLNDG+nLa6EUPYUj8TuDq9Uc31X+RpvpwMV2uXNqB      MeBR7hGpiY+G'
      'D9e11wS4eH24WH09acA1e4RrqQOXSHhYCQtwsfpwxH6J14HDmI1o3XmGBg7r9poLPowg1u2c'
      '+nBNYY9wEY9w      UY9w9fiHAcd1V5AsvNcTHPNOx+rwGQNYdS+2G75eYd1TCy7e3t4e/t'
      'uBuvTF2zsSn+//717gOsPtHuBoxGtdDwYLTw3zJV4t      vrCgUd1D6gYU5czbTczHxVnT'
      'dpEYIRrlSsvYfrEBoc+LrizUtxPqpR/c4Jqa6rSYwkXcZxoW7omKN+4BLlpvZhXgWuu3A+Hc'
      '      NYwA1+gNrtkDfU26U6AOUKTxw0tCs77MdKm8GRkTrgcEFLZEvQA11QeKxDwwDuGavS'
      'BrbvUA1Br9CNyNgn5u+vB4UUk31uM1      AtVlDwK1xD4OhS3x+oOuFVcr9boHgaLR+gJB'
      '4GIe4KJ816k+XDT+wZlD1uAe6KRwTa5MpMHP+ly8+9BAN9SNHw01Xak6s4BG      XqOVS6'
      'Ncnv+EV2IvTWtz/9RvWN0eP6fde03uaCV3087Pbj+a2r5/obq02LI30ohxE6R2dWlGm1pwQA'
      '8Dn1pjHw991On4ggWo      OfpRaaCONXchInBxT3DRiOsC1IBrbaltY3CgmPv+rwHn7l1g'
      'QffQiEjME1y0Oe4NrjXsES5Sn3kELuoJLh72Vm+8scUTXGPY      G18aI3FP9DVR6/WjyC'
      'xB3/rR0LfWjTpgcHV3VQW4xrpwkYi+myaGeOl3e1eXX1dfPncuFgvvrtgua4vuuFg0XG/nlp'
      '01CXND      ls4OtZUDBW3yBqrvQ1NQug1XA67FGxz1enqAi9SHi4frebsMOC/1xnVvYR18'
      'dferBThXQ9V1Lo+0GiFybvqFwkU9wsU8wjXX      hSPC6YE+Clefvmg87L5mo4eTwjxIoR'
      '5Qqwcg6qyqB9TkNuEyoHiTB0x0D5Be9k9Hfg04L1xobPYA1BTfpfzx8o0eKmn2BMTJ      '
      '1QlwhmuNeEDW6qHfIpHm92p7JNLynuVb36881Vm7Lx+LfPglBkPt5t3QgZojnqQ90lxPJ3G4'
      'pvfgh75T8MH5YWzCujeVRFdF      dt8EUr6eljF21OsARSNegOphiulTQD2g2O4bbuy21K'
      'nkfQZ8TJ8ydlleDwFwIbI5XM8i2LUUNr+XV9sVdYtuD7g0rSVaz6fh      Xkl9t5BLeTwA'
      'iVNwS51RiHB6EGutCZ0CRaL1VoAcrp7FiKcm61o2eKxQd727tIDtM7iHEwtwrfXholEP5h6D'
      'i0Tqw5GR5DoS      2P6G8x0U4mE+NNCa6wEZDusaHcqBmr0AtXgAagl7AfJSXSvVOEuL6t'
      'Q/1du3tTtT6tpVFH2yyKYSYD1XbEYRbW2t1yUELlbX      88HhIh7hoh7hYh7h4h7hGj3C'
      'NdUTfQbnoZ9i4RYvQK0egCJhL0ARL0BRL0Axb1yIxL0gY4ttdBRtrT53Bop6lIuoR7mIepAL'
      '      opnqaROyP9BSnx3EMRSuj4xJbB2g6G5tEiyPCOrpv6i+o1ynWcbE546sJeoFKOYFqM'
      'UDUGvYC5AHocLJuK5jkcFFWjzCtXqDc      z9GJcBFPcJ5aAdanE31mIdALY11xnYc5bSe'
      'hoMZO0blZ9fTFUHR8r4oGr3MPHEvvnkOF/cI1+gRrskjXLNHuBaPcK3e4CJh      b3At0f'
      'oi0cgUQR2guBegRi9ATfWBmmLeGtgUq2fq4P0CdY8gsIsG9JCnWsRxoIgXoKjHGmMe4Ty0oM'
      'nYGK9NXFO0XqSsAOci      GvQ6A92TVxOZAdfsCa5ejAuDi9Q55iPARTzBRer0GIWrv6Vl'
      'wLXUY55+qq8OkJsxaQBFPQA1Rjy1sd7mrgHn7iDkcPGYEKtA      6dOuP6+8u6ROXJbEmW'
      'Rr9ZJ2/RmdSVzaEY81129sPOahA5rDnG10Bw93Tx2tY6NAbKcF4jst0LjTAk07LdC80wItOy'
      'zgHrNv      wMW8CVpzY2SHBLTUU124wHc/+SDAtXiDi0W9wEWjjY0e4Zo8wjV7hGvxCNfq'
      'Da4p7BEu4hHOG/9ijV7hYh7hPExhUX1V7wEu      6gmu2W3NbgA1egFqqg/U0uSN/BZP3R'
      'CNRJrjHuE8iHtMnMJqDvKzQf1ampPymbFiCZ+g79dxfeMzUtmayheUfPQWHPM662zQ      '
      'uRTenXJp2VyKptGVvlB2gN0mtL1+o7r0wPLO/B8bU9uPrmnPFrXp77HW66+2719QF3/+Y+O2'
      'dm0Sb5ABdjy/AfPh1sat6uRT      9dIT9d1m5epD8Vae7qPJrkO9fVIba2PJd2DfcfX1w6'
      '3NO8dZfYRTUOXx7tFSOptS5KOljFzCp+DDLdEmnE9/e03eiGcc3DmK      9afq23Pq4yvq'
      'g2vvhUhdmKqef/gBUHwAWmijOIoBneH7jx5OHjrS/WVf8sChHmC7iBi6qnLvCo2tOn64tbu9'
      '42/H+3oaj+Pl      QI8va1dXtNkln47p6Jd9O0JD7nlqe89/0vb4rcqVJ+rq6vbkfEPH0a'
      '7k5+34VLpPu/OM1qjdWFYXHunW2l4aSaNdu+kj4MIF      VOTKKZraGcEUPc4swlKjptQo'
      'aUHl2TPArC690tO1O0/x1qqpn9WpFRgFlas3K/9aw8firz+uTE+B8KsXb/4+TiKpYEQszKjj'
      '      G7+Pz+IoOHI02ZvoOHrkQLIv8Z84CHw+TINBwX9DIT7sVtTNq4SC6tvv1ck1ScnKcl'
      'nCt+snXtD7qdSp6zgoF9fUtXl19lf4      SS79mm74WyLRnYQWIaf6fdXFGXX+NSoA9cVV'
      'GLmVtcdAPP7GC6O+P1fZuFa5d47kP19Apr5Yh4WAka8uzFYer+Dv6uML2r0N      Ajl7dW'
      'tz1sjR7k2qkxehp6Cb8Hflyo/aVeDIQ+3Oj76BhobPE+0HEj3JvyW+Ona05wClC/sIQfXq4Y'
      'sTCujXyRdIIUMpVK5X      S8kQdK/wz0c1F4LpXUfKzJ1nX3jN2LU3pOYnc/hne/K77ft3'
      'GWIUfiRAb0PH0QOJpNEQvRGMZviq3vyRYCM3Twnt4r8NSCe2      C79vVF8+5r+d2sZx0k'
      'u7jDo4+6DT6Nf27VegmdkPJ05zDM61jKRK5UIR4cjX6PCgXMJfwyMF/JMry8PkZ6osl3KpPH'
      'DpE0nd      WKtMvwFlVF0Gob+lfrcJsx2IJ714DqfAc+9gwtQuXYJBQvlMyYFBAim01/SU'
      '6vKyOvUAFk+0dSDjtB96+3qOHjno3g9WPtfr      FzNP3fjuzmf3/uS/WT0DtD2J/+zo+h'
      'L+Gg1iEYFW6V26r029NsuxIayGyLPwTYa969DfBNQGJUjD/Q1RDkTZqLx+wjiZy+B/      '
      'yb158JdKBCodgBto0C/7s44NnXBjwOKQm5xmSU9emJpXWRo3oIwW60VqdAnpFsoMQTGs3zNV'
      '4jToMcj15eM6iJXRkZF8jkr9      KbmQKVL5T52EpIGGA+19dpWwtXoZe4TqDeyKJ+fVa0'
      'vCb9JJxm+q8E35pt/q1CsB3lksqQhYcVprUqduq+trwu/1tcrPl4Xf      m1fViYfG763V'
      'W+qlRfeaDegMaAH8W0S7hP8YKZKvAZzI9KmZTp84r0+tVG5dwIlrYbahvasvSaTVMgZwjFpG'
      'rpFhTxI0AUly      ACFCuz/Z91W3UJlp8qMAMDdbsuH/wQImHNa/YAaqbC7RsdCV+HuiSy'
      'hkmXDpb/XFeUiiv8kXcKfzUFdX8lh7zxEo150qgz4t      dObyeb9SBsWbTBfzxVKbr7Oz'
      'M9ZxAAqCINrShgA8WT4zIrf5lGIeRmyAIkXxdEN64EBif2ezGameVgvp0b+7oUxEE50H2s0o'
      '      9TQHlEhisvPoETSBOouFsn+wmM+we0X7DvV1JZwzg5KS+y+5LRINNHQkjvQl0DBtz+'
      'dOFIZlAMsWS7n/AvhUvs2XhgQyhk/J      pXIuLSQFGpJ9nx9CrvfmMjI040weCCtnczjB'
      'MdL3d+L/Aeh+sF1ILfuJjPvz8lC5jZQPSqXciaz+o1wc4Z+DxXK5OEx/BYhB      eXVm++'
      '797YnZ6vQvYL6ps4uV6Ul1gxhuHcn9B4NSR7KjvecA/tUr9H3S2dLZ3tmBQvNJJ/lHPoGrLZ'
      '1hMF+TIK9YAv5E8W/X      oSMJWi7S2djZSssZKDr2H2hMoNlLLE8sgH9JycNf9iVI5UAw'
      'sUk/CXdGmqPtpFwkEW2N7SefTfHmeAv9bI23x/a3ILbunkNg      b3+FxfETcFAM0ZZ4Rz'
      'OBDceaWtuh5s4k6dmg1MlI6Ez2Hm7v6gJ4v099u1TdXN6+PbG9/h2UioShJHa7LxC057Y6Jb'
      'YE0BRZ      AN1yUZ1ZA5ukuvItMLyhvQO42vUl1ItfB3sSiSP0s/3w/kQP/eztArVO6U60'
      'NyYo8yLh/a0tEcrHxtZE2MSEhobu9p4+dpcu      2PjIN0Uu67foCrmJ3gAFJqquu70P5B'
      'bFrySH0sXhkVxe9pd8/7M/sqdxoL99z/8Y+CZ+FiTvg6yl1B/XKovjsGpTJ143ZOQh      '
      'qVAsDafyMIaSZfl02Y//CUh7/iop5dI+ou3/9Kc/VRefqA9eqpv/3FodV2euoUW3Mk9WOOfU'
      'iSfVx//ULj8D3VfdfKbOXoKf      mD63DisiMNa3VuekUHKP9Pv4ecBEMOaw1rKEVe3TJ5'
      'SSXB4tFXA1hL8UZF65RMkJ5YtjMNICoZI8kk+lZb8Pxgyy3u8zpU1j      WgA4JeADliqj'
      'g8DO/uPK8VDy+J6BzxAK/qcgRzkHkiNUdcHwP5XK2xjADE+RAQ8eMwYIDYUlavXxORA3vGP3'
      '2SMc2VMP1CVc      vQJ1Zg5ANVJOkY4UC3ItJgBUTskVQK0W0oQuUJz5Ygr6J1XIIIJQTk'
      'nmQIWdQO4YWBB1mwQZpC0mfmJCCD5yI8BOMGvMbD0+      ikFyhD+1mbgnuff48VDw//1j'
      '4zYY8sABO0eBrHSxNFIswbSf5AsDnbtBKV8sKnJbZyqvyITVg8Vifp8XxpAidRskCpniggNA'
      '      UoUzfiVEJi5lLFfO+kcC0lCxJI0A+yTLeA7YUOEEJPIJ2+EnjSM9ZBviIeBFOutXAp'
      'xRIHWKjLNjMi/jPOovjpRzxUISZQ+b      ZxPErfU5MC21y9Pb49NgfaCEbd5XH52X/tTf'
      'OSBRMaXGzp9A4qqPf9J+WADTCpbm9vEn1FVnFBqQOq85IhPzfP0+Kpu+AR8y      0M58pT'
      '+yTwnlChn5tB+AAgOOfYeDkdRtiCY0AqUMxndIAWO87DcJKCnQHx7gWJAyikSGzsbmUH4bnE'
      '6Wi0lKBv1tsBvGDSW7      XDpjo784IhdGzpzOh0bLubwC2jo/OlygiJJDpeIw8ihXOMGQ'
      'Uhrl02l5pCwlyB/gow1p2CQNaCsnQaxH2WChK+7kEOrpchuM      TF0Y1IkNdemNhAXKuW'
      'FZ2ks+4Q9WlZdwcQZW9fxrSNGuTWp3nlE7HX6egX/Dw5mMpF1dUZ9fr6mZJBgKRJugm8pGN0'
      'LUUlSc      KPuggWy3QvYCHBXChM7IqVKQ6L5hsOuy9DOTOgMjqgZSP3QoV5wCcmArSBhJ'
      'NtQkQ0GOmkXCEekvbQQO/kTJyZdYhIh3Xi74      cVygioX8QCCAHGrZZ1od8cGjA+m5ch'
      '7qIHEZQgXkriozBmv7Iy2trWAIgYUWCwekzyRMzMj5csoPDFDasBKhDkV2xKZ3mk3E      '
      'napE4pX+ffEBsK/od3xfk/GjaV/LgNgwKul/R+FNlErFUm0Kaipxd+WtU0+UdAo6lljhqGz8'
      'MD/5j2fAVgr079kbUt+8HMCf      kWCUJmh3powE0CX+SFBCVgYCNZf+Bkb8E9X/7Ki0Ts'
      'CA/Vec4ooRXJGAKJ/D1B5UQN5hyiBNVUxCOmxmrq0r8V8K1h6whEF7      GjtsOHSiVBwd'
      '8ecCdJbLId8IAwO2olZJYKjMgHU6HP+lYZjmCuZ5kkoA0XlDoDuTqXR5FAyErJwCUpKl4ph/'
      'TAlKw6nTSSWd      KmCC0tYUNmtntMqmf9bm59XpWemIVF2cwbjV+WvanXH123lqsVZuXQ'
      'CDjWRNVX5dr6z/iJf1Tq5BurT/6GGJ2bWrq7h98eyZ      FGuheERTbVBWykgBp6dYkoGd'
      '0Pthkl3A2RsSxpQQ5tMJAdVmE8+HskY+/oBMmkcaB8tjyB7OFfwFsRrWbDKTURx/lSJ0NjMB'
      '      6IOBjIFSqnBCRtHUUX8GYmWyDHHM9eOgA4pglsj7AUtbiaxzgfK2dCBE5h6k0uczj0'
      'rxH1aZNlVJmwBoglITUU+RwIChbaHH      h0fKZ7DyU6TwKSxM6MEpZ0CUbFSvvEBA+osU'
      'M0uVSaIoH2mnKKPD/oiBXK+T2XknSY0kn3xa9iMCptFFcf4VFD/R+OynIQNm      kvTkoC'
      '4vSA9NKZlMRJYtij9aJXTvVyGCb4wD8tKKYsz42sw0k9mJX7evLFWXZ7Xpt3QLSJ2Yqvzytr'
      'K4RJ940a6+VBdmcUhc      nFVnJtSFn2k6CDeeuXp3Rb39AxSsvLyvblyFlHCbducpQbZi'
      'EX7WJOgUaBIswvdEGpwFwG8bA0wMDF5lmcIXZU9srUchZNND      to5cFLA6y/o2a2DRBQ'
      'F5bEZVOGkvedI8CJCGk0Q2CgQJVMZNg5MBkBTONLtGtDE1HWTFrILyYZb80OuVTZCVdViwEq'
      'FLloDl      SXw2B+eVbMDB3EVznhi7BALjBognD5ZwYN22+UbLQ3ta0NZXpCHHOR6Rw7I9'
      'lfEPeTSChTkBy4EUFYZyJ/yG7Os+M2gMyDsG      ATxbxHdhbi+pm1dhHWqJVdBWJ3AT6f'
      'k0FXkan1DZWFMfvMAd2ytP1IsTgIrGOQgynx46ob8URLzb+RT01CDY9rnCyGg5mcmV      '
      'fPskx731oKVQcbRsL2HsoQvgiH4ol5cVjPwYEDJGisnMYDKfU8qY840PuwO+Rs4ay1RLXIVY'
      'mr2UVB4rJvVNjH2SyytNQtlU      JgOFhoZyp6EIcbUaecVC/kwS1n0n5LIp8yz5L9gMKW'
      'ChIGYdR490HjqY7DzUlSAzWlEJYUNC8mlomGLOJnNcjaUFYoZlQi5d      FpQKGcdBqvMR'
      'IIRbkoroEBF0xknTejXpCzhYLEMn+k8OQANOieMRUpl4KqlTMhdPSHUfPkLTYBSNeRxFZPhk'
      'RodHsAJYvGAp      ZbQkJ1NKOpejnhO0wTNyodwWrzfCRlKKIg4tJhWlUZA3YYCx97guvd'
      'LGz2lPFrW779DPJQwSUOZiUfrwFn11Sxg/JA+4h73k      t7zE1fNlF/o+KVFlVM9cEr4u'
      'gvmwv703QQaGLrlGRcwjZZctosIchIqmfzxpOimOPbF9ZB4QV6FB4luwCxppnIOokXSHDmMP'
      '      ntm7zHhCjfWX0VOmR9JsfQW5qOuEB9Gceo29nxaC0e7XQYPSN2ctix9zABvqrHqYOH'
      'QQlF4gcHYHgiG26/+UaNhBzCwJ2Eow      HvfrIOihwiUVKS0kB7xUwrkF9SBza9TDoVCs'
      'SB/oVek5JkMDyumyVjw5OsKkzQ/paJBlQNEUUsNyG/HwjshpiwtqCmxS5ncU      zE9qeE'
      'KWbqjy9Ns0GIRaoOiWWsR4EHXhkTp1k/SGOBVD7ckCM8UEFz3+R3cUUCDnAQxtcJBalwnCVM'
      '1J4tax4rd6NNF/YTZR      0VzEraNPFelTxSd9KvmRgdSYpTxkhq2xeIMRb6XXNDaM6k+O'
      'MRsay1BgAxJwOlrLUAiVkh/+Qi2EPuQS+UXbF3A048z1sNhR      h2rsNhxGR3BJIvoMlW'
      'CqPIp/I1SWouRPKm92aoLM0ClIfXgdjTSi4eh0JEhGeQQX3XR2QNoo7gDla03vLZQKUT+qH4'
      'hQInqX      RNuUKP+BBMH/nNYedY1YqIDY7Hss/9hbl9XHF0DKcQXHBsPU7+OX+FVrGA5B'
      'AUgE5+/jl9X5n9S3F8B8teEz9q1wvxAXtyhh      tt0CDBScX4V1oGnnimxYVW5u7qW7dn'
      'u1J0+1u/f2Vs6/wcdC377bWptTl95sX7mpLV9Rl9+IU7t9O+j38fHj/uMBaArQebz/      '
      '+MDv4wu/j393fM/xUDLI9of49hAIkzEQAobLX5zpoEfBsBx0skx07onTnLowQxcAomnCMIiT'
      'HsZmzt6nKDAk893E9uSsdm0F      A5lnJswun3SqbLVfrE+gsl210REroMWe3rGxI5L+f3'
      'teAz7IJ4qlMzUmNsjms9k32Lcn9cGyz0krOv2zGlv9Rp0DXEsTb4wJ      /dn6s6W+2nEm'
      'HbI/POl6nfVJ52sK4tUdHWEjYHA0l9eNPTYIAKQN+5LAkS9jWGzfv1DZuFZd/o6qEzYyvj+H'
      '8UtObwGT7Xqr      RnCWe/zEuRX/KGThRLaDiGh5HhP4iRzAP7WQOI8XE3/oY8Tk2/ndYZ'
      'jUTbrwJPTiKVMHYX+zPjlrNna4vPG5iho8BtfRN2Rh      u27wUCaj743wnIZPgioRn1oG'
      'g4eaOpKfRqlT8ycoUdMnAOynKVurV0Atb63+AtzTbsyBJYVqavFnW//spmtIcWwKlCd/0CYg'
      '      f60YnN+EptXXMcQQUdp5uz3IZ2XdaWH2uWF7zLvwjuYIDfhCvYODfMQWp2DURfu4JC'
      'vFPCzWC8WkIsOKPWPuZT5giR3CFhSs      260WL0gcelHafC5xolwpWiUHkAynrGMXpknt'
      'l0X9yAJMmeiUunWBTnUwjvX4VxjWOK8zkSOSxpLoW9n66g+TQIRAYOjuGtpN      F+ZRJc'
      'w/hYrwOIJR3SxxoT3AMw3kgIJeHcrv9VcaiPaVF9WVb8EE0669qdx+qc09BGmkbMATB8xtNq'
      'OfzqLnG7B21kSqDqDp      aLDiH9QF5K9V6KxaIHm4vVtQJqhCeV85mWVMxxA/PfxF3Lgf'
      'aJyqCErmUxeiRzpXZuQRmTLpEUBm3hQAYEe5hPSgECZMQIon      UUvhLl49TcOc/LwpxZ'
      'O2MQQlMPSaT40ckomsAQ4JSdog21IOAcXlHJVsU+t4aeLGZt//0Sb5SZcj3138hs7jlWEB2h'
      'kFvgZT      kAkbqg4PzBtJGEcbdJQQaKbTjPmBAuVEbzLdJRHmaN7VLIQkM8j8gcRRi/FN'
      'JyzDHb3v89fUB7e2Vp/aztTNaD9cUNfXpG/0      SZkO9n1Sv5+GbAQlfXzCbBcKhQbO4r'
      'Tz+heci66/2r7+ks7wbABSs9FElOE8DpIYftylgU+9IfQniT3Bz7O0FlyZT10HdWMc      '
      'MFr7nh7iqKw95mNdm8O6K8+vkYN+U5Unv6pLt2girijW57Y259Sple2fb2yPL2Ag9NoVGhGH'
      'uknAp85OQhFUY/S40vbNWfZb      DKenqVY9U0rhuvibs8aSOlWAEZgZRFUgF0aH5RJxu5'
      'iYgkJtWlwzOx0VToatxCnPnFfW6WQucxqnZIewIl7eYDbBYWxaeihr      7h1z+YyH8np3'
      'WsqyyZq0FlhAgsGcVhKQh7u6pJlBSnEAY1XCNs8JSDzRG1jO7iqBXL9Pkv59655Uff1r9d2k'
      'eKAUt2SmrmtT      1ywnSKl8UAcKp24wpciovSh9AfftvzH0bbqHuxAQPaaLrEDHiqWTg6'
      'A92cYXWXThdgeLNkdT3/htpmAMzauxwVAqXc6dkk1Z      WbYl7DncoSVg22Cm/Q1fpg4J'
      'UkmAtb8UabAuUEBBQROKY+ZBMKagMUxqVvzQwUmyDUso/AwjG8jeqyK0kvhuSmUDxsGZzfbt'
      '      AYCICCN4n6O1ZOsqIyMj261MwNlPhxq0ccC+JNNtA+YYA3DFAOejFik0Z9kNEWalOu'
      'wbEcrYWOH17bBxGZyYbTF+SFLGoBbr      oz//KoUtS3nTDJsaCylyGaak1Gi+zIwJ0GWh'
      '1AiIc8bvz5QNAzfItCGIgz1aS/dm4T6U7DSyXQe0euledXNTH9DqgxfVlw+l      TxV97P'
      'qdB29QkgVaYFyk8vkzttrHBu2VO0Y60dEcSueLiuywaq/tuRP/0Y0yUjXqUWFCAXsKxYtHQ4'
      'Vg1BhREIT3JVhglDIK      jYgYs7uYWX4Il7N+so5NDQ9mUtLpfdLp/qgg1a6AsQHL2tdb'
      'sfAAMpP8JSJF2lMLE2l7P7YKtxD6uSTRkDH2AywyKJ8kAWSs      5gHRtiM4eFhrLn1St5'
      'gUPwM3r6cFGwbsJMPaiUh7jR9R3D0gaxm0kpZe4ZxB1lD0oDQgIQ5MDi3RU9n2wGdGgT0EQV'
      'gw8PVq      rqSUSSQeKQIM7I8M6D2fZNwQuNAf2TdgWtdi9n+0UUSORjLJoW4ge6q+lM3I'
      'ZTldTo4UWXiNIoZuoIFJLlugXmRqYKLdeuuC      pJ+ZFTlJf1J7ioYPsRUedySpD17aIu'
      'E+zGRp3id3njHfZ7akcE5BbtkdxRi5hbrVjHRiomFVZoJioqY5RhEA8ThOoS2gnPKj      '
      'GbnNL8Z/sighHtuGi6WwaY+LzP1Z88xOG8+n64hzCASx+XB9exoLZwky8snoCNQJ4vQYXlUn'
      'xMpjmJVzqJWz+ua8YjFYn0n+      xjApnMV9PChLdF/Y2adrxPwxpu+r6egZFEL9jDA/sL'
      'iZQPDDHGiWWXUMDesSbB0iB9bj7EHJdiCcWOMGsHDg2AlY9J5gGafz      2frugk6G9Siz'
      '2RnLfWY0Tp8HMGKcU66AzoRyEmfZPNMFLNpVaYs22pbB07PVyw/VN7/gMu/cLXRM3XuNl3mM'
      'z1cfX/x9fFZ9      86oyc0f77TLoJn09y92o9DgLXZYGJXwJ6vEUIApK4sGYoKH3gia1Fz'
      'S0XsC0gPS4JrJNGv0DQf1/Ph//X4N9AWJWfB9s4VFD      hYINQtiPipBEAZQCRpiw4wIg'
      'ovdZG+87h6XAgHURyStynNtcmMNXNTBkFLasIeuHgBjNTFELC259sUsa5jDkhMB2IzKZV2OO'
      '      SR5JZTIyBl/3lyCnHztqQPqz5NfB99AVTcCBpIEGYbIimpgpAyNA1rwGS5JdPJOypv'
      'X378MldiMNAaVJgcCAdb/KOcKZYx2C      n6ge9ShnuoflJdTZqvpkq5VizEVZtgLlYc3J'
      'nH3SZW0ioAanldTwSF62ZGNvDPBlI2s4UKDnUW2tdwvvFYPxmVJxJFMcw/iQ      /gH71A'
      'gSYea3IDwW9maT9Mgkso02pR/pdzMNFKEIbV7dIqyppCS2NBK1c1pHi3/790WiA8AKXyhkXp'
      'fmU4MyQvn6P1UGcI0F      zXIA+AyPUUs+wJCldaILm1RAWOuHTP/W28v7PlUCiETRgRQD'
      'iO+wWJnO15mkpkBDg2UFT0wzZrIB33XDxOtEd9wi/i7YvMyE      5tnQCZXTBMnQ6RenCM'
      '63sgsq51nUNJPqghg0DYl9XPhbQF9yTgdNM2/ZWyCKi+K1WacOy2zHJXaN5XX9pbUQf1qLZz'
      'UM4ZpG      8M4NYO7XzdY7VLAz6/j/9qEDBxWyWyvYowW8Y+v3gx9owKNblfXvcddk6qL2'
      'wwKRrHIxyQ5zBmof3+UQOz6SgFuCo2U5mU2V      MmOpkkxNJ3JYh68qqZsf551TMh52zw'
      'tHFxafba2/wttSOva3S+rzBe3ed39s3Irizz/TzY5L6sQrdWFOmx7X7kyLV8ZosDB/      '
      '/QJW8vSEG6zTcSvlHBjAKxj7tPYYvSC3X27/fAO+KZiwZs+OsVso2PZiIamMDkLfpRQUEbZf'
      'bjpUKZwjE1zCwvE1s/uX6/va      B8oYY+ost/OncELTO9EZl8Faisw0eLEi/UoDMcifsN'
      'ka6G/hBLWx/UgFTtOn8nbfcDRkGTPZsRDobn+pzjYEhiiRyuyuVUs1      OK4JPdZEBPxL'
      'G8lzcLy792ntA8H2NvDt7DHjHoeR9GBysAhST1zMxil548oGEDVk8B8bU9WXLyvTk9r4uja1'
      '8MfG9F4Ud0z+      aZWcJZjGjb13N7dWH1Qez+INUI/O4fn0yTV9fWYPNRQ7tX9f4wDZ2G'
      'c9CjMafoR9AXP8FIxMWJEOFc3DM8+NPr4qGtityCMC      bv58Y+KoD0/XlMwRIj4WWO82'
      'QvJKv4/FgTuOEgtGEAdAWGesUKxkxOhorYhw1e6BNAJWgzQ68vIK27BEyAC3HC21oe8fanOr'
      '      iYDoNZlQkywhuNFAbo6pI4dizUqbbY+ms1w8/GRVaXgliGfh9/EZ9CCA9n1+XVuexT'
      'u6HrykN379Pj5LNStuSt++qC5Mocf0      ym/ai3tU2umuZo3LXmj1Jj1cYPOzsbolBo3D'
      'Xp1AqaEmcc+ISIH52Owph4tTHFXS13g9DEq14UUA3siQ/hfJYr+Vvqb1Kf1f      D5iXGC'
      'TjaysdnJav7Ursa9RhAO2wvizJqZNWFIibDgpS3PiJ93zklFR+JJvyO/gqKbupWkM+lXwOW4'
      'b2Gr/G5VLEdDCCIDJU      oXIyN0L8z+gEYDY5yDvomJRikjFBsuhuN4k6xgjkq+hV59sS'
      '53Cr+9wt6rO33Q/EfStE7breYePb4+OuCTIb82OoPIFdmAJg      AWAdrjybHW+yEZjxiQ'
      'RCrX5/bq86e4l+bS++wovq7p3jterYnabcOL8Hhg4SQp9fOPhAMq1sq0+UOORscX+mSSCVLy'
      'fJXQc1      jDS8e45+wdyJH21hwXJrCwu7U5cusbsCZtSpSagY9QS57a+yfoHEvM3g5aTX'
      'nmvL81urT2kWC/UkcQz6jYO6J9NyFQG19rRL      D6uLT7ZWn5PTMKCKxtmdghNTgI34SP'
      'F6XbwOlRqCLx9v35pnVuONZepQRTBSHQUjtWGgkHBvIcbMC+Zl5fYqqe0KfGyfXxcD      '
      'iJjD9Ruq9/ZJ3/iwx4Czvn04+8P0S7719m2t/oI3P5azsK717UPKlr5V55e3xzFcFi8QFQqf'
      'PWuO3pGV0XzZ2G/lN4SxXnII      iEN4YzMFJxQ8MOPHCcUc2W6JSrVfckTuRaA3NLjch2'
      'C/IYm63fhFOWResoSOkzJUCgHfaIn8B8kk5gddnL+P7V0WfFDO1HMG      1j9PT3Hx0El2'
      'l7NxYabPvpUEbbErX9pabh0BiMU4tjPBZqjaZivnoBBPq42A6A//EMsUSrdflDemQAJBkxQa'
      'SxUHNuN1SozDf      K8BmEKOZAH+/2jjLPpYPIevBiFbjxkpcV8TIROjRsYCxjk7sW6HOn'
      'UpPoEiRAGMAjDyidWN/UD2UxHSj0EEMIGWaVWkHOES5      RCVPDJXpA0LgykhjP7E69YQ'
      'cUCsJsmP38EM66NHbfA0Qgiv5yJXbJASJsmoTVlSJM3iZIb1oo18w3A7YRkxVC9iRadJ8a+D'
      '      zK1kmHopdt/L1ygCOdLu0+y/JA6XERgYsGgz1IX9pQFykldX0ZxPXE3rrHEJYNeVd2'
      '3mUQiXW48kQ9Gb+/Fsg4MC57ey5XH7      EClE+asxZ9NsYfI2HRDDQHXz3cIYXbowQ/wh'
      'M463CMMkuX33B3Jx/4w2dQ2D2YX7f9v0mVQwzHQSKTksuB3t+qBl7mLUUmed      21xmR0'
      'mPjJXkU0k815SBxTd9JuD9XDTvpz/xDh3aIstcCmYgHY3OCFkh6yzqfOCWIaPmodnwFQc44R'
      'Yx8I3zJ1YYDOi3xceR      6EBWB1ftZvVs66QPOs/WmgQcXOaW3kf6Le4cMyI6xhzDMk24'
      'nH26Zq6aCgRqFrCw2FSqzikZwVu9yxnZ0X3tLDJuYlN7DIpX      MmKUXK5Y8A8VBJ/u9J'
      'R25xm5YwmP1Gpz09RjgDFXX8G/w4cPHNjDgw3IQbGt1Tlt+l9ofC+IKoX57XiwAVmsoevfFj'
      'YJteMC      rkG4HY7eJ1ry/c/jmW+agi1n9/hDnwX+Hx91BppayK9+i5AZZpjaqwjFdXBW'
      'Tp8kt9zUiC8jiwF6fQ6uWd5NbN8Zp5e2oy/k      X2s0IAPI2t5cUCee7Cx0rHZoWP/YYI'
      'i8eoIswPi7AdOOzk6ujzN2Aqna/sYWIPYBbkEzR4ahIj5bNyaMdtM/RnMlGo5gfxxE      '
      'vELeFGfZf9LYUdJRkMtJmCmPbR34MNsu2r1V9d236oMLlYWLdHCUimlZUVBq/Cg5NHCFhH4G'
      'JeNmHDI/YyF8qWX1Ka6m9SvI      JL92bYW+IVRZeReUYG1ffTwFq+Pq0mIQVqAL6C8hvw'
      'Kic5icSGrDOsSbCcz3HAXqHFniF6DguSRyYsrhohV+7BI1AjmrlaQb      lVAJm/udTiD9'
      '2X6UnZnHbuOAc5BW6i7+Ow6Q5OJfU/S9xEbuk9INu5N+9FKZhFoUT1KLScTFXMFeSuVAZxl3'
      'TcIqlV9Zp6sj      dLIJ9Uh7Tc4Odvnd8uvK4lJ16YF2Y5lOwOZbIaknxhfgYXokPkm4D4'
      'w79IE4y1AVr96inncOZh7BAhhaDgyKirLl/aWwYGnr      /nodWH8PyQTGHO0GmOUNJzPO'
      '0UGH+vWXLTjsWXaEWB5JKiU8CfwN1sKah58DRBzI/Q7Qc8brU2jlsUSEPdvA9iV5dJqHnVVj'
      '      e4T/4tsa+oYO2fAxhmPNLSC2CzpUxAsX0Sf/TSlHXMT7pFKOGtc0doxjOCu48KmbUq'
      'DZeWOBlAsIzh+drlpeSXsDiVjov7CP      nNvuuB6ps54SavNqpbEZzOGqSorU9GxLwNyI'
      'gN7j9PKJQrHAvnU3GFOzYIMYLkC80YUMPB+zvnBVipMhKKNR0HglFPFvfOVi      OYXDDF'
      '+HUIp5TAyfhW8uTrWB2Hp0FO81J/XQXXqYcBgk/Y1bjXtH0oOmRO3ONLe4SSouI02lG6wv5P'
      'CT13gLQICVUhcesS/r      k2+sLn6ym94QwFLZnkKNiozHMlkd5Dx5UjxNbs6hcbIs+azh'
      'xbGMA0ENB42tBjBC6fAJkg8qVXUWnrywLfLGbr3bb3oFBXiK      1Up3JcXzL4ZWqrGk4O'
      'qLKixhm5Fn0DPg5CodfaPRZvU56rmzIiH9PkSGQ4PcwlUS9zDYWZW1BepW16/coS/84SUAE4'
      '+1hWfV      ZZiEZkC5qxvzRnQd3kzJXG9IaYlcZ1XLM8ZsI+4RChCDiKx9kHJdOTg6z3hh'
      '5hAiiwaWxLw7jEMskVVgDttDX6CQTQKr2LoR      U+maXAwwBNQkYIU4ONgUIWaSQATcu7'
      'TGJQgBiPTyJUnceTPfFlNrH+9UkNbrsJNnXNiHyqJfGIIDxq6h0P/63TLssUqquYyn      '
      'KI3fnRHhO4rfZ83y5ue6ktIO7CFsN5SofuKvJKdrRKJY2p8dc26VocEcWkWLEo7bV9if0MAm'
      'FvBxyxLV4XDvoVihrmAdahXW      9dwmJNNEjZOXmKUfXLMcOyPLEkHu+gccfAgKXp0dJZ'
      'es6KjsMTMwoOh1IugTihqbJr6g5HLnhA3PGXJNpg8mBLKX5Bfwwkhh      w5YHU+Bc4XAF'
      'nYOonUFjgMsWNojLlhK1yJZzSNAnEt26o71TufIbxqtdu0nvEcGtTu5KdeopRrVz/5j73ZhD'
      'a3S8hT9cu70X      P+h9LJwj+MvCE2J29Bvmw0A/sx6cxwShsY1N5XZxsiMj5ocDLjaaHQ'
      'ezw1sOjJMmu8OZQg9j5/3GTd0x8yHGy87HSoNFpvm9      OuT06APxLV8MZ7NdZHNbvJ2H'
      '3L8DxphxAd2U6Xoe2+08+I6bw8igFDtdJYnuA5z40IVRU18atp1DVzsPZooZOgjMkZM50gM1'
      '      L0WqcZqdzI8R/YIkaunRQC1j4kS6gw21LkTSPSjkTiTBjYL3IjFfinM8sk52m3C/jr'
      't2cbJ4a2gY4kQ31aHfseOpDsN29lwB      vwinjoa0WP5ezQxd13E7g/e/p/mAqStjgfUh'
      'lJ8JWy3tJyDDIb6v5hCwrKO8jwPecUCqc/1KBKs39JELDZbFmgM+wzwzKfQG      p8PAzG'
      'DF17LxhWPDG4qBO/NPYS1AX2FnL5zM/Uj9U9q9ye37N/aqt99Wpif30hs9cUkx8WT72ycYWb'
      'b6iGuhTyS6jtB+eYe7      pGsL1AVL7LSlTXwzBVcjT/CqOnLyGzcqSJVQbHt8AQs/mFWn'
      'XgEYXvIw8S2kaPde48qENJZ4NY9xPyb3X1JTvmA+mkiSQ+Vc      mRwHY5aAj2fRsxPIoJ'
      'KMN2QQz6ffmOW4T4680Jksj+TZ4yum5ZvZ2xWgURViPnOaiasVXBiRU5I6JD346A8E+vfQU2'
      'q668uy      MMTRjV6R4hC/9pBDGoGdyQKZ8NgwFUcoH5l8VAoLDgNxf7IwQLYfhVYbsU9j'
      'uUw5C1B03SpsMGARhoPAEIeNZQlcb/FrOiTk      GEU1Zt3P9kfiutMPBzR7ep7gtI2pSN'
      'QEa/YCO5doMZUwe5WdS4TNdYgOVucS0ahDHUygapRoMreZilhdeogZRB+wN96tpj5p      '
      'GKn46H3AE99QeVydYs8w16DQxAUmis6gsbgVlAorOwcRNTx6dM+BRLX4C0FBFNmZ2YLZF/yZ'
      '1G8aA4bcs32NQvZ9UToPK4ae      jiDqvxbdl8ZQY8qrlNO1D9FYQaGxQcOVqeNzLFbIBo'
      'UGiY5PU0lxEoCuJy8C39panwCTlGo9sEcJTkm7dImGmG+trqHBuvBI      D0zH2WD9Amhw'
      'SNfVpV4QpoPK3XF8+tZ8KFlOW07PGeTh8bmoOZISLQ5UEYzfgRpzP9kVSppPYGM4st5neCYt'
      '7hC4TecGw22H      JPINqWQuEMJHo/GAC38lu0HcCIVZg94wDoymE7UeXDRyJkki8wjP/R'
      'ly2UopbYrwZXOipE9vwFU6Z5Lo2etbm9/vVRd/Vicm      9lbfvtEWL+5Vl99sby7spe8n'
      'ctBp6rvDF81vL+Ew5ujEm8vFTW4gJjRULKDHLYmE+lENY0LADEJbLoBAghlkkL6DJwINWl52'
      '      Q7AUfxrbBKmnmoFHSkW8dAavhhKhjWQzuOmhSjr5mNO8P1Nin7fwF54oNLaUudmi/Y'
      'gvnLIn5Jc2idV0DQ2gqRW2x4wTmTke      wdwJLHiJnl7M5IARuN+gOFwvwKkYsL1RGSKk'
      'ktu7bCcfeKZ5Vt3J8UOzZtFfCMNtliD10VvUiuX6SfXiTXVyTSIIgA0GmB94      iAgpK+'
      'mtP0HpG+qMpuEd+zCTPiR6NiDRS5aoVWiyJ5mNKTAZOxFx499s0GwoGZqYXJHNf9Bz6dRJQ/'
      '/L/dtMqwTpWwpsXgg4      Hf5lXLGfAEYlYIlTi4gaht120UZMIOFxOcGOKg4ZRlKDZZ06'
      'ptg6Xklb9zPMugg/g6ywQRTjFyNMSQfcPEFYiqsQPHOe7Dx6      pM8BQtCdCGaHEDVDR+'
      'JIX6LHZPshuy13J3ocMqC6B9gAaKN4GtyvJzTJs3UeUkr0PBI15fVtFvMBa1FQkmM7k5Iakm'
      'KZjbis      cEqIRFhW03UFp57w0D+Ob2p6kyNnIXKp0vpga9Z6g2bNywHIvgyjACoXZUIp'
      '2X3oBHMpE8rKuRNZcp95KWM/cms/xFr3rgFn      khF/1snisNIK3TzAiQICs0z/4ltoxV'
      'Ny6VROHmNqmBgcKdIFYHQI1gSJYEJH48w0tSmmLqIpR8IF8W6ju+S6NXJ8vU031aS9      '
      'Ev1gj9Xd+VldeateukfMvKnq0iItKYbUKY5rZVq9jy/CnVQdv+GzzSc+PcILcmXSd6ivK2Fo'
      'E8Es99G2kMA04vDEA1lXydKl      cvkZ+t0cUytzk0YRss6xANQowHDO3tOWr/gGzJOB4+'
      '0PXpV/1GlAC1c1uKtWm1o9+vcGrwqV5OsW2/6jPQdYpt4wi0rsj+L7      wNBxkRj8LxyU'
      'Wsn/k5Qw/h1wavPuNHQDD6qBHzGdKqVMN42ZvAsKOciu1jC5+oIkwdj4EPQ3wDMdTnW/6Riq'
      's/rSJVahN//r      ISHsXmYnVrqgi+oDoK3z08xn8D9yTyklbefoYga6g4Du4HuiixvoOj'
      '7N7N0voFN2ga5RR0d1jm/HGJp07uvu4B3jaBZwUCfw      jlG0mNi8t/M9+dJqoPsc0Pnh'
      'P5/B/wIC0h30X9aR4cxpuVMMOsOzO2R41oHh2Z0xPFuX4dld8sWV4VkvDCcmI33rncHW9Dz4'
      '      8W32oARjCZgJvIC2tDq6HAQLr2R2N1iXs75wKPwp2X3kdcQZXrbtGPaJV0TgpkC0oU'
      'G4+MswFvAgfMS63mPhprjWzTrpR5CE      pMLugKu1S0M0tUlRB4yyNUuzXRm3wlmjqNPW'
      'uGtRsV6HrXC3sim0a9kHQUOZ8BlFHNTb9RmviUVHK8kSvdbSzyH2Ulji8KZI      6DVIrE'
      'DWVCCrF8jqBbJiAVFu0oqDZUWNNsOa6oQ//sFiPiPc3lgDiT47sXa7AscswEnFFVyfW/wGU/'
      'dyButNhW/TJVE1kNln      FjfoJpFSdyqbTaB1gHUtxXvdFVpXQn5dSPZKxvdnuigEAjTO'
      'wCGnNm+yLpOAG7SJN1lXUBNvso68yTrxJluLN1lH3mQ/BG8E      fU3VmuWZXauXOBIO2F'
      '0MtdRzrUmCh71YdPSH0P32A3jm2QanmveuCC/8PvplX7L3y87OQ/+JSUm6TNMuwzLtop/K02'
      'f6yjFA      XovUX7waLSTLKcU4TaLgGyjsWZoifYucnM0JSv8Q3IMLc+r8SmXtXeXJZdwX'
      'Xl+jL95g3Mv2OHONkyM85NmpS/foYpG8zPLu      rvr8Ri3XKpkf2F03OkUBk8n/j9DIaN'
      'nv942UiidKsqKATR8J0oKCz4JD5Ysn0Oi3PKEjfZqRtlafwsIZKaU/iFmB9bLmB4IW      '
      'KgK10VP3J31X0niDhHIvYHY1Zcj7f7QKc9dbcEpSv07vgPSpIrGYoTb41GNV8AfdxWtjjyfY'
      'pMl2LDBje6cGutzy9gx9GPW/      OTxelnF4aUaH5rn6OzI8JxAQIm4tDdWe/6TeeYIy9P'
      'NlvWFUnvDdsEfXtGeLlbVH6uy5rc2blcf//GNjOhQKmZ6nYY8v1Hpr      yXhkib1xMLzP'
      'QsSwS+dK0r/vfC9RgmgXaFdXsJcz9CbVAg15c8LgLKMN5pP4isN9tEEJ5M68pBcGqN3L6UD2'
      '8UI/CPeAVONB      HEAXsDggh3OKkitgyLj9cCeCW1Umg7crMDsDb92T8Cjoynf6wSvy4g'
      'fG0NHYaKSR4XMIs3XgZ84+5t0vn7ft92HoovlAouks      olOkE3cjDOgPs/CTvjb+eD6l'
      'SzqCH9MVtsesz7/qyphg/kzyC0ofZxZ+tBFdj8ro0FDuNHDJ/uaQl390eZIUvX3EYrtDpw4L'
      '      y5kU65eCEE7TXVNinAfctZwej9r2aQbGO4/uJr9m9Jhf8nPaWcM5xKMHa8aMB2tHFQ'
      'fqkSpGz1JqtRvLlFB14RGj+Po9Gubl      hWJzOG6wZtRa0ByPFqwdWla3DXS4IXGbd/T4'
      'UPaTBCn6xUDIgClHD19kyZaowza24K/ZXOEYRNApSDXoHpMZbPAeXhmsHRpZ      i0XOys'
      'V2fT2VdlfVi+qOhgOr88vUDmJnRanK2x4fB3MBbCBfDVIyxYLscwidFhf+LFCPGFYY9vcCL9'
      'Ikb3Y+ow+jsVgPYfji      2SF8vHNKffMKwZ4tbq2vq5cWgS24HT7xamv9GlJpmovE4UxP'
      'jTswoNZ+R79Stlym57gZRLYlUvn0aD6FuzShodF8vgN+Hy10      FVMZdt3qbi6RtlaipE'
      '6RiI46gwQnfOgnaqsSgw63YPjGi7gJw3dvph0nWazJ3SwgYlbbfOWCUOqPDAhXudAu4NJR51'
      '0uq3De      uc5sc5DB7Ss3dXtVrmkClUuptDyYSp8M0XUHvtvhD7iQi5R9kCsE1LkfMVSN'
      'yLN2+Zp25S1gBRneenu3+ts1aQzm6wKo2Vv0      Q4qEwqFmCaxJqSkubW3OSt1nyllgCL'
      'mn82ll/aZ0UC4fA9jiWFexcKK7XJL2AsJea6L604p2Yw75jEdSoZtTpRP4hSbLsSMH      '
      'unuOdkjazOT2P6eq93/GfbtYlFSXK5Qlbeqpdg0v5QPEQLI68ZCRf/2VBDKdpzV1g+UhbW3c'
      'qi69276+BBKl/XpVvbOi3h2X      /j1+Bf5fqr67Dasr+szS9vWnoDPwor1P8Ebc7cmZ6u'
      'RTjJNc+qEyt1J5el2d/0l9voAxijPXcBKit0LPnwdLlQYuajfeqhvz      tF2IJ3ngyIEk'
      'Rli1dx36e4JYoFSfzJzDkrd/qK58qy6/qb5YxOiNG79oz+9DU6WDHRLkaVfwEkFaLSh0IFOd'
      'v7E9OUdZwlaW      MAIG83JyKAf/wavp/WO5DBgoeCtCPo/ChN7KYlm4IAW6p3wSWAirdG'
      '3uMbJs5jw0XqIcUyTKx730j/rgDRUI/fpBjtfPFo34      5tfby9vjt4BEUlUoNYS4oQHq'
      '1IrUdxIg1ukaVpt+TKOl6XWLQsNg3B8rZLC3YIyrFyfoFZygNrc2r26t3gLluQ0a4O13yKVz'
      '      79SJWXXjvLq6ql78p/brInQhFWDOz43q5Evar+rLf2lr3/JHSVncEbm/EqavyoM12n'
      'S8SvPSj9anS00qNDc8UiyVpTQRT0Nx      l2D5QNM4BAwRCqMDjSpyKUYO4pCMEPD5QFeX'
      '30fTYRzDRzKP7/XIeH2C5R0Z0PL5vFNxllGrvHA+EwapXlrJ/ZdcHPKzX+nk      qWIukx'
      'whMYMt5vOITXGzsscNyjwM3CDeq0W+ACttQ8g63I8FeY51zB8z4ezC9ya6+3oM+tJJRSG37L'
      'vE1nimpAYZ9WlAnMLp      XlZLiCmqoJHCFRYU5nhAL3MZCH0OWixooIVkYcfVhlXZNdag'
      'DjdgEbuQWRce47UJqOuVEKjpN8ipRc0okrOTpZDR8aTfgzZJ      GLCOhdCBUurEF6Ny6U'
      'wnaD2xSSYq6hUT22UZDx+kPWPpbKpkw+XcmvY0GhVIl2Kiy8Jl/ef+o0e7nDF15go5JevWOO'
      'GNpGOH      kwd6jnZ3HupK9Aalg8e6knzabZPCp8PRWCwo7YkbB9nHyEk1IILNMqExcmdH'
      'LiNe/FUkd3F84zvl26cPFD8WNdUQOCu8GATz      GCy6lRFybRadV8xDHp2h9vlEvThLTS'
      'xicV9RF37Q5qbZpEzmBxLRcxcmk+q3m3SuQP1vzDSCf9RECyxq/CNKYAdvnBqzorLb      '
      'V04N82+kBCym1p+HCC99yvWHg4R0PBOolBkfd/cojIkb6L7x49NxCqjcMRDo/Ij92lnIxElE'
      'lKgdsA8jmZ2HqXWq8o+NBIIg      nJ3sHw9IrfF84ODokKAXaEjWaCFHPLCQNwRci0Wbm1'
      'qcS58ols1eQ+u2trBRUgjUfpkQQ/t20Dr0S44OBSVK2T5X7XMCe5+6      hKCM9XpIk3PN'
      'piWcaq/5CiNUVJsSY/QCWM0BsB8WbF6e+rWfliWB12Gnc07Ok5YflFA/aKCBoGQRXEH56aqO'
      'W1aHjnR+eaSj      76vuhP+DTnR1pziDYzjW8NQepc1Pxp6Ra15O8H4nMDWq/kTSVxV0RW'
      'GzP+yq2aAvhWoEsAsUM4PRKmg1JjOG3Poksn6NvLeI      e36P/IdY6d5+q27er1yd2b57'
      'vyENVrMitY+wy8yIsgNzKldOJv2KnB8yLZ0oz/JDIUwjgSDFcoNJCZPjk/727u4kCdIMmHPT'
      '      xcJQ7sRoSfYPnmjrSO4/aMkfzhVQGPytTaDGm8LivYhYazIt45LNH4lgfiSMN8eZId'
      'JDJ/h9ebQuvwXFSJFs0Zg1GsnBLQhc      QSoOef+AtH+MyqNy6Av8rxUpdZLQLROH0njB'
      'dWbQGvtLW8SfJxVumLJAgIyOjtBgasVacZJsQ9lSR0oyRn/a0tk6OVPImA/4      0n+S+u'
      'NaZXFcSDEkgjGeCgQeOXMSCHbmG0yhvIwbvSZy8SgbidTRoandpMCEJBfoYZpAsEY2jXoW0I'
      '2xZznxfUrEPCbtAXmB      8q3iZZpZASpL6t8jNSKUXbRIlSfk4rAM87Pf92nm9KeZz8j/'
      'Ez/zGNWhgMtP6hoLSHv3SlFyBx1LRuRZmgxfGPoa1rciCQ9N      HYmVijxEiSyXT4Z6Sd'
      'C8QZzNWlBgjGXlYZjBFdnvg9E7LBwwcDdtTPOKIo5GX8eoUi4Ohz4vlnL/VSyUU/lQXzfzHA'
      '6mSsQv      Vxw9kU0X87C49n2SiCZaOsPkLtf0Sbz0qZCB4dzdc+hwe89XNSYEGhRhw5DH'
      'nqWpBgYpkyqdtCWWs7n0yQKQJL6pbW5HH0gL      OobNpPk+oXYSpA7l5HzGMcuZajBwZL'
      '2BePYe+hzjpto6k72H27u6SBwcFc+2aCzIWknEuS1cj8rQ53Iqkyug35Pg9PvUt0vV      '
      'zeXt2xPb69/5SHiIDyOzfAELq3u/3F+fYN8n8ebGxqZWHx6nzOfkoTbfUD5V9tGHHaHeNgxB'
      'iQdMZA6nRhwJFKrv9/vosXn0      8fKeDAzURmMrDtIPSk/OEAQH9ifaOxOAICgSb4aivL'
      'fUIXK0ozg8WBwsnhYaFw2aZA6mGxKNE5RSJegznnj4y77EgZpos7lC      6O9yqZxL45Do'
      'TZeKuMQpWcWro/lA9EDCPkwSndHOZp+3AcFgRep8nzTFm+Mt+3kqzo1tkailOx347olscze2'
      't+5v7mgi3Ujw      /X+4o5pLgz7MFjPCRIDXmo2kSjI6XFJpnBfE83xEAlGVnQx1lnBbgo'
      'OS+b6jvQesxywMFjLqTRLNO0fPNUZ7xHzVO6nUcgs6      r26I1ERB2EG8tlggNIKrUiWX'
      'kdt8eXmoTPRAPt/mO+OzWWRDrs3P4s6Tf7BcCLLXMIFgTBKaT+CKBX/S+hyn48KPHDEkGDHw'
      '      FWZP30AAX1TwwWICJ+tMjdtYoAATVDSlKA3vv8otDg39H6Wb8jDwPtttiHAQFj1+31'
      '8SaKP8FTo3KR7/FQC65NQpmQIMDdl6      HgDF2Xp0MAkpzOThYkweqZDSwxmiZk634TT/'
      '5z+fHBNYNkjFf/9ouVws+MWCbax0cXg4BTJPsJjnEmCJOFed0OecGmssOn5t      MwNLt8'
      '1dtnlgMNMWroV758OUPOWioN7KQvuitfQe5Rz+hzDxDAYKEx5aO4QarWzIoY7SOUOaabat0p'
      'aeKowOk3DGYgmYj4sS      pBl47ROfC0KX2tRFdWaN3ljzx8atysY1vCzr7SakSJ9JNB0+'
      'KudWqtO/VJdfajfm8DIasotCL8LcWn+49fadOv/r1tvHuJcy      M739zyWLVy3rqhMFi5'
      'WqKqqd2GQGUhZnnPKDQdAozNeAsgsfuUbrlkgYaTWzJdpLuVTeRw5jGUbEiTbGk6ETrrYPU5'
      '2s3qiT      CiWkob+t1Y0ixnsm52RRaJoNdCG3V2FS+9h5NqVvripLdgFsI8pU0+eHjvTV'
      'bEwkbJPBrNM6afVb9YXzOomuxyzGPVuyS9uL      r7a/fYKHDKdntHvzNFVwLJfIDcm6mO'
      'jrEvPsSW3NprCL3+V9ZlhChsigcnFEny9P+5wA0UEzkjqBkYPES2GSBtoWAszaodvz      '
      'VMbi3qZnIENkjojQPIQAsCbCwSIJRJVPj6ACNntksNyJUo5clm2YgCDeY5TjEQdQGrJYA9oA'
      'B9NLpB2KO1MOcAQvCccO69HY      YYyHga460+Yb00W1yWHMIQI2FnzdX3UdPdKX6PjcZ1'
      'MIkUZDI9iFaKdj07H2f185X3NRE4kFRIm2U0Cq7Tp0JFFzoLbWqR5D      rcWQQvX1Q3Xi'
      'tQtFO2EIk98d88TppW3pf782YnzU27cxWhWS2FMTwlFjk1arT6O7mmsShHMwlTkhO0knLEk6'
      'O5vIdOukT3yf      7O88sL8z4aunUEgFTmIdMcRaFqeTSIvTfELQ6OJ1fd4u1s0BK91kjo'
      'tGOxobE/YLWaXac1orrorZ1NdYjxZ19ioNE6lMT0mn      oqGIz9Gq40TVEPeaQmWZZ22T'
      'irp2FSYV7fvZrc079kklU0yf9DyntLbUnlPeZ0pBIsR2gRYuF4cdJxUdtPackkmLDcICjso0'
      '      kxZNKbvi52OhhfVzi9WVDMY/biSarPlMWpfAa68kCV9VenyZqhiqbnyGeU+QFDEwNF'
      'XysklinhtN5pmTnY+QMMw9ILYtBgTE      fLVmyuW+ufqoa6jTiGBx7mDFIe4WmRcStK9i'
      'tv0AujYQuwvXBjoTdS4FHLtWlMkSSq9gePBhF2kiflxDNnBQmgQw7Sh+CLYr      MwSj7m'
      '6ra4+0u4tbGzfUiSl19t7WJj5khdgkTJh4iP99e53ex0Fjwar3f95avaRde6NenFCX3mgzD7'
      'S5acvWB3PoMk+z4N/1      I3VBqVjKoTvHl9W9wHhcpYjkZ2RYWg/nCrjQ9x4JQnzdbfWc'
      'ywFnMl01Bl8PNdPeMbh+QibhGXr30JbRdXVLZ3tnh+/9HFC0      htr2MScsXGOhRstzLY'
      'J36i2tqLffbr297MUJ7DjxCy0jWoM5fWtPJYCwJaCv7MzHHuniMCMr5Po9v5/oiljHAZ/+vg'
      'i9qYtc      0Yr3/Tle9ucLuAuJX1BBxskEHbN+JyC+JX3nMlZBou6lvcZxtCjeOjN13RcI'
      '1FgVmjktST5x9cu1klLM5zJULUVqkOwsLa7m      KfZ+3IHDtelDhjs7g1jX1nD2e+pval'
      'PZyVHyjiPFqsqUvJflIBm7+UFySn5UoYhpQ5W8bipNXoSOVFdeVNafkrvwlvEFc/T0      '
      '5TG+nQfb0kBkGtAsRX4fPxeV0Cczu1iZnsTwdy8KiPsbiNfLah1bff4m0p3ZeEZUArzAiFxK'
      '00t0HBob/rTmiG51G9GS5wVI      LXqc5jXeBJv9uLX6fPv6S+yK9VvqpSd0+lBn1iyGZD'
      '3nhLiVb3gQ6k93BM9wKldIplOFUykmOB3k2y+s8fcfdNTMYWpRWO2C      U8og30/lex8M'
      'GZ/jTrHdEavBJpASOoN7V156iM1zNbddajdX2Gw6oxB4EzXYEHzH1KF9yVM5JTdIrqqmoSE1'
      'q9iJFaJjQQS2      /hawOnS7ATJUIvfzEiQWykn+GMFt5wUNTRsjIUx+f5jurtOfbQgIhn'
      'AhnUW7sDBmZSrFrEcYsIqsQReYyncDOjjrcUeAxVqc      KaSTtB9c+myH5ckt2+QsNl4k'
      'gJEr0UbrbQJGDAKNYkxm6pOURDqSYzBn5v2mgU01pRSBmVQ8YZWO6Mwhu3iMo3QPr70DOrPr'
      '      SyFgJx1x9kU3cRMH9z7EpTqNdQHMeMYVI8qMg/RZo2r01KdxgYDrZF4r3r32doIupP'
      'BUGDmrfWUZT4iQSaHW7ICv3JLGOvle      shGuiumZefTuUztDdLoY7hZQhdPUBPkA/haq'
      'dwV3ckQcTcgAh5m2FKnj/seoKCvHT6VKjOEkfKSUK5z4O6g7ftnLyi3tztPt      8Wnt8r'
      '8oCzEe+PwbdZIc4PttHhqun+Gjb407zsnI76kV7fkD9cEFnINN/E4UMGimxPgNBOVwUdkmkk'
      'dP6CJj5FSmWMifMXgs      zNHOYQ3GnG1bTu5ik8qOn5Nk30cjc0tNBXra4lHY8eFntrlB'
      '/UyCtWYbVfpuJPLYJ/YaXk/AVAVoxqIiI7MVXXBcZTI/5kEm      82P1ZTJiWoMNmgIA8m'
      'N8qrB2ym5WX4NDXntD4OBgxGYMACJHW2CHMznGDObZhm9XTikPFk9T1MyjFnPcjiKiVX9z1y'
      'ShJqmn      Hh1Ga4EehCSOFclqRAxG0HzwUIOzbUUjcExeXxat4wElLWzbhDZ1DI8FMFk9'
      'lKvU/DJDuzhsHHtmVx6YwUFH+TUPi8FBL96j      FrN7wjyWB3FPW3u9rl66R69zsQ9keg'
      'sDwdUScBiHZ9hS072K1YnKv9Z05HmZamSlBmInUyIKc6flXhvDTojWMSsO9iQSRwS7      '
      'IurNMdsktNDZzCAxtemoYWVEzVZGFBofZVYGIcJyOw99SAbaQu5+hRUQsSlwd3/y6dbqper4'
      'zNbq5a3VNeqHq6w9FoQsrZh2      I6OOQpJW3NSvuavwFirfZxKVB0of3i5gFomRorXX7M'
      'v9qGsNLvI2UnQQt53iV6fubd98wDFn5DygfU+U/772i0S7AMNFya06      +5hRXjyFZPv3'
      'RALvXccGntyuPF6vVYe3KoztB/MsmI5+wFkww2dB25wsasuobdLLfJhJr1ySZTr2ED2P8aTY'
      '2R0+bX76CluQ      vUgeJC+k4Z8M8SBL9Eoob+4PsMlh/efL0lBUvMmAza5xPkFRH/UgRk'
      'h6dU/bJsqoZZ0NCU5zE2u8fXKKepuccDF4Euxkdo2y      32CUPuaZzb0w66MrxaDk17nI'
      '3vKbuo77nTSLMVZ3jNLMlrALc/16N4DMoyIk13rRgpEwRcvv7NKmx9U7T6qvl9W3F+B3HLKd'
      '      1q6cL6yX/Cd5+E+gNiwVFgSlkSBjxvqenjcgN5qeJGGFhBx2W9BYDYnchWkolmbL+r'
      '9wie4lsvVXfXVfLABUkgclm7bQS1HH      wU4MvfcZ6Yi5jvndjBvfjnvUpShf/8Lyb2v1'
      'eXVxBhe70M3ajXvqygV0Sq58u+ttB8OO9X0Si8UjjY0uLuhIuO6WukEurFBh      BlYvPW'
      'E7q6uz6uRF7forbfoyJGozk+rSLeIHrmVc11hCOgdFWC0LDCTnL4ijguOR5YxEc5X2RS0V5U'
      'izI1oYqx8Ba4ZeD/tB      0KJ+0sNUB4tMR+lqZ59uM+hsItpC1D4WGGhz3d0gXQFZymbI'
      'jZ41NngEkaEUuy61qM/fbU8sHLC+UQ0keDAnDFiuQXgv9DJd      YdIh+ORGOovHZUUdMn'
      'LKUYOY7cmRU95M55prc513I6eMQIYNyZh67r3Gy5qIXbw9Pl99fBEvHru3qi6/QbVxb1J/fl'
      'EYf7vQ      HM6eM678x8TFTUwgH4OITIG0pz6gVYXIPe9anLEZV1jcwboSypyuU0bYdnea'
      'oaiEiBYXLW6zjqymzRmPLgD4d9pS9DQpqnsz      RAbUto5ASq3W0WlX6NMW6DMe1/mnPQ'
      'YVmSrb1W6IvhCOwUKYepOrS28rm0u4i4kjZ6by8rE6+Z34tnI6Vmdd3H54f6JHWCzG      '
      '6vjbLevgUsykMWLOHuWYu/ngFEhZinHdEPPVCybX2/HxA8oNssQO8L1vaLnupKYXWbJwr2Ix'
      'L6cKhh99EBL8/IRxrcsvzVR3      4MWmgzRuzKAdFt+S6dJkCa+32hj34QXXVr85RV9z6A'
      'pNdQgQYzwwzYkenI7UvuXnz/QoDW8nO9y2aGvsSqNxGHXzYSHvYBXy      PT6+anJbFEfk'
      'QrI4WjaC92tX0eTmiKM13H6pXXmj73fY/eoea2IHf+3yBeWd92jMYkUusQLYEXoHK7s22WG3'
      'JVZrt4UQ6ry3      IgqAxanc8EEOAGFPe4u0dd5CsW6GoKIKB5w0cRyfsbr+UH133dCg8T'
      'oat7ervU/c4Yzv3BMZiQqdkY2bHY5ArC/OHI6kLlzW      v1vAsChCaU3nXzYu+mlN/qd8'
      '8QS60eSy7PdFQnhi2icXiPp18EbZd3jipkki/iH3Ysbi72mN8vYhE4ndIWdQopmBJGf68BJj'
      '      qMY49KJPRx3FglKEoYIzEg/77tzfeaD2Qe6agUI1RwTbUsG4EbBJi6XMTlHnCgqYgS'
      'bWWjZAeAd74mOtOCQoT2vSBYRGWP0+      fr66/Jpu/eKm+u/j50TvN5j7YM2br5OfqVwg'
      '1y2ef4Mxd7bo5t/HZwHp8YLP6fYIFj80swZr9+3x87AcdDwhJcQzsBN7Sdl6      ghiP5S'
      '1tqmuPqq9/3L41X7myrq5++8fG7e2fb0CiOn8NqSOBSlAXkEzT8Z06Akl/ArHVt9+qDx5Xxy'
      'fwbqx3d6vL51h07Moq      3od1/2d17rI2fc5yVs923jXNb5uwRYLQOyr0yysilkVh1r0c'
      'v9XCVrAgyxlTgAwJqGGlSvI/bNdhiJddYGHyoIXtLUcxLuY/      2qBZ9qO1ltiZ9JgzhN'
      'iWXFkeZta9OcSHuxfSY26kZJGUrCsl2LLsexHC9EfWwRnpHIxFBbQkn8gVC0Rx4bEVcu+JGQ'
      'VMR1Si      rrxV317Hu1+vv6K+q+1bC9Xr83RQaHfxalN64Q7YGeqbX9TJcfNrIikSRpj9'
      '/5s71t62ret3/wotg0EyUVQ5QIHBqAukaD/s      w4BiK7APiiAoFpUwtkVFlGIHQ4EO68'
      'NpstlF02QNjGZFGrQz1jnthqR10+2/DKGcfupf2HlckvdJUXlsLZBUIXlf55577nmf      '
      '2suwczq06OXPVkzfLxfUVPcwbG6L38bn9iDtwves1MZ5loIKDL85S+orI32lfSSsNYJMUOD+'
      '1vDP66CBZhz7zbmyoEgRm4UT      lRa2Sa/5TaWQ+E1LdhusDwAzRo142NjqsMNk2LhMv+'
      'aNe990lA/dNIqlbmbDY3Inn4rM+h5ep3g7CEcF/Ckl6JBSaFiyrYls      4DNh4NgjQe9P'
      'LuF0Q+Rnxl1A9SYr9NGnZTKIxon3VJkAzFQ5+WbQJndhBt5Lv4onSfhb3FVKBED7Oz/qqDcf'
      '25GpBrv1zsvy      MWkIltdoUSUAtMNyIRHOb63NAZDAKKvC2WqBCxh3B6uh38PAntWxqH'
      'iEeRp6BgkeEqJkacTDLRgu8YcBPR0SNsHEWlstHoUz      gm/lkxVptNoODBCvs+Rsv+NO'
      'lmvDihxUUR1muebrBWNmr9iralmsqcVlisGUx890wLxeTTFY/qjSQG8aycf6ozA5jziDOi7Z'
      '      FbTXzEiSKl6iZ0k0UCRMOdQemsm4ESXwld/TXVbRbpkY/edZ1Lgej5Y2Ms+QppQb6c'
      'HlOgi4AgBiGPcME9Gw09IoaBt4jUO4      LkbM94euLyIv6ILOkgi8tZARVosAkP2mlHdC'
      'h73lgEf5mcnsjFTl9ny03huFA7/MlirEvihwUAz3bLMeMrkgkxpFFbVkxawN      08tOev'
      'BEfoz2Q4oVmXJrXtXQDVffljP5TPvXjuEz6jsHq4Q2BTKxBBT1tlTp5+i724++eYvNthjut3'
      'MHnZe/uJoe7qTXbvBz      LE3w8Nbjz0Ee+qBmWq2B4eT0/SId//aD6Y17mqSzFvXyE2zH'
      'Tr0kCbVArO5t1V6C+1v8fJnLqOFbDaE1xkEZisEQYYwswB8b      t6CztsM8349XJ8nMrx'
      'I4ha5vVAO+NQXio8Or5CKNjvO2q1zysdUP+xBBiaSvF3VRJu8ma6ihxCdE0HzKhELGeCGQC+'
      '/qeRAL      e6MspJi9i5y0EVuPU7GkGv1vwyODLGeAzgbAT44rKdqQUiYWylGQSM6fnMh4'
      'qzomGvyysX74CEAdjy6ra8+0DduPD+7ybxSc      aMLC8fyHP3yPuA0C+vt/IZe8K9oNVT'
      'pz7XYBkYUvlz5RzniEmw+f4ALpZgvKy1bBeKhl2QxHftAAKppsRiDu+x5XqALYCrDn      '
      'qdOybI8FmtRrekLvbq9HMn5Toe1DnKHlBiN+TfBkarJSx02Xv8/z4wbuD9eLi4IvCeNysKVE'
      '5hWcWJHqJQoiQW9mkwERGYAm      Rp9KM/HB4BKJ8vkQpe/UhQXO+D2hAxD2lgdfZ/GGt9'
      'J/vSMqRRZjVOsc2JuWjXVqS5XT4N+DPFIq76nVbJfo6xjcHlfPg6my      d6aYHq/+zACn'
      'SCCVT2LuxWtkEp2Vy1bsuGAumpk+uWxv3DEkHIrAcSMiMKda9EgJ6S1KZ7oJ8DB+SvqraUJ/'
      'WjQYTYu4QjcJ      Zl/dnxoFzub9bAnwk9HfbC528ksSBaZbniHgvpm3GMxHrLGe5pbBnL'
      'OrkKVkJPLN9RpwuJj6lry5iGenP7O1LmZrzNcAHOYw      zqtqDst1K1ohr1kUi+tspts3'
      'RX6lz756/M+7VGfz1mLCJMu33CJ1pfJXBXWBogngZeoiOy1bFqvx55uaQt28p2yqIkOSrgIK'
      '      uXSuTsI1KsOAGQRl4mV+GQmgBJhMWkJsdqm3UH2dkc+5a5OLh1el1zOy9Cu6JIkFbu'
      'GReaFluzeMhz5KMgsVgSostXSTDUfs      0hRUyZw+j7SOqb8jzDRph2uFu1ndXo5vqC3h'
      '7haGMNyYLFCACQ6pOJ/fBlXbngtYqKZ2gicjj3EhE94uZKKbAprZvJv4shW1      6+qDC+'
      '1sasWTut5mLgwp9vKCBG1NlnNZEv+f5yJHXmimXNEqNEBOlapL9+PcpUCUBpA0M0Uvo3jYiz'
      'cHVIioH7dOtUlriK1J      TajVeC5ceTXfXd1R13S+XTbdXFseK5GI+81mYhYt6NDH5ohZ'
      'i7pdZxRU6YmvOr0jU0FUqTNcp6U3VR2k9zQC8hAWdAtBX544      uxia/pYHBHZyrKSQZm'
      '9i4r09A0n561I8xT2PhyQtZqOYLArVlEZnZO7QhwZUAo//2QBYIsNlYzayyWGLWZai4muxSu'
      'UIS77Q      ziOcUXtxnKKEzVywRPnx3GTMOIhSb8XpgbOXo2dRiVuCmobehDoSskB7BStn'
      '9QEfW7rIUXFWc/xQbz8fjZWgIHPTGS0quGl1      h/CJoqBQC5tUSSjOpK+PQnbWFpnUdd'
      'LVBzYDNo8HzdBwIH63ltollmYnJ8uO7+zy/vjzO9NPdh99c3j010OJnzXZWZyXQ62i      '
      'Lr+Fn7YFscbZ+q02mvb4T8HpPwcW3VyYwquPnLw6Ls5k12ctcObClNTelj4knFM5Q5uaI/Pp'
      'FrqM48pDVZFt9wbH003iEZ0s      P/hf3ZqaWUyl9wUEtEtGGAvwqnkWgKh6gioBzEJhxb'
      'QzHmWpWPMAOhHeSki0R0FRb1o0kpw043XSYnmrXIonMmrOwRdBu8L2      Yk+F62ZIxb7F'
      'cMC8mUY7qftlw9MKjerYB3CzZCkSdlvgq3FF+Ca32DqBmQdL5mvLvMRbi0m7xqWyfdo+WkZG'
      '8JGlx3Dk80Hg      7lsEV0pdi2AvdFAuIm1UlB/Fm9ImtJaWNVQAFKbNADzF5V7Kb+Pc0e'
      'BSELSWT51idcol7IyUWNBxALNuebATx2sEVJC/aPPh      jWbFVdbhNGHiXMr1iOTaWKJE'
      'jCfjJ9agyX6TszVjwi2bjrisxs1c2G3TUBrSnd4AAEdDVWzp2Uz1VbyVoAllpsXV6u4h89QO'
      '      UT1hqEy21QdGqj2mLfbYsWOiBLW16DaG2HBla6pA/uPDa+nOjUff3Xn08BbXKj+69X'
      'Zenf3KLF/OSsXKqnoBFbchDI7mhw30      zmk1G3DE/KCtFldZRZ9mYKHYwKB2ybEB2q2Q'
      'a0wdhh4cq695i/QxynMkOf70rZxTgS+0/ZnbTyUtq529QiR1m5rCdWVQRNKh      oyMiQ+'
      'jzMkrqtX6C64eGm931NWcTgjB831qmu7VXuEng0+ye6zG+87q8hhe0F9zJI0fkhELAT5ZnWQ'
      'fx06cAnQOMig4dIIKj      GAQ/BPFxMoguEr0gV2ILEpE2Gnq2VvGR7IrhwMU6h4NGt2fd'
      'WfwPJ+DY/KxAKXyhngYSR8z6wuj7sH3/hfTL3aP9m+nOnXTn      AMsW7749vX4/3b736J'
      'u3pn/7dHp/e/r7AyQEu9fwyRURtlNrNl5MyCF3Z58Nffy9pcLxIKbcVxFsHP6lMTJrIcV3To'
      'Z4NhLD      dY5er+gnHxgcOkXY9UnjZbONKrfGiy7XSi2Jo4OyQN91HL5tAzLVElWADBL2'
      '2XjDSnHIWqaSJENDkNB6HDtlc6pKgsrSSYuJ      e5vsvBzSw1tsMX4imzBMgpLO0etDmD'
      'F1AAzj573+zNL0RMvPtcvPBQZA8IBzYJZNSc9YF7iBdkrJKlw8th10X069VGfg5h0I      '
      'hWj2uMDQeM1IUYpECRB59SzSHTHHajXHBBeBG9ZB1ZZP3UhlQ13XE04iL7b7hA7G4iKJ15Yr'
      'GYZI/KZtTt+/DVQM81jsHBxd      /wI4Gvz9/VcpVm34Nz259vjggTUtY6PRoMyMVxxhNx'
      'xfZmO5stoDOr9VKLudfiQbYZJ0z4Vn460Ghpdvdkfkwu5Nd3aPPjuk      bDUHD9J3tgUv'
      '/N4/0nsfAK1V/TaA7HqlAqI8EastZ75paMY2zFyw99b0xj1+wrxh+YSYDavGeBMmwPdCclaZ'
      'G3gRPM1S0G3g      o23MqC6JGc7pS8GR0719YZF97zDdvgk9AGnBm/KdvfTwo/TdPz4++I'
      'gvxXl8SsVyDU9sZhtt2ncbr+MsfL8K5xc4vrHVbm2x      fmj+lYqC1pwianJIRLfVgHGo'
      'aK1LIpUz9fSqsydFU6sbEqiHHqGM94rnKhBfpTi8xTtJihrQTXAuXyYpypgcmSa2LwuH7rbs'
      '      uC0Z9QseUyUpbUtvUtA8dleE1Rfh7ob+unsp7MhxXdCRXqtlRgHurN5H1gvnwckrVe'
      'Z5BUS6oS8x+NtVlUL0YSmLgfqsaGOy      gZGaHNnddKdoV5zUmovebEP0mYFZyF2K0DTK'
      'whf3BR2+8yNWNjXeoF8+X7srAJYOir8l/k/wYbLCvkial1y9VjzNjC71GsWf      Zzslfl'
      '0s8yrvdcONeMA5N1hIMyuax+t5kmsOqYnNeBqDwGyeh2nStW+epY3kXHZMLpKKFHjrbmSLPV'
      'uLqKQINJDVhLI8QB+s      1DzYNW8u6wP2CWLDCdxdLyhvKfF3VvE6n0WGqo6prE6wIlk8'
      'FktaanMBc/x9qm2EopYfAoHwY4xqY5SH3svW4TgAi73FRdJS      DsY+9FB7gSZ4nJLRzV'
      'puD/PflkDdfvi58qw3q5yTfS0wPIPOLdDbyBK3KW+ig1hKEZG9ankC7q47cSa4AayL3uy2Nn'
      '/a/+x9      WEv/fm26vYsOtQ++Prp+G34LgeXouw+nn+ypXru86BIPPwRmwRwBKbocJoPY'
      '93gUCmcvGYYju9Mv/5zuAcd368wAzXVnBkd/      ugcPOGuIzEOluzd/fHjbmzeSY7HmS2'
      'upW1jEWcodJWOJI8DVHSY7c1dQ1NjbZygxeFikmN6+e7R31cg+YRBDF3e6t19sw/Tr      '
      'T4EvdY2BDqQ3vpWzXaj8quBuLk7CSdh4bWM4vmzRqppaWi6HsHSqWZduArgIFsjlqhvlEVT4'
      'Nee6eGNNwPf0cOgXcbbUHbZY      j2Pk5RcWAPM6HWRiOh2iJB2OGO8IavLzWrp7gCkNiH'
      'dGdH/v8IfrH6fvfszrS7+9nz789mj/Zl6EK925BgIcJlAg5RWG8Nzc      T+99BZBbMC4o'
      'nvxCOefX4WtqPOquUnafRh/pFlnGJSQyL75ofJ6MC6oW8ZXTv3mt8+ovfw2beW4SdcLRKB7h'
      '3YLuypR1LRwA      4ww7v+JNxv2Tv0AGP6l1+iZSdvqNzVE0Dn2c4FyKc+ec+6N4A7Yvws'
      'SftWhjGI/GEl7SRDbOKi3g34SutA7fW0yyDSMLNxKg      06+/nuWFwom2Ti692Gwut+ea'
      '8H8BCvjshg=='),
    'cost': ('account_v2.9.2.py',
      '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'
      'bzZb6cz/APhV+3E='),
    'po': ('everyweek_RD_PO.py',
      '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'
      'qoq5o6ryg22WSP4vsmaYQQ=='),
}
_EMBED_TEXT = {}          # key -> 解压后的源码全文（懒加载，只解一次）


def embedded_source(key):
    if not key:
        return None
    if key in _EMBED_TEXT:
        return _EMBED_TEXT[key]
    item = _EMBED_SRC.get(key)
    if not item:
        return None
    import base64 as _b64, zlib as _zl
    txt = _zl.decompress(_b64.b64decode(item[1])).decode('utf-8')
    _EMBED_TEXT[key] = txt
    return txt


def embedded_name(key):
    item = _EMBED_SRC.get(key)
    return item[0] if item else None


def has_embedded(key):
    return key in _EMBED_SRC


_EMBED_CODE = {}


def precompile_tool(key):
    if key in _EMBED_CODE:
        return _EMBED_CODE[key]
    txt = embedded_source(key)
    if txt is None:
        return None
    name = embedded_name(key) or ('%s.py' % key)
    code = compile(txt, name, 'exec')
    _EMBED_CODE[key] = (code, name)
    return _EMBED_CODE[key]


def exec_tool_source(key, ns, fallback_filename=None):
    got = _EMBED_CODE.get(key)
    if got is None:
        txt = embedded_source(key)
        if txt is None:
            raise RuntimeError('没有 %s 的内联源码' % key)
        got = (compile(txt, fallback_filename or embedded_name(key) or key, 'exec'),
               fallback_filename or embedded_name(key) or key)
    exec(got[0], ns)
    return got[1]


def tool_dir_for(tool, path=None):
    if path and os.path.isfile(path):
        return path
    name = embedded_name(tool['key']) or tool['file']
    for d in (os.path.join(BASE_DIR, '工具源码'), os.path.join(RESOURCE_DIR, '工具源码'),
              BASE_DIR, RESOURCE_DIR):
        return os.path.join(d, name)
    return os.path.join(BASE_DIR, name)


# ------------------------------------------------------------------ 工具源码查找
def _search_dirs(cfg):
    out = []
    for d in cfg.get('tool_dirs', []):
        if d:
            out.append(d)
    for t in TOOLS:
        out.extend(t.get('dirs', []))
    for d in (os.path.join(BASE_DIR, '工具源码'), os.path.join(BASE_DIR, 'tools'),
              os.path.join(RESOURCE_DIR, '工具源码'), os.path.join(RESOURCE_DIR, 'tools'),
              RESOURCE_DIR, os.path.dirname(os.path.abspath(__file__))):
        out.append(d)
    seen, uniq = set(), []
    for d in out:
        try:
            k = os.path.normcase(os.path.abspath(d))
        except Exception:
            continue
        if k not in seen:
            seen.add(k)
            uniq.append(d)
    return uniq


def find_tool_path(tool, cfg, deep=True):
    fname = tool['file']
    stem = os.path.splitext(fname)[0]
    dirs = _search_dirs(cfg)
    for d in dirs:
        p = os.path.join(d, fname)
        if os.path.isfile(p):
            return os.path.abspath(p)
    for d in dirs:
        try:
            if not os.path.isdir(d):
                continue
            for name in sorted(os.listdir(d)):
                if name.lower().endswith('.py') and name != os.path.basename(__file__):
                    if os.path.splitext(name)[0].startswith(stem):
                        return os.path.abspath(os.path.join(d, name))
        except Exception:
            continue
    if deep:
        for d in dirs[:6]:
            try:
                for root, dirsx, files in os.walk(d):
                    dirsx[:] = [x for x in dirsx if not x.startswith(('.', '__'))][:8]
                    if fname in files:
                        return os.path.abspath(os.path.join(root, fname))
                    if root.count(os.sep) - d.count(os.sep) >= 2:
                        dirsx[:] = []
            except Exception:
                continue
    return None


# ------------------------------------------------------------------ 原始工具装载
_NS_CACHE = {}


def tool_source(tool, path=None):
    key = tool['key']
    if _PREFER_EXTERNAL and path and os.path.isfile(path):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                return f.read(), ('ext', path, os.path.getmtime(path))
        except Exception:
            pass
    txt = embedded_source(key)
    if txt is not None:
        return txt, ('embed', key, 0)
    if path and os.path.isfile(path):
        with open(path, 'r', encoding='utf-8') as f:
            return f.read(), ('ext', path, os.path.getmtime(path))
    raise RuntimeError('取不到 %s 的源码（既没有内联副本，磁盘上也没有）' % tool['file'])


def load_tool_namespace(tool, path):
    src, stamp = tool_source(tool, path)
    key = (tool['key'],) + stamp
    if key in _NS_CACHE:
        return _NS_CACHE[key]

    ns = {
        '__name__': 'rdtoolbox_tool_%s' % tool['key'],
        '__file__': tool_dir_for(tool, path),
        '__builtins__': __builtins__,
        '__doc__': None,
        '__package__': None,
    }
    had_frozen = hasattr(sys, 'frozen')
    frozen_val = getattr(sys, 'frozen', None)
    try:
        if had_frozen:
            sys.frozen = False
        if stamp[0] == 'embed':
            exec_tool_source(tool['key'], ns, tool_dir_for(tool, path))
        else:
            exec(compile(src, tool_dir_for(tool, path), 'exec'), ns)
    finally:
        if had_frozen:
            sys.frozen = frozen_val

    _NS_CACHE[key] = ns
    return ns


def clear_ns_cache():
    _NS_CACHE.clear()


class HostFrame(tk.Frame):
    """伪装成 Tk 主窗口的 Frame：原始工具拿它当 root 用，界面就长在这里。"""

    def title(self, *a, **k): return ''
    def geometry(self, *a, **k): return ''
    def wm_geometry(self, *a, **k): return ''
    def minsize(self, *a, **k): return ''
    def maxsize(self, *a, **k): return ''
    def resizable(self, *a, **k): return ''
    def iconphoto(self, *a, **k): return ''
    def iconbitmap(self, *a, **k): return ''
    def iconname(self, *a, **k): return ''
    def protocol(self, *a, **k): return ''
    def attributes(self, *a, **k): return ''
    def wm_attributes(self, *a, **k): return ''
    def overrideredirect(self, *a, **k): return ''
    def transient(self, *a, **k): return ''
    def state(self, *a, **k): return 'normal'
    def wm_state(self, *a, **k): return 'normal'
    def withdraw(self): return ''
    def deiconify(self): return ''
    def group(self, *a, **k): return ''
    def wm_title(self, *a, **k): return ''
    def bell(self, *a, **k): return ''

    def focus_force(self, *a, **k):
        try:
            self.focus_set()
        except Exception:
            pass

    def lift(self, *a, **k):
        try:
            tk.Frame.lift(self)
        except Exception:
            pass


def _noop(*a, **k):
    return None


# ------------------------------------------------------------------ 圆角基元
_IMG_CACHE = {}


def _hex2rgb(c):
    s = str(c).strip().lstrip('#')
    if len(s) == 3:
        s = ''.join(ch * 2 for ch in s)
    if len(s) != 6:
        return (255, 255, 255)
    return tuple(int(s[i:i + 2], 16) for i in (0, 2, 4))


def _rounded_photo(w, h, radius, fill, outline=None, ow=1, backdrop=None):
    """圆角矩形位图。只对四个角超采样，中间直接铺平——比整块超采样快 50 倍。"""
    w, h = max(int(w), 1), max(int(h), 1)
    backdrop = backdrop or C_BG
    key = (w, h, radius, fill, outline, ow, backdrop)
    hit = _IMG_CACHE.get(key)
    if hit is not None:
        return hit
    from PIL import Image, ImageDraw, ImageTk
    r = max(0, int(radius))
    frgb = _hex2rgb(fill)
    brgb = _hex2rgb(backdrop)
    orgb = _hex2rgb(outline) if outline else None
    lw = max(1, int(ow)) if outline else 0

    if r <= 0 or 2 * r + 1 >= w or 2 * r + 1 >= h or min(w, h) < 48:
        ss = 4
        W, H = w * ss, h * ss
        im = Image.new('RGB', (W, H), brgb)
        rr = max(0, min(r * ss, W // 2, H // 2))
        ImageDraw.Draw(im).rounded_rectangle(
            [0, 0, W - 1, H - 1], radius=rr, fill=frgb, outline=orgb,
            width=max(1, lw * ss) if orgb else 0)
        im = im.resize((w, h), Image.LANCZOS)
    else:
        im = Image.new('RGB', (w, h), brgb)
        d = ImageDraw.Draw(im)
        d.rectangle([0, r, w - 1, h - 1 - r], fill=frgb)
        d.rectangle([r, 0, w - 1 - r, r - 1], fill=frgb)
        d.rectangle([r, h - r, w - 1 - r, h - 1], fill=frgb)
        if orgb:
            d.rectangle([r, 0, w - 1 - r, lw - 1], fill=orgb)
            d.rectangle([r, h - lw, w - 1 - r, h - 1], fill=orgb)
            d.rectangle([0, r, lw - 1, h - 1 - r], fill=orgb)
            d.rectangle([w - lw, r, w - 1, h - 1 - r], fill=orgb)
        ss = 4
        S = 2 * r * ss
        big = Image.new('RGB', (S, S), brgb)
        ImageDraw.Draw(big).rounded_rectangle(
            [0, 0, S - 1, S - 1], radius=r * ss, fill=frgb, outline=orgb,
            width=max(1, lw * ss) if orgb else 0)
        corner = big.resize((2 * r, 2 * r), Image.LANCZOS)
        for cx, cy, cbox in ((0, 0, (0, 0, r, r)),
                             (w - r, 0, (r, 0, 2 * r, r)),
                             (0, h - r, (0, r, r, 2 * r)),
                             (w - r, h - r, (r, r, 2 * r, 2 * r))):
            im.paste(corner.crop(cbox), (cx, cy))

    ph = ImageTk.PhotoImage(im)
    if len(_IMG_CACHE) > 900:
        _IMG_CACHE.clear()
    _IMG_CACHE[key] = ph
    return ph


def _parent_bg(w):
    fill = getattr(w, '_fill', None)
    if fill:
        return fill
    try:
        return w.cget('bg')
    except Exception:
        return C_BG


class Card(tk.Frame):
    """圆角卡片。用法和普通 Frame 完全一样。"""

    def __init__(self, parent, radius=12, fill=None, border=None, backdrop=None, **kw):
        self._backdrop = backdrop or _parent_bg(parent)
        tk.Frame.__init__(self, parent, bg=self._backdrop, highlightthickness=0, bd=0, **kw)
        self._fill = fill or C_CARD
        self._border = border
        self._radius = radius
        self._cv = tk.Canvas(self, bg=self._fill, highlightthickness=0, bd=0)
        self._cv.place(x=0, y=0, relwidth=1, relheight=1)
        tk.Misc.lower(self._cv)
        self._img = None
        self._last = None
        self._cv.bind('<Configure>', self._redraw)

    def set_fill(self, color, border='__keep__'):
        self._fill = color
        if border != '__keep__':
            self._border = border
        try:
            self._cv.config(bg=color)
        except Exception:
            pass
        self._last = None
        self._redraw()

    def _redraw(self, _e=None):
        try:
            w, h = self._cv.winfo_width(), self._cv.winfo_height()
        except Exception:
            return
        if w < 3 or h < 3:
            try:
                w, h = self.winfo_reqwidth(), self.winfo_reqheight()
            except Exception:
                return
            if w < 3 or h < 3:
                return
        if (w, h) == self._last:
            return
        self._last = (w, h)
        self._img = _rounded_photo(w, h, self._radius, self._fill, self._border, 1,
                                   self._backdrop)
        self._cv.delete('all')
        self._cv.create_image(0, 0, anchor='nw', image=self._img)


def card(parent, accent=None, pad=0, **kw):
    kw.pop('accent', None)
    return Card(parent, **kw)


class RButton(tk.Canvas):
    """自绘圆角按钮：主操作=实心强调色，次操作=白底描边，幽灵=无底无边。"""

    def __init__(self, parent, text='', command=None, kind='sub', icon=None,
                 padx=13, pady=5, radius=8, font=None, width=None, height=None,
                 align='left', **kw):
        self._kind = kind
        self._text = text or ''
        self._icon = icon
        self._command = command
        self._padx, self._pady, self._radius = padx, pady, radius
        self._font = font or (('微软雅黑', 10, 'bold') if kind == 'primary' else F_SMALL)
        self._enabled = True
        self._align = align
        self._fixed_w = width is not None
        self._fixed_h = height is not None
        self._backdrop = _parent_bg(parent)
        self._ic_img = None
        self._img = None
        mw, mh = self._measure()
        w = max(int(width), mw) if self._fixed_w else mw
        h = max(int(height), mh) if self._fixed_h else mh
        tk.Canvas.__init__(self, parent, width=w, height=h, bg=self._backdrop,
                           highlightthickness=0, bd=0, cursor='hand2', **kw)
        self._painted = (w, h)
        self.bind('<Configure>', self._on_resize)
        self.bind('<Button-1>', self._on_press)
        self.bind('<ButtonRelease-1>', self._on_release)
        self.bind('<Enter>', lambda _e: self._paint(hover=True))
        self.bind('<Leave>', lambda _e: self._paint(hover=False))
        self._paint()

    def _measure(self):
        try:
            import tkinter.font as tkfont
            f = tkfont.Font(font=self._font)
            tw, ih = f.measure(self._text), f.metrics('linespace')
        except Exception:
            tw, ih = len(self._text) * 9, 18
        icon_w = 21 if self._icon else 0
        return max(tw + icon_w + self._padx * 2, 30), max(ih + self._pady * 2, 24)

    def _colors(self, hover=False):
        if not self._enabled:
            return C_SOFT2, C_HINT, C_BORDER
        if self._kind == 'primary':
            return (C_PRIM_HI if hover else C_PRIMARY), C_ON_ACCENT, None
        if self._kind == 'ghost':
            return (C_SOFT if hover else self._backdrop), C_TEXT2, None
        return (C_SOFT if hover else C_CARD), C_TEXT2, C_BORDER

    def _paint(self, hover=False):
        try:
            fill, fg, border = self._colors(hover)
            mw, mh = self._measure()
            w = max(int(tk.Canvas.__getitem__(self, 'width')), mw)
            h = max(int(tk.Canvas.__getitem__(self, 'height')), mh)
            self._img = _rounded_photo(w, h, self._radius, fill, border, 1, self._backdrop)
            self.delete('all')
            self.create_image(0, 0, anchor='nw', image=self._img)
            x = self._padx
            if self._align == 'center':
                icon_w = 21 if self._icon else 0
                try:
                    import tkinter.font as tkfont
                    tw = tkfont.Font(font=self._font).measure(self._text)
                except Exception:
                    tw = len(self._text) * 9
                x = max(int((w - (tw + icon_w)) / 2.0), self._padx)
            if self._icon:
                ph = _icon_photo(self._icon, 14, fg)
                if ph is not None:
                    self._ic_img = ph
                    self.create_image(x, h // 2, anchor='w', image=ph)
                    x += 21
            self.create_text(x, h // 2, anchor='w', text=self._text, fill=fg,
                             font=self._font)
        except Exception:
            pass

    def _on_resize(self, _e=None):
        try:
            if self._fixed_w and self._fixed_h:
                return
            w = int(tk.Canvas.cget(self, 'width') or 0)
            h = int(tk.Canvas.cget(self, 'height') or 0)
            if (w, h) == self._painted:
                return
            mw, mh = self._measure()
            self._painted = (max(w, mw), max(h, mh))
            self._paint()
        except Exception:
            pass

    def _on_press(self, _e=None):
        if self._enabled:
            self._paint(hover=True)

    def _on_release(self, _e=None):
        if not self._enabled:
            return
        self._paint(hover=True)
        if self._command:
            try:
                self._command()
            except Exception:
                traceback.print_exc()

    def configure(self, cnf=None, **kw):
        if isinstance(cnf, dict):
            kw = dict(cnf, **kw)
        elif cnf is not None:
            kw['text'] = cnf
        todo = {}
        for k in ('text', 'state', 'command', 'bg', 'fg', 'activebackground',
                  'activeforeground', 'disabledforeground', 'relief', 'bd',
                  'highlightthickness', 'cursor'):
            if k in kw:
                todo[k] = kw.pop(k)
        if 'text' in todo:
            self._text = str(todo['text'])
            if not self._fixed_w:
                tk.Canvas.config(self, width=self._measure()[0])
        if 'command' in todo:
            self._command = todo['command']
        if 'state' in todo:
            self._enabled = str(todo['state']) != 'disabled'
            try:
                tk.Canvas.config(self, cursor='hand2' if self._enabled else 'arrow')
            except Exception:
                pass
        if kw:
            tk.Canvas.configure(self, **kw)
        self._paint()
        return self

    config = configure

    def __getitem__(self, key):
        if key == 'state':
            return 'normal' if self._enabled else 'disabled'
        if key == 'text':
            return self._text
        return tk.Canvas.__getitem__(self, key)

    cget = __getitem__

    def invoke(self):
        self._on_release()


def sub_button(parent, text, cmd=None, padx=13, width=None, icon=None,
               icon_color=None, kind='sub', **kw):
    kw.pop('bg', None)
    return RButton(parent, text=text, command=cmd, kind=kind, icon=icon,
                   padx=padx, **kw)


def primary_button(parent, text, cmd=None, icon=None, **kw):
    return RButton(parent, text=text, command=cmd, kind='primary', icon=icon,
                   padx=18, pady=6, font=('微软雅黑', 10, 'bold'), **kw)


class Pill(tk.Canvas):
    """圆角状态胶囊。"""

    def __init__(self, parent, kind='idle', text=None, backdrop=None, **kw):
        self._backdrop = backdrop or _parent_bg(parent)
        tk.Canvas.__init__(self, parent, bg=self._backdrop, highlightthickness=0,
                           bd=0, **kw)
        self._img = None
        self.render(text, None, None, kind)

    def render(self, text=None, bg=None, fg=None, kind=None, dot=True):
        if kind:
            self._kind = kind
        d_bg, d_fg, d_txt = PILL_TINT.get(getattr(self, '_kind', 'idle'),
                                          PILL_TINT['idle'])
        self._text = (d_txt if text is None else text)
        bg, fg = (bg or d_bg), (fg or d_fg)
        try:
            import tkinter.font as tkfont
            f = tkfont.Font(font=F_TINY)
            tw, lh = f.measure(self._text), f.metrics('linespace')
        except Exception:
            tw, lh = len(self._text) * 8, 16
        w = tw + 20 + (12 if dot else 0)
        h = lh + 8
        tk.Canvas.config(self, width=w, height=h)
        self._img = _rounded_photo(w, h, h // 2, bg, None, 1, self._backdrop)
        self.delete('all')
        self.create_image(0, 0, anchor='nw', image=self._img)
        x = 10
        if dot:
            self.create_oval(x - 2, h // 2 - 2, x + 2, h // 2 + 2, fill=fg, outline=fg)
            x += 9
        self.create_text(x, h // 2, anchor='w', text=self._text, fill=fg, font=F_TINY)
        return self

    def set(self, text=None, kind=None):
        return self.render(text, None, None, kind)


def pill(parent, kind='idle', text=None):
    return Pill(parent, kind, text)


def pill_set(p, text, kind):
    try:
        p.set(text, kind)
    except Exception:
        pass


def chip(parent, text, ok=True, fg=None, tint=None):
    c = Pill(parent, 'idle', text)
    c.render(text, tint or (C_CHIP_OK if ok else C_CHIP_ERR),
             fg or (C_OK if ok else C_ERR), None, dot=False)
    return c


_BADGE_FONT = {}


def _badge_font(px):
    if px in _BADGE_FONT:
        return _BADGE_FONT[px]
    from PIL import ImageFont
    font = None
    for name in ('msyhbd.ttc', 'msyh.ttc', 'msyhbd.ttf', 'simhei.ttf',
                 r'C:\Windows\Fonts\msyhbd.ttc', r'C:\Windows\Fonts\msyh.ttc',
                 r'C:\Windows\Fonts\simhei.ttf'):
        try:
            font = ImageFont.truetype(name, px)
            break
        except Exception:
            continue
    _BADGE_FONT[px] = font
    return font


def _badge_photo(num, color, size=20, radius=6, fg=None, backdrop=None):
    fg = fg or C_ON_ACCENT
    backdrop = backdrop or C_CARD
    key = ('badge', str(num), color, size, radius, fg, backdrop)
    hit = _IMG_CACHE.get(key)
    if hit is not None:
        return hit
    from PIL import Image, ImageDraw, ImageTk
    size = max(int(size), 6)
    ss = 8
    W = size * ss
    im = Image.new('RGB', (W, W), _hex2rgb(backdrop))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([0, 0, W - 1, W - 1], radius=max(int(radius * ss), 1),
                        fill=_hex2rgb(color))
    txt = str(num)
    font = _badge_font(max(int(size * ss * 0.60), 6))
    if font is not None:
        bx = d.textbbox((0, 0), txt, font=font)
        d.text(((W - (bx[2] - bx[0])) / 2.0 - bx[0],
                (W - (bx[3] - bx[1])) / 2.0 - bx[1]),
               txt, font=font, fill=_hex2rgb(fg))
    ph = ImageTk.PhotoImage(im.resize((size, size), Image.LANCZOS))
    if len(_IMG_CACHE) > 900:
        _IMG_CACHE.clear()
    _IMG_CACHE[key] = ph
    return ph


def badge_label(parent, num, color, size=20):
    bg = _parent_bg(parent)
    lb = tk.Label(parent, bd=0, highlightthickness=0, padx=0, pady=0,
                  width=0, height=0, bg=bg)
    lb._badge_img = _badge_photo(num, color, size, backdrop=bg)
    lb.config(image=lb._badge_img)
    return lb


def step_badge(parent, num, color=C_PRIMARY, size=20):
    bg = _parent_bg(parent)
    c = tk.Canvas(parent, width=size, height=size, bg=bg, highlightthickness=0, bd=0)
    c._img = _badge_photo(num, color, size, backdrop=bg)
    c.create_image(0, 0, anchor='nw', image=c._img)
    return c


class _Toggle(tk.Frame):
    """自绘勾选 / 单选。"""

    def __init__(self, parent, text, variable, kind='check', value=None,
                 command=None, bg=None):
        bg = bg or C_CARD
        tk.Frame.__init__(self, parent, bg=bg, cursor='hand2')
        self.var, self.kind, self.value, self.command, self.bgc = \
            variable, kind, value, command, bg
        if kind == 'radio':
            self.mark = tk.Label(self, bg=bg, bd=0, highlightthickness=0, cursor='hand2')
            self.tick = None
        else:
            self.mark = tk.Frame(self, width=16, height=16, bg=C_CARD,
                                 highlightthickness=1, highlightbackground=C_LINE,
                                 cursor='hand2')
            self.mark.pack_propagate(False)
            self.tick = tk.Label(self.mark, bg=C_CARD, bd=0, highlightthickness=0,
                                 cursor='hand2')
            self.tick.pack(expand=True)
        self.mark.pack(side='left', pady=1)
        self.lb = tk.Label(self, text=text, font=F_SMALL, bg=bg, fg=C_TEXT2,
                           cursor='hand2')
        self.lb.pack(side='left', padx=(7, 0))
        for w in (self, self.mark, self.lb, self.tick):
            if w is not None:
                w.bind('<Button-1>', self._on_click)
        try:
            self.var.trace_add('write', self._sync)
        except Exception:
            pass
        self._sync()

    def _on_click(self, _e=None):
        try:
            if self.kind == 'radio':
                self.var.set(self.value)
            else:
                self.var.set(not bool(self.var.get()))
        except Exception:
            return
        if self.command:
            self.command()

    def _is_on(self):
        try:
            if self.kind == 'radio':
                return str(self.var.get()) == str(self.value)
            return bool(self.var.get())
        except Exception:
            return False

    def _sync(self, *_a):
        try:
            on = self._is_on()
            if self.kind == 'radio':
                name = 'radio_on' if on else 'ring'
                ph = _icon_photo(name, 16, C_PRIMARY if on else C_HINT)
                if ph is not None:
                    self.mark.config(image=ph, bg=self.bgc)
                    self.mark.image = ph
                else:
                    self.mark.config(text='●' if on else '○',
                                     fg=C_PRIMARY if on else C_HINT,
                                     bg=self.bgc, font=('微软雅黑', 9))
                return
            box = C_PRIMARY if on else C_CARD
            self.mark.config(bg=box, highlightbackground=box if on else C_LINE)
            self.tick.config(bg=box)
            if on:
                ph = _icon_photo('check', 11, C_CARD)
                if ph is not None:
                    self.tick.config(image=ph)
                    self.tick.image = ph
                else:
                    self.tick.config(text='✓', fg='#FFFFFF', font=('微软雅黑', 8))
            else:
                self.tick.config(image='', text='')
        except Exception:
            pass


def bind_recursive(w, seq, fn):
    try:
        w.bind(seq, fn)
    except Exception:
        pass
    try:
        kids = w.winfo_children()
    except Exception:
        return
    for ch in kids:
        bind_recursive(ch, seq, fn)


def bind_hover(w, on_enter, on_leave):
    def _enter(_e=None):
        try:
            on_enter(w)
        except Exception:
            pass

    def _leave(_e=None):
        try:
            x, y = w.winfo_pointerxy()
            c = w.winfo_containing(x, y)
            while c is not None:
                if c is w:
                    return
                c = c.master
            on_leave(w)
        except Exception:
            pass

    bind_recursive(w, '<Enter>', _enter)
    bind_recursive(w, '<Leave>', _leave)


def _bind_wheel(container, canvas):
    def _wheel(e):
        try:
            x, y = container.winfo_pointerxy()
            w = container.winfo_containing(x, y)
            while w is not None and w is not container:
                if str(w.winfo_class()) in ('Listbox', 'Text', 'Treeview', 'TCombobox'):
                    return
                w = w.master
            if w is None:
                return
            canvas.yview_scroll(-1 if getattr(e, 'delta', 0) > 0 else 1, 'units')
        except Exception:
            pass
    try:
        container.bind('<MouseWheel>', _wheel, add='+')
        canvas.bind('<MouseWheel>', _wheel, add='+')
        container.winfo_toplevel().bind_all('<MouseWheel>', _wheel, add='+')
    except Exception:
        pass


def scroll_area(parent, bg=None):
    bg = bg or C_BG
    wrap = tk.Frame(parent, bg=bg)
    canvas = tk.Canvas(wrap, bg=bg, highlightthickness=0, bd=0)
    vsb = ttk.Scrollbar(wrap, orient='vertical', command=canvas.yview,
                        style='Thin.Vertical.TScrollbar')
    canvas.configure(yscrollcommand=vsb.set)
    canvas.pack(side='left', fill='both', expand=True)
    gutter = tk.Frame(wrap, bg=bg, width=GUTTER)
    gutter.pack(side='right', fill='y', before=canvas)
    inner = tk.Frame(canvas, bg=bg)
    win = canvas.create_window((0, 0), window=inner, anchor='nw')
    state = {'w': None, 'h': None, 'sb': False}

    def _sync(_e=None):
        try:
            cw = max(canvas.winfo_width(), 1)
            ch = max(canvas.winfo_height(), 1)
            need = inner.winfo_reqheight()
            h = max(need, ch)
            if state['w'] != cw:
                state['w'] = cw
                canvas.itemconfig(win, width=cw)
            if state['h'] != h:
                state['h'] = h
                canvas.itemconfig(win, height=h)
            canvas.configure(scrollregion=(0, 0, cw, h))
            want = h > ch
            if want != state['sb']:
                state['sb'] = want
                if want:
                    gutter.pack_forget()
                    vsb.pack(side='right', fill='y', before=canvas)
                else:
                    vsb.pack_forget()
                    gutter.pack(side='right', fill='y', before=canvas)
                    canvas.yview_moveto(0)
        except Exception:
            pass

    inner.bind('<Configure>', _sync)
    canvas.bind('<Configure>', _sync)
    _bind_wheel(wrap, canvas)
    return wrap, inner, _sync


def tool_min_height(tool, path):
    hit = tool.get('_min_h')
    if hit:
        return hit
    h = 600
    try:
        src = None
        try:
            src = embedded_source(tool['key'])
        except Exception:
            src = None
        if src is None and path and os.path.isfile(path):
            with open(path, 'r', encoding='utf-8') as f:
                src = f.read()
        m = re.search(r'minsize\(\s*\d+\s*,\s*(\d+)\s*\)', src or '')
        if m:
            h = max(int(m.group(1)), 480)
    except Exception:
        pass
    tool['_min_h'] = h
    return h


class EmbedScroll(tk.Frame):
    """内嵌工具容器：装不下时自动给一条细滚动条，绝不压缩。"""

    def __init__(self, parent, bg=None):
        bg = bg or C_BG
        tk.Frame.__init__(self, parent, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self.vsb = ttk.Scrollbar(self, orient='vertical', command=self.canvas.yview,
                                 style='Thin.Vertical.TScrollbar')
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.canvas.pack(side='left', fill='both', expand=True)
        self.gutter = tk.Frame(self, bg=bg, width=GUTTER)
        self.gutter.pack(side='right', fill='y', before=self.canvas)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor='nw')
        self.scroll_shown = False
        self.min_height = 0
        self._last = None
        self._host = None
        self._fit_at = None
        self._fit_job = None
        self.inner.bind('<Configure>', self.sync)
        self.canvas.bind('<Configure>', self._on_resize)
        self.canvas.configure(yscrollcommand=self.vsb.set)
        _bind_wheel(self, self.canvas)

    def watch(self, host):
        self._host = host

    def _on_resize(self, _e=None):
        self.sync()
        ch = self.canvas.winfo_height()
        if self._host is None or ch <= 4:
            return
        if self._fit_at is not None and ch >= self._fit_at - 2:
            return
        if self._fit_job is not None:
            try:
                self.after_cancel(self._fit_job)
            except Exception:
                pass
        self._fit_job = self.after(140, self.autofit)

    def autofit(self, host=None, step=40, tries=10):
        host = host or self._host
        self._fit_job = None
        if host is None:
            return 0
        grew = 0
        for _ in range(tries):
            try:
                bad, _n = find_text_overlaps(host)
            except Exception:
                break
            if not bad:
                break
            base = max(int(self.min_height or 0), self.canvas.winfo_height())
            self.min_height = base + step
            grew += step
            self._last = None
            self.sync()
            try:
                self.update_idletasks()
                self.canvas.update_idletasks()
            except Exception:
                break
        self._fit_at = self.canvas.winfo_height()
        return grew

    def sync(self, _e=None):
        try:
            cw = max(self.canvas.winfo_width(), 1)
            ch = max(self.canvas.winfo_height(), 1)
            need = max(self.inner.winfo_reqheight(), int(self.min_height or 0))
            h = max(need, ch)
            if self._last != (cw, h):
                self._last = (cw, h)
                self.canvas.itemconfig(self._win, width=cw, height=h)
                self.canvas.configure(scrollregion=(0, 0, cw, h))
            want = need > ch + 2
            if want != self.scroll_shown:
                self.scroll_shown = want
                if want:
                    self.gutter.pack_forget()
                    self.vsb.pack(side='right', fill='y', before=self.canvas)
                else:
                    self.vsb.pack_forget()
                    self.gutter.pack(side='right', fill='y', before=self.canvas)
                    self.canvas.yview_moveto(0)
        except Exception:
            pass


# ================================================================== 矢量图标
ICON_OPS = {
    'home': [
        ('poly', [3.2, 11.2, 12, 3.6, 20.8, 11.2], False, 2.1),
        ('poly', [5.6, 10.6, 5.6, 20.2, 18.4, 20.2, 18.4, 10.6], False, 2.1),
        ('poly', [9.8, 20.2, 9.8, 14.8, 14.2, 14.8, 14.2, 20.2], False, 1.8),
    ],
    'hierarchy': [
        ('rect', 8.6, 2.6, 15.4, 8.0, 1.4, 1.9),
        ('rect', 2.6, 15.0, 9.4, 20.4, 1.4, 1.9),
        ('rect', 14.6, 15.0, 21.4, 20.4, 1.4, 1.9),
        ('line', 12, 8.0, 12, 11.6, 1.9),
        ('line', 6.0, 11.6, 18.0, 11.6, 1.9),
        ('line', 6.0, 11.6, 6.0, 15.0, 1.9),
        ('line', 18.0, 11.6, 18.0, 15.0, 1.9),
    ],
    'calculator': [
        ('rect', 4.6, 2.6, 19.4, 21.4, 2.4, 1.9),
        ('line', 4.6, 8.6, 19.4, 8.6, 1.6),
        ('line', 8.2, 5.6, 15.8, 5.6, 1.6),
        ('dot', 8.6, 13.0, 1.5),
        ('dot', 15.4, 13.0, 1.5),
        ('dot', 8.6, 17.6, 1.5),
        ('dot', 15.4, 17.6, 1.5),
    ],
    'funnel': [
        ('poly', [2.8, 3.8, 21.2, 3.8, 13.9, 12.4, 13.9, 20.5,
                  10.1, 20.5, 10.1, 12.4], True, 1.6),
    ],
    'sliders': [
        ('line', 4.0, 7.0, 20.0, 7.0, 1.9),
        ('line', 4.0, 12.0, 20.0, 12.0, 1.9),
        ('line', 4.0, 17.0, 20.0, 17.0, 1.9),
        ('dot', 9.0, 7.0, 2.6),
        ('dot', 15.0, 12.0, 2.6),
        ('dot', 11.0, 17.0, 2.6),
    ],
    'refresh': [
        ('arc', 4.2, 4.2, 19.8, 19.8, 35, 320, 2.0),
        ('poly', [15.2, 2.6, 21.0, 5.2, 16.2, 8.8], True, 1.2),
    ],
    'external': [
        ('poly', [12.4, 4.6, 19.8, 4.6, 19.8, 11.8], False, 1.9),
        ('line', 11.0, 13.2, 19.2, 5.0, 1.9),
        ('poly', [8.4, 6.8, 4.2, 6.8, 4.2, 19.8, 17.2, 19.8, 17.2, 15.6], False, 1.9),
    ],
    'info': [
        ('ellipse', 3.6, 3.6, 20.4, 20.4, 1.8),
        ('dot', 12.0, 8.0, 1.25),
        ('line', 12.0, 11.2, 12.0, 16.8, 1.9),
    ],
    'folder': [
        ('poly', [3.2, 19.4, 3.2, 5.4, 9.6, 5.4, 11.6, 8.4,
                  20.8, 8.4, 20.8, 19.4, 3.2, 19.4], True, 1.6),
    ],
    'check': [
        ('poly', [5.0, 12.6, 9.8, 17.4, 19.0, 6.6], False, 2.4),
    ],
    'ring': [
        ('ellipse', 3.0, 3.0, 21.0, 21.0, 2.0),
    ],
    'radio_on': [
        ('ellipse', 3.0, 3.0, 21.0, 21.0, 2.0),
        ('dot', 12.0, 12.0, 4.2),
    ],
    'play': [
        ('poly', [8.6, 5.6, 18.8, 12.0, 8.6, 18.4], True, 1.2),
    ],
    'spark': [
        ('poly', [12, 2.8, 13.9, 10.1, 21.2, 12.0, 13.9, 13.9,
                  12, 21.2, 10.1, 13.9, 2.8, 12.0, 10.1, 10.1], True, 1.2),
    ],
}

_ICON_CACHE = {}


def _render_icon_pil(name, size, color):
    from PIL import Image, ImageDraw, ImageTk
    ss = max(size * 8, 48)
    img = Image.new('RGBA', (ss, ss), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    k = ss / 24.0
    P = lambda v: v * k
    W = lambda w: max(1, int(round(w * k)))
    for op in ICON_OPS[name]:
        t = op[0]
        if t == 'line':
            _, x1, y1, x2, y2, w = op
            wd = W(w)
            d.line([P(x1), P(y1), P(x2), P(y2)], fill=color, width=wd)
            r = wd / 2.0
            for cx, cy in ((x1, y1), (x2, y2)):
                d.ellipse([P(cx) - r, P(cy) - r, P(cx) + r, P(cy) + r], fill=color)
        elif t == 'poly':
            _, pts, closed, w = op
            xy = [(P(pts[i]), P(pts[i + 1])) for i in range(0, len(pts), 2)]
            if closed:
                d.polygon(xy, fill=color)
            else:
                wd = W(w)
                d.line(xy, fill=color, width=wd, joint='curve')
                r = wd / 2.0
                for cx, cy in (xy[0], xy[-1]):
                    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=color)
        elif t == 'rect':
            _, x0, y0, x1, y1, rad, w = op
            d.rounded_rectangle([P(x0), P(y0), P(x1), P(y1)], radius=rad * k,
                                outline=color, width=W(w))
        elif t == 'ellipse':
            _, x0, y0, x1, y1, w = op
            d.ellipse([P(x0), P(y0), P(x1), P(y1)], outline=color, width=W(w))
        elif t == 'dot':
            _, cx, cy, r = op
            d.ellipse([P(cx - r), P(cy - r), P(cx + r), P(cy + r)], fill=color)
        elif t == 'arc':
            _, x0, y0, x1, y1, a0, a1, w = op
            d.arc([P(x0), P(y0), P(x1), P(y1)], a0, a1, fill=color, width=W(w))
    return ImageTk.PhotoImage(img.resize((size, size), Image.LANCZOS))


def _draw_icon_canvas(cv, name, size, color):
    ops = ICON_OPS.get(name)
    if not ops:
        return
    k = size / 24.0
    P = lambda v: v * k
    W = lambda w: max(1.0, w * k)
    for op in ops:
        t = op[0]
        try:
            if t == 'line':
                _, x1, y1, x2, y2, w = op
                cv.create_line(P(x1), P(y1), P(x2), P(y2), fill=color,
                               width=W(w), capstyle='round')
            elif t == 'poly':
                _, pts, closed, w = op
                xy = [P(v) for v in pts]
                if closed:
                    cv.create_polygon(xy, fill=color, outline=color)
                else:
                    cv.create_line(xy, fill=color, width=W(w), capstyle='round',
                                   joinstyle='round')
            elif t == 'rect':
                _, x0, y0, x1, y1, rad, w = op
                cv.create_rectangle(P(x0), P(y0), P(x1), P(y1), outline=color,
                                    width=W(w), fill='')
            elif t == 'ellipse':
                _, x0, y0, x1, y1, w = op
                cv.create_oval(P(x0), P(y0), P(x1), P(y1), outline=color, width=W(w))
            elif t == 'dot':
                _, cx, cy, r = op
                cv.create_oval(P(cx - r), P(cy - r), P(cx + r), P(cy + r),
                               fill=color, outline=color)
            elif t == 'arc':
                _, x0, y0, x1, y1, a0, a1, w = op
                cv.create_arc(P(x0), P(y0), P(x1), P(y1), start=a0, extent=a1 - a0,
                              style='arc', outline=color, width=W(w))
        except Exception:
            pass


def _icon_photo(name, size, color):
    key = (name, size, color)
    if key in _ICON_CACHE:
        return _ICON_CACHE[key]
    ph = None
    if name in ICON_OPS:
        try:
            ph = _render_icon_pil(name, size, color)
        except Exception:
            ph = None
    _ICON_CACHE[key] = ph
    return ph


def icon_label(parent, name, size=18, color=C_PRIMARY, bg=None):
    try:
        if bg is None:
            bg = parent.cget('bg')
    except Exception:
        bg = C_CARD
    ph = _icon_photo(name, size, color)
    if ph is not None:
        lb = tk.Label(parent, image=ph, bg=bg, bd=0, highlightthickness=0, borderwidth=0)
        lb.image = ph
        return lb
    cv = tk.Canvas(parent, width=size, height=size, bg=bg, highlightthickness=0, bd=0)
    _draw_icon_canvas(cv, name, size, color)
    return cv


def icon_tile(parent, name, size=22, color=C_PRIMARY, tint=None, box=None, radius=None):
    tint = tint or _tint_of(color)
    box = box or (size + 16)
    if radius is None:
        radius = max(6, int(round(box * 0.3)))
    back = _parent_bg(parent)
    c = tk.Canvas(parent, width=box, height=box, bg=back, highlightthickness=0, bd=0)
    c._tile_img = _rounded_photo(box, box, radius, tint, None, 1, back)
    c.create_image(0, 0, anchor='nw', image=c._tile_img)
    ph = _icon_photo(name, size, color)
    if ph is not None:
        c._icon_img = ph
        c.create_image(box // 2, box // 2, anchor='center', image=ph)
    else:
        sub = tk.Canvas(c, width=size, height=size, bg=tint, highlightthickness=0, bd=0)
        _draw_icon_canvas(sub, name, size, color)
        sub.place(relx=0.5, rely=0.5, anchor='center')
    return c


def _theme_preview(parent, dark, selected, w=136, h=84):
    p = DARK if dark else LIGHT
    back = _parent_bg(parent)
    c = tk.Canvas(parent, width=w, height=h, bg=back, highlightthickness=0, bd=0,
                  cursor='hand2')
    c._bg = _rounded_photo(w, h, 11, p['card'],
                           p['primary'] if selected else p['border'], 2 if selected else 1,
                           back)
    c.create_image(0, 0, anchor='nw', image=c._bg)
    for key, (x, y, bw, bh, rad, col) in {
            'a': (16, 15, 48, 9, 5, p['primary']),
            'b': (16, 36, 74, 7, 4, p['soft2']),
            'c': (16, 51, 96, 7, 4, p['soft2']),
            'd': (16, 66, 52, 12, 6, p['soft'])}.items():
        img = _rounded_photo(bw, bh, rad, col, None, 1, p['card'])
        c.__dict__['_p' + key] = img
        c.create_image(x, y, anchor='nw', image=img)
    return c


def _hover_fill(b, normal, hot, fg=None, hot_fg=None):
    def _on(_e=None):
        try:
            if str(b['state']) != 'disabled':
                b.config(bg=hot)
                if hot_fg:
                    b.config(fg=hot_fg)
        except Exception:
            pass

    def _off(_e=None):
        try:
            if str(b['state']) != 'disabled':
                b.config(bg=normal)
                if fg:
                    b.config(fg=fg)
        except Exception:
            pass
    try:
        b.bind('<Enter>', _on, add='+')
        b.bind('<Leave>', _off, add='+')
    except Exception:
        pass


# ═══════════════════════════════════════════════════════════════════════════
# 【第 1/4 批到此结束】
# 第 2/4 批从 `# ================================================================== 视觉统一引擎`
# 开始，包含：视觉统一引擎 + 版面归一 + ttk 主题 + 图标生成 + MultiSelectDropdown
# + 按供应商导出相关函数。
# ═══════════════════════════════════════════════════════════════════════════
# ================================================================== 视觉统一引擎
def _alias_table():
    return {
        '#F8FAFC': C_SOFT, '#F1F5F9': C_SOFT2, '#EEF2F7': C_SOFT2, '#F3F6FA': C_SOFT,
        '#FBFDFF': C_CARD if is_dark() else '#F8FBFE',
        '#E2E8F0': C_BORDER, '#CBD5E1': C_LINE,
        '#0F172A': C_TEXT, '#1E293B': C_TEXT2, '#334155': C_TEXT2,
        '#475569': C_MUTED, '#94A3B8': C_HINT,
        '#0284C7': C_PRIMARY, '#0369A1': C_PRIM_HI, '#0EA5E9': C_PRIMARY,
        '#EFF6FF': _tint_of('#2563EB'), '#BFDBFE': C_SEL,
    }


COLOR_ALIAS = _alias_table()
FONT_FAMILY_ALIAS = {'Tahoma': '微软雅黑', 'Segoe UI': '微软雅黑', 'SimSun': '微软雅黑',
                     '宋体': '微软雅黑', 'SimHei': '微软雅黑', '黑体': '微软雅黑',
                     'Microsoft Sans Serif': '微软雅黑'}

_OPT_KEYS = ('bg', 'fg', 'activebackground', 'activeforeground', 'highlightbackground',
             'highlightcolor', 'selectbackground', 'selectforeground', 'disabledforeground',
             'insertbackground', 'readonlybackground', 'troughcolor')

_EMOJI_RE = re.compile('[\U0001F000-\U0001FAFF\uFE0F\u25B6\u23F0-\u23FF]')


def _clean_text(w):
    try:
        txt = str(w.cget('text'))
    except Exception:
        return
    if not txt or not _EMOJI_RE.search(txt):
        return
    new = _EMOJI_RE.sub('', txt)
    new = re.sub(r'\s{2,}', ' ', new).strip()
    if new:
        try:
            w.config(text=new)
        except Exception:
            pass


def _lum(hexv):
    r, g, b = _hex2rgb(hexv)
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255.0


def _sat(hexv):
    r, g, b = _hex2rgb(hexv)
    return max(r, g, b) - min(r, g, b)


def _map_color(v):
    if not isinstance(v, str):
        return None
    s = v.strip()
    if not s.startswith('#'):
        return None
    s = s.upper()
    if len(s) == 4:
        s = '#' + ''.join(c * 2 for c in s[1:])
    if len(s) != 7:
        return None
    alias = COLOR_ALIAS.get(s)
    if alias:
        return alias
    if not is_dark():
        return None
    L = _lum(s)
    if L <= 0.28:
        return C_TEXT
    if _sat(s) > 60:
        return None
    if L >= 0.88:
        return C_CARD
    if L >= 0.74:
        return C_SOFT
    if L >= 0.56:
        return C_SOFT2
    if L <= 0.50:
        return C_TEXT2
    return None


_NAMED_COLORS = {
    'white': '#FFFFFF', 'black': '#000000', 'gray': '#808080', 'grey': '#808080',
    'lightgray': '#D3D3D3', 'lightgrey': '#D3D3D3', 'darkgray': '#A9A9A9',
    'systembuttonface': '#F0F0F0', 'systemwindow': '#FFFFFF', 'systemwindowframe': '#FFFFFF',
    'systembuttontext': '#000000', 'systemwindowtext': '#000000',
    'systemhighlight': '#0078D7', 'systemhighlighttext': '#FFFFFF',
    'system3dface': '#F0F0F0', 'system3dlight': '#FFFFFF', 'system3ddark': '#A0A0A0',
}


def _named_to_hex(v):
    return _NAMED_COLORS.get(str(v).strip().lower().replace(' ', ''))


def _parse_font(v):
    if isinstance(v, (tuple, list)):
        parts = [str(x) for x in v]
    else:
        s = str(v).strip().lstrip('@')
        m = re.match(r'^\{([^}]*)\}\s*(.*)$', s) or re.match(r'^(\S+)\s*(.*)$', s)
        if not m:
            return None
        parts = [m.group(1)] + m.group(2).split()
    if not parts:
        return None
    fam, size, styles = parts[0], None, []
    for p in parts[1:]:
        if re.fullmatch(r'-?\d+', p):
            size = int(p)
        else:
            styles.append(p)
    return fam, size, styles


def _norm_font(w):
    parsed = _parse_font(w.cget('font'))
    if not parsed:
        return
    fam, size, styles = parsed
    new = FONT_FAMILY_ALIAS.get(fam)
    if not new or new == fam:
        return
    w.config(font=tuple([new] + ([size] if size else []) + styles))


def _is_light(hexv):
    try:
        s = str(hexv).strip().upper().lstrip('#')
        if len(s) == 3:
            s = ''.join(c * 2 for c in s)
        r, g, b = int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
        return (0.299 * r + 0.587 * g + 0.114 * b) >= 205
    except Exception:
        return True


def _map_opts(w):
    # 底色是实心强调色时，前景必须走 C_ON_ACCENT——白字压在蓝/绿按钮或徽标上，
    # 若按「浅色面翻深色」处理会变成近黑色，字直接糊在底里。
    try:
        _b = str(w.cget('bg')).upper()
        on_accent = _sat(_b) > 40 or _b in (C_PRIMARY.upper(), C_PRIM_HI.upper())
    except Exception:
        on_accent = False
    for k in _OPT_KEYS:
        try:
            cur = w.cget(k)
        except Exception:
            continue
        new = _map_color(cur)
        if new is None:
            named = _named_to_hex(cur)
            if named:
                new = _map_color(named)
        if (on_accent and k in ('fg', 'activeforeground', 'disabledforeground')
                and _is_light(cur) and new and not _is_light(new)):
            new = C_ON_ACCENT
        if new and str(cur).upper() != str(new).upper():
            try:
                w.config(**{k: new})
            except Exception:
                pass


def _style_button(w):
    try:
        bg = str(w.cget('bg')).upper()
    except Exception:
        bg = '#FFFFFF'
    mapped = COLOR_ALIAS.get(bg, bg)
    solid = (not _is_light(bg)) or mapped in (C_PRIMARY, C_PRIM_HI) or _sat(bg) > 60
    try:
        if solid:
            w.config(bg=C_PRIMARY, fg=C_ON_ACCENT, activebackground=C_PRIM_HI,
                     activeforeground=C_ON_ACCENT, disabledforeground=C_HINT,
                     relief='flat', bd=0, highlightthickness=0, cursor='hand2')
            _hover_fill(w, C_PRIMARY, C_PRIM_HI, C_ON_ACCENT, C_ON_ACCENT)
        else:
            w.config(bg=C_CARD, fg=C_TEXT2, activebackground=C_SOFT,
                     activeforeground=C_TEXT, relief='flat', bd=0,
                     highlightbackground=C_BORDER, highlightthickness=1, cursor='hand2')
            _hover_fill(w, C_CARD, C_SOFT)
    except Exception:
        pass


def unify_widget_tree(widget):
    """遍历内嵌工具的控件树，只改外观（颜色 / 字体 / 按钮形态），不碰任何逻辑。"""
    n = 0
    stack = [widget]
    while stack:
        w = stack.pop()
        try:
            stack.extend(w.winfo_children())
        except Exception:
            pass
        try:
            cls = w.winfo_class()
        except Exception:
            continue
        try:
            if cls in ('Frame', 'Labelframe', 'Toplevel', 'Canvas'):
                _map_opts(w)
            elif cls in ('Label', 'Message'):
                _map_opts(w)
                _norm_font(w)
                _clean_text(w)
            elif cls == 'Button':
                _style_button(w)
                _norm_font(w)
                _clean_text(w)
            elif cls == 'Entry':
                _map_opts(w)
                w.config(bg=C_CARD, fg=C_TEXT2, relief='flat', bd=0, highlightthickness=1,
                         highlightbackground=C_BORDER, highlightcolor=C_PRIMARY,
                         insertbackground=C_TEXT, readonlybackground=C_SOFT)
                _norm_font(w)
            elif cls == 'Listbox':
                w.config(bg=C_SOFT, fg=C_TEXT2, relief='flat', bd=0, highlightthickness=0,
                         selectbackground=C_SEL, selectforeground=C_TEXT, activestyle='none')
                _norm_font(w)
            elif cls in ('Checkbutton', 'Radiobutton'):
                _map_opts(w)
                w.config(selectcolor=C_CARD, activebackground=C_CARD, bd=0,
                         highlightthickness=0, cursor='hand2')
                _norm_font(w)
            elif cls == 'Text':
                _map_opts(w)
                _norm_font(w)
        except Exception:
            pass
        n += 1
    return n


_NUM_HEAD = re.compile(r'^(\d{1,2})\s*[\.、]\s*(\S.*)$')


MAIN_BTN_SIZE = (176, 44)


def _strip_btn_deco(t):
    t = _EMOJI_RE.sub('', str(t or ''))
    return re.sub(r'\s{2,}', ' ', t).strip()


def _is_main_action_btn(w):
    try:
        return w.winfo_class() == 'Button' and '开始' in str(w.cget('text'))
    except Exception:
        return False


def _mirror_btn(src, dst, delay=300):
    """把原按钮的 text / state 变化镜像到替代它的圆角按钮上。"""
    try:
        if not src.winfo_exists() or not dst.winfo_exists():
            return
        st = str(src.cget('state'))
        if st != getattr(dst, '_mir_state', None):
            dst._mir_state = st
            dst.configure(state=st)
        tx = _strip_btn_deco(src.cget('text'))
        if tx != getattr(dst, '_mir_text', None):
            dst._mir_text = tx
            dst.configure(text=tx)
    except Exception:
        return
    try:
        src.after(delay, lambda: _mirror_btn(src, dst, delay))
    except Exception:
        pass


def unify_primary_buttons(host, size=None):
    """把内嵌工具底部的「开始…」主按钮换成外壳的圆角按钮，并钉成同一尺寸。"""
    size = size or MAIN_BTN_SIZE
    n = 0
    stack = [host]
    while stack:
        w = stack.pop()
        try:
            stack.extend(w.winfo_children())
        except Exception:
            pass
        try:
            if not _is_main_action_btn(w) or getattr(w, '_main_btn_done', False):
                continue
            info = dict(w.pack_info())
            parent = w.master
            new = RButton(parent, text=_strip_btn_deco(w.cget('text')),
                          command=w.invoke, kind='primary', icon='play',
                          radius=10, width=size[0], height=size[1],
                          align='center', font=('微软雅黑', 10, 'bold'))
            w._main_btn_done = True
            w.pack_forget()
            kw = {}
            for k in ('side', 'padx', 'pady', 'anchor'):
                if k in info:
                    kw[k] = info[k]
            kw.setdefault('side', 'right')
            new.pack(**kw)
            try:
                if str(w.cget('state')) == 'disabled':
                    new.configure(state='disabled')
            except Exception:
                pass
            _mirror_btn(w, new)
            n += 1
        except Exception:
            continue
    return n


# ============================================================ v1.6 版面归一
DOCK_H = 96
DOCK_PADY = 8
DOCK_GAP = 16
DOCK_SLACK = 4
BAR_THICK = 8
BOX_MIN_W = 1000
CARD_INSET = 16
PAGE_PAD = 14
GUTTER = 12

_DOCK_BOX = {'h': 0, 'docks': []}


def _dock_register(dock):
    try:
        if dock is not None and dock not in _DOCK_BOX['docks']:
            _DOCK_BOX['docks'].append(dock)
    except Exception:
        pass


def _dock_apply(h=None):
    h = max(int(h or _DOCK_BOX['h']), 1)
    n = 0
    for d in list(_DOCK_BOX['docks']):
        try:
            if not d.winfo_exists():
                _DOCK_BOX['docks'].remove(d)
                continue
            d.pack_propagate(False)
            d.configure(height=h)
            n += 1
        except Exception:
            pass
    return n


def _dock_need(inner):
    h = 0
    try:
        for k in inner.pack_slaves():
            a, b = _pad_pair(k.pack_info().get('pady', 0))
            h += max(int(k.winfo_reqheight()), 1) + a + b
    except Exception:
        pass
    return h


def _walk(widget, maxdepth=None):
    stack = [(widget, 0)]
    while stack:
        w, d = stack.pop()
        yield w
        if maxdepth is not None and d >= maxdepth:
            continue
        try:
            stack.extend((c, d + 1) for c in w.winfo_children())
        except Exception:
            pass


def _label_text(w):
    try:
        return str(w.cget('text') or '')
    except Exception:
        return ''


def _pad_pair(v):
    if isinstance(v, (tuple, list)):
        try:
            return int(float(v[0])), int(float(v[1]))
        except Exception:
            return 0, 0
    parts = str(v or 0).replace(',', ' ').split()
    if not parts:
        return 0, 0
    if len(parts) >= 2:
        try:
            return int(float(parts[0])), int(float(parts[1]))
        except Exception:
            return 0, 0
    try:
        a = int(float(parts[0]))
    except Exception:
        a = 0
    return a, a


def _nudge(w, left, right):
    try:
        if w is None or w.winfo_manager() != 'pack':
            return False
        pl, pr = _pad_pair(w.pack_info().get('padx', 0))
        l = w.winfo_rootx()
        r = l + w.winfo_width()
        nl = max(0, pl + (left - l))
        nr = max(0, pr + (r - right))
        if (nl, nr) == (pl, pr):
            return False
        w.pack_configure(padx=(nl, nr))
        return True
    except Exception:
        return False


def _content_children(w, min_h=200):
    out = []
    try:
        for k in w.winfo_children():
            if not isinstance(k, (tk.Frame, tk.Canvas)):
                continue
            if k.winfo_manager() not in ('pack', 'canvas', 'grid'):
                continue
            if k.winfo_width() < 700 or k.winfo_height() < min_h:
                continue
            if k.winfo_manager() == 'pack':
                try:
                    if str(k.pack_info().get('side')) == 'bottom':
                        continue
                except Exception:
                    pass
            out.append(k)
    except Exception:
        pass
    return out


def _find_card_container(host):
    node = host
    for _ in range(8):
        kids = _content_children(node, min_h=40)
        if len(kids) >= 2:
            break
        tall = [k for k in kids if k.winfo_height() >= 200]
        if len(tall) != 1:
            break
        node = tall[0]
    return node if node is not host else None


def _find_ref_head(host):
    p = host
    for _ in range(7):
        try:
            p = p.master
        except Exception:
            return None
        if p is None:
            return None
        try:
            cands = [c for c in p.winfo_children()
                     if isinstance(c, tk.Frame) and c.winfo_manager() == 'pack'
                     and c.winfo_width() >= 1000
                     and c.winfo_rooty() < host.winfo_rooty() - 8]
        except Exception:
            continue
        if cands:
            cands.sort(key=lambda c: c.winfo_rooty())
            return cands[0]
    return None


def _ref_box(host):
    head = _find_ref_head(host)
    if head is None:
        return None
    try:
        l = head.winfo_rootx()
        return l, l + head.winfo_width()
    except Exception:
        return None


def mark_legend(host):
    box = _find_legend(host)
    if box is None:
        return 0
    n = 0
    for sw in box.winfo_children():
        if isinstance(sw, tk.Label) and not _label_text(sw).strip():
            sw._v16_no_map = True
            sw._v16_data_bg = str(sw.cget('bg'))
            n += 1
    return n


def _find_legend(host):
    for w in _walk(host):
        if isinstance(w, tk.Label) and '图例' in _label_text(w):
            return w.master
    return None


def restyle_legend(host):
    box = _find_legend(host)
    if box is None:
        return 0
    try:
        box.config(bg=C_CARD, highlightthickness=0, highlightbackground=C_CARD,
                   relief='flat', bd=0)
        box.pack_configure(fill='x', pady=(0, 4))
    except Exception:
        pass
    n = 0
    for sw in box.winfo_children():
        if not isinstance(sw, tk.Label):
            continue
        txt = _label_text(sw).strip()
        try:
            if not txt:
                sw.config(relief='flat', bd=0, highlightthickness=1,
                          highlightbackground=C_LINE, highlightcolor=C_LINE,
                          width=2, height=1, padx=0, pady=4, font=F_TINY,
                          bg=getattr(sw, '_v16_data_bg', None) or sw.cget('bg'))
            elif '图例' in txt:
                clean = txt.rstrip('：:')
                if clean != str(sw.cget('text')):
                    sw.config(text=clean)
                sw.config(bg=C_CARD, fg=C_TEXT2, font=('微软雅黑', 9, 'bold'))
            else:
                sw.config(bg=C_CARD, fg=C_MUTED, font=F_SMALL)
        except Exception:
            continue
        n += 1
    return n


_FILE_BTN_HINT = ('浏览', '打开', '添加')

_v16_btn_diag = []


def _btn_icon_for(text):
    t = str(text or '')
    if '更改' in t:
        return None
    for k in _FILE_BTN_HINT:
        if k in t:
            return 'folder'
    return None


def _text_w(text, font):
    try:
        import tkinter.font as tkfont
        return tkfont.Font(font=font).measure(text)
    except Exception:
        return len(text) * 9


def unify_tool_buttons(host, padx=13):
    """把工具自带的直角按钮换成外壳的圆角按钮。"""
    try:
        host.update_idletasks()
    except Exception:
        pass
    n = 0
    for w in list(_walk(host)):
        try:
            if w.winfo_class() != 'Button' or getattr(w, '_v16_btn_done', False):
                continue
            if _is_main_action_btn(w) or getattr(w, '_main_btn_done', False):
                continue
            text = _strip_btn_deco(w.cget('text'))
            if not text:
                continue
            icon = _btn_icon_for(text)
            try:
                ow = int(w.winfo_reqwidth())
            except Exception:
                ow = 0
            if ow <= 0:
                ow = _text_w(text, F_SMALL) + (21 if icon else 0) + padx * 2
            mgr = w.winfo_manager()
            parent = w.master
            info = dict(w.pack_info()) if mgr == 'pack' else (
                dict(w.grid_info()) if mgr == 'grid' else (
                    dict(w.place_info()) if mgr == 'place' else {}))
            nxt = None
            if mgr == 'pack':
                order = parent.pack_slaves()
                try:
                    i = order.index(w)
                except ValueError:
                    i = -1
                if 0 <= i < len(order) - 1:
                    nxt = order[i + 1]
            w._v16_btn_done = True
            new = RButton(parent, text=text, command=w.invoke, kind='sub',
                          padx=padx, icon=icon)
            new._v16_ow = ow
            new._v16_text = text
            new._v16_icon = icon
            new._v16_padx = padx
            if mgr == 'pack':
                w.pack_forget()
                kw = {'side': info.get('side', 'top')}
                for k in ('padx', 'pady', 'anchor', 'ipadx', 'ipady', 'fill', 'expand'):
                    if k in info:
                        kw[k] = info[k]
                if nxt is not None:
                    kw['before'] = nxt
                new.pack(**kw)
            elif mgr == 'grid':
                w.grid_remove()
                new.grid(row=info.get('row', 0), column=info.get('column', 0),
                         sticky=info.get('sticky', ''),
                         padx=info.get('padx', 0), pady=info.get('pady', 0))
            else:
                new.place(**{k: info[k] for k in ('x', 'y', 'width', 'height')
                             if k in info})
                w.place_forget()
            n += 1
        except Exception:
            continue
    return n


def _btn_shrink_to_orig(btn):
    tw = _text_w(btn._v16_text, F_SMALL) + (21 if btn._v16_icon else 0)
    btn._padx = max(6, min(btn._v16_padx, (btn._v16_ow - tw) // 2))
    try:
        tk.Canvas.config(btn, width=btn._measure()[0])
        btn.update_idletasks()
    except Exception:
        pass
    btn._paint()


def fit_tool_buttons(host):
    squeezed = set()
    for w in _walk(host):
        if getattr(w, '_v16_ow', None) is None:
            continue
        try:
            p = w.master
            if int(p.winfo_width()) <= 1:
                continue
            if w.winfo_width() < w._measure()[0]:
                squeezed.add(id(p))
        except Exception:
            continue
    if not squeezed:
        return 0
    n = 0
    for w in _walk(host):
        if getattr(w, '_v16_ow', None) is None:
            continue
        try:
            if id(w.master) in squeezed:
                _btn_shrink_to_orig(w)
                n += 1
        except Exception:
            continue
    if n:
        _v16_btn_diag.append('fit: %d 个按钮所在行放不下标准宽，已退回原宽' % n)
    return n


def _kin_block(a, b, stop, max_h=240):
    chain = []
    p = a.master
    while p is not None and p is not stop:
        chain.append(p)
        p = p.master
    ids = set(id(x) for x in chain)
    p = b.master
    while p is not None and p is not stop:
        if id(p) in ids:
            try:
                return int(p.winfo_height()) <= max_h
            except Exception:
                return False
        p = p.master
    return False


def _col_groups(host):
    """★ v2.2：把按钮聚成「一列一列」：右边缘齐平 + 上下紧挨着 + 属于同一小块。"""
    items = []
    for w in _walk(host):
        try:
            if not hasattr(w, '_v16_text') or not w.winfo_ismapped():
                continue
            info = dict(w.pack_info())
            items.append((w, int(w.winfo_rootx()), int(w.winfo_rooty()),
                          int(w.winfo_width()), int(w.winfo_height()),
                          str(info.get('fill', 'none'))))
        except Exception:
            continue
    if not items:
        return []
    items.sort(key=lambda t: (t[1] + t[3], t[2]))
    bands = []
    run = [items[0]]
    for it in items[1:]:
        prev = run[-1]
        if abs((prev[1] + prev[3]) - (it[1] + it[3])) <= 18:
            run.append(it)
        else:
            if len(run) > 1:
                bands.append(run)
            run = [it]
    if len(run) > 1:
        bands.append(run)
    out = []
    for band in bands:
        sub = [band[0]]
        for it in band[1:]:
            prev = sub[-1]
            gap = abs(it[2] - prev[2])
            ok_gap = gap <= int(max(prev[4], it[4], 20) * 1.5)
            if ok_gap and _kin_block(prev[0], it[0], host):
                sub.append(it)
            else:
                if len(sub) > 1:
                    sub.sort(key=lambda t: t[2])
                    out.append(sub)
                sub = [it]
        if len(sub) > 1:
            sub.sort(key=lambda t: t[2])
            out.append(sub)
    return out


def _btn_set_width(btn, target):
    try:
        tw = int(btn._measure()[0]) - 2 * int(getattr(btn, '_padx', 13))
        if tw <= 0:
            return False
        padx = int(round((target - tw) / 2.0))
        if padx < 5 or padx > 40:
            return False
        btn._padx = padx
        tk.Canvas.config(btn, width=int(btn._measure()[0]))
        btn.update_idletasks()
        btn._paint()
        return True
    except Exception:
        return False


def align_btn_columns(host):
    n = 0
    for run in _col_groups(host):
        if len(set(it[2] for it in run)) < 2:
            continue
        widths = [it[3] for it in run]
        if len(set(widths)) == 1:
            continue
        base = None
        for it in run:
            if it[5] not in ('none', ''):
                base = it[3]
                break
        if base is None:
            base = max(widths)
        for it in run:
            if it[3] == base or it[5] not in ('none', ''):
                continue
            if _btn_set_width(it[0], base):
                n += 1
    if n:
        _v16_btn_diag.append('列宽: %d 个按钮对齐到所在列的统一宽度' % n)
    return n


def absorb_tool_scroll(app):
    cv = getattr(app, 'main_canvas', None)
    inner = getattr(app, 'main_frame', None)
    if cv is None or inner is None:
        return 0
    try:
        app.update_idletasks()
    except Exception:
        pass
    try:
        need = max(int(inner.winfo_reqheight()), 1)
        sb = getattr(app, '_vsb', None)
        if sb is not None:
            sb.pack_forget()
        app._vsb_visible = True
        cv.configure(height=need)
        win = getattr(app, '_main_win', None)
        if win is not None:
            cv.itemconfig(win, height=need)
        cv.configure(scrollregion=(0, 0, max(cv.winfo_width(), 1), need))
        return 1
    except Exception:
        return 0


def align_tool_boxes(host, ref=None):
    """卡片 / 整行 / 操作栏的左右边界，全部向页头卡片看齐。"""
    if ref is None:
        return {'skip': 'no-ref'}
    ref = _ref_box(host) or ref
    L, R = ref
    L2, R2 = L + CARD_INSET, R - CARD_INSET
    done = {'box': 0, 'cards': 0, 'rows': 0, 'ref': ref, 'kids': 0}
    try:
        host.update_idletasks()
    except Exception:
        pass

    cont = _find_card_container(host)
    done['cont'] = ('%s@%s' % (cont.winfo_class(), cont.winfo_rootx())
                    if cont is not None else 'none')
    cards = []
    if cont is not None:
        if _nudge(cont, L, R):
            done['box'] += 1
        try:
            cards = [c for c in cont.winfo_children()
                     if isinstance(c, (tk.Frame, tk.Canvas))
                     and c.winfo_manager() == 'pack'
                     and c.winfo_width() >= BOX_MIN_W]
        except Exception:
            cards = []
        try:
            done['cont_lr'] = (cont.winfo_rootx(),
                               cont.winfo_rootx() + cont.winfo_width())
        except Exception:
            pass
    done['kids'] = len(cards)
    for c in cards:
        if _nudge(c, L, R):
            done['cards'] += 1
    if cards:
        try:
            host.update_idletasks()
        except Exception:
            pass
        try:
            xs = [(c.winfo_rootx(), c.winfo_rootx() + c.winfo_width())
                  for c in cards if c.winfo_width() > 1]
            if xs:
                done['card_lr'] = (min(x for x, _ in xs), max(x2 for _, x2 in xs))
        except Exception:
            pass
    for c in cards:
        for r in list(_walk(c, maxdepth=5)):
            if r is c or not isinstance(r, (tk.Frame, tk.Canvas)):
                continue
            try:
                if r.winfo_manager() != 'pack' or r.winfo_width() < BOX_MIN_W:
                    continue
            except Exception:
                continue
            if _nudge(r, L2, R2):
                done['rows'] += 1
    return done


def measure_page_align(page):
    if page is None:
        return None
    rows = []
    for w in _walk(page):
        if w is page or not isinstance(w, Card):
            continue
        try:
            ww = w.winfo_width()
            if ww < 200:
                continue
            rows.append((w.winfo_rooty(), w.winfo_rootx(), ww))
        except Exception:
            continue
    if len(rows) < 2:
        return None
    rows.sort()
    hy, hl, hw = rows[0]
    hr = hl + hw
    bands = []
    for y, x, w in rows[1:]:
        if y <= hy:
            continue
        if bands and y - bands[-1][0] <= 6:
            b = bands[-1]
            bands[-1] = (b[0], min(b[1], x), max(b[2], x + w))
        else:
            bands.append((y, x, x + w))
    if not bands:
        return None
    lo = min(x for _, x, _ in bands)
    hi = max(x2 for _, _, x2 in bands)
    return hl, hr, lo, hi, lo - hl, hr - hi


def unify_bottom_dock(host, ref=None):
    """底部操作栏归一：卡片高度 / 内容内边距 / 进度条宽高 / 百分比标签 / 按钮间距。"""
    prog = None
    for w in _walk(host, maxdepth=6):
        try:
            if w.winfo_class() == 'TProgressbar':
                prog = w
                break
        except Exception:
            continue
    if prog is None:
        return {}
    try:
        inner = prog.master
        di = inner.master
        dock = di.master
    except Exception:
        return {}
    out = {}
    L2 = R2 = None
    if ref is not None:
        L2, R2 = ref[0] + CARD_INSET, ref[1] - CARD_INSET
    try:
        di.pack_configure(fill='both', expand=True, pady=DOCK_PADY)
    except Exception:
        pass
    _dock_register(dock)
    try:
        btn = None
        for k in di.pack_slaves():
            if k is inner or k.winfo_class() != 'Canvas':
                continue
            if k.winfo_width() >= 120:
                btn = k
                break
        if btn is not None:
            btn.pack_configure(side='right', padx=0, pady=0)
        inner.pack_configure(fill='both', expand=True, pady=0, padx=(0, DOCK_GAP))
    except Exception:
        pass
    legend = _find_legend(dock)
    if legend is not None:
        try:
            legend.pack_configure(fill='x', pady=(0, 4))
        except Exception:
            pass
    try:
        for k in inner.pack_slaves():
            if k is prog or k is legend:
                continue
            try:
                k.pack_configure(fill='x', pady=0)
            except Exception:
                pass
            for lb in k.winfo_children():
                if not isinstance(lb, tk.Label):
                    continue
                t = _label_text(lb).strip()
                try:
                    if t.endswith('%'):
                        lb.config(font=('微软雅黑', 9, 'bold'), fg=C_PRIMARY)
                    else:
                        lb.config(font=F_SMALL, fg=C_MUTED)
                except Exception:
                    pass
            break
    except Exception:
        pass
    try:
        prog.pack_configure(side='bottom', fill='x', pady=(DOCK_GAP // 2, 0))
        out['req'] = prog.winfo_reqheight()
    except Exception:
        pass
    try:
        host.update_idletasks()
    except Exception:
        pass
    if L2 is not None:
        _nudge(di, L2, R2)
    try:
        need = _dock_need(inner) + 2 * DOCK_PADY + DOCK_SLACK
        _DOCK_BOX['h'] = max(int(_DOCK_BOX['h']), DOCK_H, int(need))
        _dock_apply(_DOCK_BOX['h'])
        out['h'] = _DOCK_BOX['h']
        out['need'] = int(need)
    except Exception:
        pass
    try:
        host.update_idletasks()
        out['w'] = prog.winfo_width()
        out['ph'] = prog.winfo_height()
        out['di'] = (di.winfo_rootx(), di.winfo_rootx() + di.winfo_width())
        out['inner'] = inner.winfo_height()
    except Exception:
        pass
    return out


def pin_tool_scroll(app, holder, host):
    """底部操作栏固定在视口最下面（★ v2.3.4）。

    之前的做法是「把工具的 main_canvas 高度设为视口 - dock 高度」—— 漏减了
    工具顶部工具条的高度（top_bar 54~60px），导致工具根容器总高比视口多出
    50~60px，holder 每次都出滚动条（两个工具都有，只是超出的量不同，看起来
    粗细不一样）。

    现在改成**直接锁死 HostFrame 的高度 = 视口高度**：

        host.pack_propagate(False)
        host.configure(height=ch)      # ch = holder 里 canvas 的高度 = 视口高

    工具的 pack 会自动分配：top_bar 拿固定高、dock 拿固定高、main_canvas
    fill/expand 拿剩余 —— 三者之和**正好等于视口高度**，不多不少，
    holder 永远不出滚动条，dock 永远钉在视口最底。
    """
    if holder is None or host is None:
        return 0

    def resync(_e=None):
        try:
            ch = int(holder.canvas.winfo_height())
            if ch <= 80:
                return
            # 首次进入：关掉 HostFrame 的尺寸传播，防止它被内部内容撑大
            if not getattr(host, '_pin_locked', False):
                try:
                    host.pack_propagate(False)
                except Exception:
                    pass
                host._pin_locked = True
            # 高度锁死 = 视口高度（每次 Configure 都刷新，适应窗口缩放）
            if int(host.cget('height') or 0) != ch:
                try:
                    host.configure(height=ch)
                except Exception:
                    pass
            host.update_idletasks()
            holder._last = None
            holder.sync()
        except Exception:
            pass

    try:
        # 关掉 autofit（它会把 min_height 抬高，撑出滚动条）
        if getattr(holder, '_fit_job', None) is not None:
            try:
                holder.after_cancel(holder._fit_job)
                holder._fit_job = None
            except Exception:
                pass
        holder.autofit = lambda host=None, step=40, tries=10: 0
        holder.min_height = 0
        holder.pin_height = 0
        holder.canvas.bind('<Configure>', resync, add='+')
        host.bind('<Configure>', resync, add='+')
        resync()
        return 1
    except Exception:
        return 0

def clear_po_db(app, quiet=False):
    try:
        app.po_list[:] = []
    except Exception:
        try:
            app.po_list = []
        except Exception:
            return False
    try:
        app.cur_db = None
    except Exception:
        pass
    for attr in ('tree_db', 'tree_pv'):
        try:
            tv = getattr(app, attr)
            for i in tv.get_children():
                tv.delete(i)
        except Exception:
            pass
    for attr in ('combo_code', 'combo_sup', 'combo_date'):
        try:
            getattr(app, attr).set('')
        except Exception:
            pass
    try:
        app.refresh_db_tree()
    except Exception:
        pass
    if not quiet:
        try:
            app.log.insert('end', '[订单库] 已清空\n')
            app.log.see('end')
        except Exception:
            pass
    return True


def inject_clear_pos(host, app):
    if getattr(app, '_clear_pos_added', False):
        return 0
    bar = None
    stack = [host]
    while stack:
        w = stack.pop()
        try:
            stack.extend(w.winfo_children())
        except Exception:
            pass
        try:
            if w.winfo_class() == 'Button' and '添加订单表' in str(w.cget('text')):
                bar = w.master
                break
        except Exception:
            continue
    if bar is None:
        return 0
    b = sub_button(bar, '清空', lambda: clear_po_db(app), padx=10)
    try:
        kids = bar.winfo_children()
        first = [k for k in kids if k is not b]
        b.pack(side='left', padx=(2, 2), before=first[0] if first else None)
    except Exception:
        try:
            b.pack(side='left', padx=(2, 2))
        except Exception:
            return 0
    app._clear_pos_added = True
    return 1


def reset_tool_lists(app, key):
    if key != 'bom':
        return 0
    n = 0
    try:
        if getattr(app, 'bom_files', None):
            app.clear_boms()
            n += 1
        else:
            app.clear_boms()
    except Exception:
        pass
    try:
        app.lb_status.config(text='准备就绪（可把 Excel / 文件夹直接拖入 1、2 号卡片）')
    except Exception:
        pass
    try:
        if getattr(app, 'po_list', None):
            clear_po_db(app, quiet=True)
            try:
                app.log.insert('end', '[订单库] 已按「打开即清空」重置\n')
            except Exception:
                pass
            n += 1
    except Exception:
        pass
    return n


def mark_badge_labels(widget):
    n = 0
    stack = [widget]
    while stack:
        w = stack.pop()
        try:
            stack.extend(w.winfo_children())
        except Exception:
            pass
        try:
            if w.winfo_class() != 'Label':
                continue
            if not re.fullmatch(r'\d{1,2}', str(w.cget('text')).strip()):
                continue
            bg = str(w.cget('bg')).upper()
            par = str(_parent_bg(w.master)).upper()
            if bg == par:
                continue
            if _sat(bg) <= 12 and _lum(bg) > 0.90:
                continue
            w._badge_block = True
            n += 1
        except Exception:
            continue
    return n


def badge_headings(widget, accent=C_PRIMARY):
    done = 0
    stack = [widget]
    while stack:
        w = stack.pop()
        try:
            stack.extend(w.winfo_children())
        except Exception:
            pass
        try:
            if w.winfo_class() != 'Label' or w.winfo_manager() != 'pack':
                continue
            m = _NUM_HEAD.match(str(w.cget('text')).strip())
            if not m:
                continue
            parsed = _parse_font(w.cget('font'))
            if not parsed or not parsed[1] or parsed[1] < 10:
                continue
            parent = w.master
            try:
                pad = int(str(w.pack_info().get('padx', 0)).split('.')[0] or 0)
            except Exception:
                pad = 0
            w.config(text=m.group(2))
            badge = badge_label(parent, m.group(1), accent)
            badge.pack(side='left', padx=(pad, 9), before=w)
            done += 1
        except Exception:
            continue
    return done


def unify_badges(widget, accent=C_PRIMARY, size=20):
    n = 0
    stack = [widget]
    while stack:
        w = stack.pop()
        try:
            stack.extend(w.winfo_children())
        except Exception:
            pass
        try:
            if w.winfo_class() != 'Label' or getattr(w, '_badge_done', False):
                continue
            if w.winfo_manager() not in ('pack', 'grid', 'place'):
                continue
            txt = str(w.cget('text')).strip()
            if not re.fullmatch(r'\d{1,2}', txt):
                continue
            bg = str(w.cget('bg')).upper()
            if not getattr(w, '_badge_block', False):
                if (bg not in (C_PRIMARY.upper(), C_PRIM_HI.upper())
                        and _sat(bg) <= 40 and _lum(bg) > 0.66):
                    continue
            bg_parent = _parent_bg(w.master)
            img = _badge_photo(txt, accent, size, backdrop=bg_parent)
            w.config(text='', image=img, bg=bg_parent, width=0, height=0,
                     padx=0, pady=0, bd=0, highlightthickness=0, compound='center')
            w._badge_img = img
            w._badge_done = True
            n += 1
        except Exception:
            continue
    return n


def _subtree_has_text(w, markers):
    stack = [w]
    while stack:
        n = stack.pop()
        try:
            stack.extend(n.winfo_children())
        except Exception:
            pass
        try:
            if n.winfo_class() in ('Label', 'TLabel'):
                txt = str(n.cget('text'))
                for m in markers:
                    if m and m in txt:
                        return True
        except Exception:
            continue
    return False


def strip_tool_bars(host, markers):
    gone = []
    if not markers:
        return gone
    for child in list(host.winfo_children()):
        try:
            if _subtree_has_text(child, markers):
                child.pack_forget()
                child.destroy()
                gone.append(str(child))
        except Exception:
            pass
    return gone


def flatten_accent_strips(host):
    n = 0
    stack = [host]
    while stack:
        w = stack.pop()
        try:
            stack.extend(w.winfo_children())
        except Exception:
            pass
        try:
            if w.winfo_class() not in ('Frame', 'Canvas') or w.winfo_children():
                continue
            if w.winfo_manager() != 'pack':
                continue
            info = w.pack_info()
            if str(info.get('side')) != 'left' or str(info.get('fill')) not in ('y', 'both'):
                continue
            wd = int(float(str(w.cget('width') or 0)))
            if not (2 <= wd <= 5):
                continue
            pm = w.master
            if max(w.winfo_height(), pm.winfo_height(), pm.winfo_reqheight()) < 40:
                continue
            bg = str(w.cget('bg'))
            if _is_light(bg):
                continue
            w.pack_forget()
            n += 1
        except Exception:
            continue
    return n


def _is_surface(hexv):
    try:
        r, g, b = _hex2rgb(hexv)
    except Exception:
        return False
    lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
    sat = max(r, g, b) - min(r, g, b)
    return sat <= 24 and (lum >= 0.88 or lum <= 0.26)


def _has_same_bg_descendant(w, bg, depth=3):
    level = [w]
    for _ in range(depth):
        nxt = []
        for n in level:
            try:
                kids = n.winfo_children()
            except Exception:
                continue
            for k in kids:
                try:
                    if str(k.cget('bg')).upper() == bg:
                        return True
                except Exception:
                    pass
                nxt.append(k)
        level = nxt
        if not level:
            break
    return False


def round_tool_cards(host):
    """把内嵌工具里的卡片 Frame 也变成圆角。"""
    done = 0
    stack = [host]
    while stack:
        w = stack.pop()
        try:
            stack.extend(w.winfo_children())
        except Exception:
            pass
        try:
            if w.winfo_class() != 'Frame' or getattr(w, '_round_done', False):
                continue
            if w.winfo_manager() not in ('pack', 'grid', 'place'):
                continue
            ht = int(float(str(w.cget('highlightthickness') or 0)))
            if ht < 1:
                continue
            fill = str(w.cget('bg')).upper()
            border = str(w.cget('highlightbackground')).upper()
            if border == fill or not _is_surface(fill):
                continue
            if not w.winfo_children():
                continue
            tw = max(w.winfo_width(), w.winfo_reqwidth())
            th = max(w.winfo_height(), w.winfo_reqheight())
            if tw < 200 or th < 40:
                continue
            if not _has_same_bg_descendant(w, fill, 3):
                continue
            _round_frame(w, fill, border, th)
            done += 1
        except Exception:
            continue
    return done


def _round_frame(w, fill, border, height=0):
    radius = 14 if height >= 150 else (12 if height >= 90 else (10 if height >= 56 else 8))
    backdrop = _parent_bg(w.master)
    w.config(bg=backdrop, highlightthickness=0, highlightbackground=backdrop, bd=0)
    cv = tk.Canvas(w, bg=fill, highlightthickness=0, bd=0)
    cv.place(x=0, y=0, relwidth=1, relheight=1)
    tk.Misc.lower(cv)
    state = {'img': None, 'last': None}

    def paint(cw, ch, tag):
        if state['last'] == tag:
            return
        state['last'] = tag
        state['img'] = _rounded_photo(cw, ch, radius, fill, border, 1, backdrop)
        cv.delete('all')
        cv.create_image(0, 0, anchor='nw', image=state['img'])

    def redraw(_e=None):
        cw, ch = cv.winfo_width(), cv.winfo_height()
        if cw >= 3 and ch >= 3:
            paint(cw, ch, (cw, ch))
            return
        rw, rh = w.winfo_reqwidth(), w.winfo_reqheight()
        if rw >= 3 and rh >= 3:
            paint(rw, rh, ('req', rw, rh))

    cv.bind('<Configure>', redraw)
    w._round_cv = cv
    w._round_redraw = redraw
    w._round_done = True
    redraw()


def refresh_rounds(host):
    n = 0
    stack = [host]
    while stack:
        w = stack.pop()
        try:
            stack.extend(w.winfo_children())
        except Exception:
            pass
        fn = getattr(w, '_round_redraw', None)
        if fn is not None:
            try:
                fn()
                n += 1
            except Exception:
                pass
    return n


def apply_ttk_theme():
    """全局 ttk 主题（同一个 Tk 解释器内共享，所以对内嵌工具同样生效）。"""
    st = ttk.Style()
    try:
        st.theme_use('clam')
    except Exception:
        pass
    st.configure('TButton', font=F_SMALL, padding=(10, 5), relief='flat', borderwidth=0,
                 background=C_CARD, foreground=C_TEXT2, focuscolor=C_CARD,
                 bordercolor=C_BORDER, lightcolor=C_CARD, darkcolor=C_CARD)
    st.map('TButton', background=[('pressed', C_SOFT2), ('active', C_SOFT),
                                  ('disabled', C_SOFT)],
           foreground=[('disabled', C_HINT)])
    st.configure('TEntry', padding=4, fieldbackground=C_CARD, foreground=C_TEXT2,
                 bordercolor=C_BORDER, lightcolor=C_BORDER, darkcolor=C_BORDER,
                 insertcolor=C_TEXT)
    st.configure('TCombobox', padding=4, fieldbackground=C_CARD, background=C_CARD,
                 foreground=C_TEXT2, bordercolor=C_BORDER, arrowcolor=C_MUTED,
                 lightcolor=C_BORDER, darkcolor=C_BORDER)
    st.map('TCombobox', fieldbackground=[('readonly', C_CARD)],
           foreground=[('readonly', C_TEXT2)])
    st.configure('TLabel', background=C_CARD, foreground=C_TEXT2, font=F_SMALL)
    st.configure('Treeview', background=C_CARD, fieldbackground=C_CARD, foreground=C_TEXT2,
                 font=F_SMALL, rowheight=24, borderwidth=0, relief='flat')
    st.configure('Treeview.Heading', font=('微软雅黑', 8, 'bold'), background=C_SOFT2,
                 foreground=C_MUTED, relief='flat', padding=(6, 5))
    st.map('Treeview.Heading', background=[('active', C_SOFT)])
    st.map('Treeview', background=[('selected', C_SEL)], foreground=[('selected', C_TEXT)])
    st.configure('TNotebook', background=C_BG, borderwidth=0, tabmargins=(0, 0, 0, 0))
    st.configure('TNotebook.Tab', padding=(14, 6), font=F_SMALL, background=C_SOFT,
                 foreground=C_MUTED, borderwidth=0)
    st.map('TNotebook.Tab', background=[('selected', C_CARD)],
           foreground=[('selected', C_PRIMARY)])
    st.configure('TCheckbutton', background=C_CARD, foreground=C_TEXT2, font=F_SMALL,
                 focuscolor=C_CARD)
    st.map('TCheckbutton', background=[('active', C_CARD)])
    st.configure('TRadiobutton', background=C_CARD, foreground=C_TEXT2, font=F_SMALL,
                 focuscolor=C_CARD)
    st.map('TRadiobutton', background=[('active', C_CARD)])
    st.configure('TLabelframe', background=C_CARD, bordercolor=C_BORDER,
                 lightcolor=C_BORDER, darkcolor=C_BORDER, relief='solid', borderwidth=1)
    st.configure('TLabelframe.Label', background=C_CARD, foreground=C_MUTED, font=F_SMALL)
    st.configure('TSeparator', background=C_BORDER)
    for name in ('TScrollbar', 'Thin.Vertical.TScrollbar', 'Thin.Horizontal.TScrollbar'):
        st.configure(name, background=C_SCROLL, troughcolor=C_TROUGH,
                     bordercolor=C_TROUGH, arrowcolor=C_MUTED, arrowsize=12, relief='flat')
        st.map(name, background=[('active', C_SCROLL_HI)])
    st.configure('Custom.Horizontal.TProgressbar', troughcolor=C_SOFT2, background=C_PRIMARY,
                 bordercolor=C_SOFT2, lightcolor=C_PRIMARY, darkcolor=C_PRIMARY, thickness=6)


def unify_tk_fonts():
    """把 Tk 的默认字体族统一到微软雅黑。"""
    try:
        import tkinter.font as tkfont
    except Exception:
        return
    for name in ('TkDefaultFont', 'TkTextFont', 'TkMenuFont', 'TkHeadingFont',
                 'TkCaptionFont', 'TkSmallCaptionFont', 'TkIconFont', 'TkTooltipFont'):
        try:
            tkfont.nametofont(name).configure(family='微软雅黑')
        except Exception:
            pass


def make_app_icon(ico_path=None, png_path=None):
    """**兜底**用的自绘图标：圆角蓝底 + 白色工具箱剪影（多尺寸 .ico）。"""
    try:
        from PIL import Image, ImageDraw
    except Exception:
        return None
    ico_path = ico_path or os.path.join(CONFIG_DIR, '%s.ico' % APP_NAME)
    png_path = png_path or os.path.join(CONFIG_DIR, '%s.png' % APP_NAME)
    S = 1024
    k = S / 64.0
    im = Image.new('RGBA', (S, S), (0, 0, 0, 0))
    grad = Image.new('RGB', (1, S))
    gd = ImageDraw.Draw(grad)
    for y in range(S):
        t = y / float(S - 1)
        gd.point((0, y), fill=(int(67 - 30 * t), int(139 - 46 * t), int(248 - 34 * t)))
    grad = grad.resize((S, S))
    mask = Image.new('L', (S, S), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, S - 1, S - 1], radius=int(15 * k), fill=255)
    im.paste(grad, (0, 0), mask)
    d = ImageDraw.Draw(im)
    d.arc([int(20 * k), int(7 * k), int(44 * k), int(33 * k)], 180, 360,
          fill=(255, 255, 255, 255), width=max(int(6 * k), 1))
    d.rounded_rectangle([int(10 * k), int(24 * k), int(54 * k), int(53 * k)],
                        radius=int(6 * k), fill=(255, 255, 255, 255))
    d.rectangle([int(10 * k), int(32 * k), int(54 * k), int(38 * k)],
                fill=(37, 99, 235, 255))
    base = im.resize((256, 256), Image.LANCZOS)
    try:
        base.save(ico_path, format='ICO', sizes=[s for s in ICON_SIZES if s[0] <= 256])
    except Exception:
        return None
    try:
        base.save(png_path)
    except Exception:
        pass
    return ico_path


# ------------------------------------------------------------------ 应用图标
ICON_SOURCE_NAMES = ('calculator_hd.ico', 'calculator_9292643.ico',
                     'calculator_hd.png', 'calculator_9292643.png')
ICON_SIZES = ((16, 16), (20, 20), (24, 24), (28, 28), (32, 32), (36, 36), (40, 40),
              (48, 48), (56, 56), (64, 64), (80, 80), (96, 96), (128, 128), (256, 256))


def _icon_search_dirs():
    dirs = [os.path.join(BASE_DIR, '工具源码'),
            os.path.join(RESOURCE_DIR, '工具源码'),
            RESOURCE_DIR, BASE_DIR, CONFIG_DIR]
    for t in TOOLS:
        dirs.extend(t.get('dirs') or [])
    seen, out = set(), []
    for d in dirs:
        try:
            k = os.path.normcase(os.path.abspath(d))
        except Exception:
            continue
        if d and k not in seen and os.path.isdir(d):
            seen.add(k)
            out.append(d)
    return out


def find_icon_source():
    for d in _icon_search_dirs():
        for n in ICON_SOURCE_NAMES:
            p = os.path.join(d, n)
            if os.path.exists(p):
                return p
    return None


def make_icon_ico(src, ico_path):
    from PIL import Image
    frames = {}
    if str(src).lower().endswith('.ico'):
        try:
            probe = Image.open(src)
            for sz in probe.info.get('sizes', []):
                x = Image.open(src)
                x.size = sz
                frames[(sz[0], sz[1])] = x.convert('RGBA')
        except Exception:
            frames = {}
    if not frames:
        try:
            im = Image.open(src).convert('RGBA')
        except Exception:
            return None
        for sz in ICON_SIZES:
            if sz[0] <= im.size[0] and sz[1] <= im.size[1]:
                frames[sz] = im.resize(sz, Image.LANCZOS)
        if not frames:
            return None
    biggest = max(frames, key=lambda s: s[0] * s[1])
    for sz in ICON_SIZES:
        if sz not in frames:
            frames[sz] = frames[biggest].resize(sz, Image.LANCZOS)
    base = frames[biggest]
    extras = [frames[s] for s in sorted(frames, key=lambda s: s[0]) if s != biggest]
    base.save(ico_path, format='ICO', sizes=sorted(frames), append_images=extras)
    return ico_path


def resolve_app_ico(work_dir=None):
    work_dir = work_dir or CONFIG_DIR
    dst = os.path.join(work_dir, '%s.ico' % APP_NAME)
    src = find_icon_source()
    if src:
        try:
            made = make_icon_ico(src, dst)
            if made and os.path.exists(made):
                return made
        except Exception:
            pass
        if src.lower().endswith('.ico') and os.path.exists(src):
            return src
    for cand in (os.path.join(BASE_DIR, '%s.ico' % APP_NAME), dst):
        if os.path.exists(cand):
            return cand
    try:
        return make_app_icon(dst, os.path.join(work_dir, '%s.png' % APP_NAME))
    except Exception:
        return None


# ================================================================== 多选下拉


class MultiSelectDropdown:
    """多选下拉筛选器：点主框 → **在同一张卡片里向下展开**带复选框的面板。

    · 主框显示当前选中摘要（最多 3 个，多的显示「等 N 个」）
    · 面板里：搜索框 + 可滚动复选框列表 + 全选 / 清空 / 确定
    · 点主框或面板外任意位置 → 收起

    【v2.3.7 起改为页内展开】原实现是 `Toplevel + overrideredirect(True)` 的
    无边框独立窗口 —— 看着像「另一个程序」，而且面板里滚轮完全失灵：

      · 面板每行是铺满整行的 `Checkbutton`，Tk 的 `<MouseWheel>` **只投递给指针
        正下方的那个控件**；复选框没有滚轮绑定，事件顺着 bindtags 走到全局那条
        `bind_all`（那是页面滚动的处理器），而它发现指针下的控件不在页面容器里
        就直接 `return` 什么都不做；
      · 面板自己 `cv.bind('<MouseWheel>')` 因为指针压根不在 Canvas 上，永不触发；
      · 结果只有滚到列表末尾的空白处（指针落在裸 Canvas 上）才会滚。

    现在面板是同一窗口里的子控件（不再是独立窗口），并给面板内**每个控件递归**
    挂上滚轮处理、用 `return 'break'` 吃掉事件 —— 鼠标停在列表上滚轮就滚列表，
    也不会穿透到别处。撑开的高度从下方「运行日志」卡片里借，借多少由
    `_autosize()` 按当前窗口实测剩余空间夹取（90 ~ 260 px）。
    """

    LIST_MIN_H = 90           # 列表最小高度（窗口很矮时兜底）
    LIST_MAX_H = 260          # 列表最大高度
    LIST_WANT_H = 200         # 期望高度（空间够就用这个）
    BOTTOM_RESERVE = 14 + 16 + 96 + 60
    #   sup_box 下边距 14 + dock 上边距 16 + dock 固定高 96 + 日志卡最少留 60

    def __init__(self, parent, placeholder='请选择', on_change=None, bg=None,
                 panel_parent=None):
        self.parent = parent
        self.on_change = on_change
        self.placeholder = placeholder
        self.bg = bg or C_CARD
        # 面板挂到 panel_parent（「选择供应商」那一行所在的竖向容器）的下一行；
        # 不传就退回 parent —— 仅用于兼容老调用，面板会挤在 parent 里。
        self.panel_parent = panel_parent or parent

        self.values = []
        self.selected = set()
        self.panel = None
        self._cv = None
        self._vars = {}
        self._search_var = None
        self._list_inner = None

        self.frame = tk.Frame(parent, bg=self.bg, highlightbackground=C_BORDER,
                              highlightthickness=1, cursor='hand2')
        self.label = tk.Label(self.frame, text=placeholder, font=F_SMALL,
                              bg=self.bg, fg=C_HINT, anchor='w')
        self.label.pack(side='left', fill='x', expand=True, padx=(10, 4), pady=5)
        self.arrow = tk.Label(self.frame, text='▼', font=('Arial', 8),
                              bg=self.bg, fg=C_MUTED)
        self.arrow.pack(side='right', padx=(0, 8))

        for w in (self.frame, self.label, self.arrow):
            w.bind('<Button-1>', self._toggle)
        # 全局点击只绑一次（旧写法每次展开都 add 一次，监听器会越积越多）
        try:
            self.frame.winfo_toplevel().bind('<Button-1>', self._on_global_click,
                                             add='+')
        except Exception:
            pass

    # ---------------------------------------------------------- 数据
    def set_values(self, values, auto_select_all=True):
        """设置候选值。auto_select_all=True 时默认全选。"""
        self.values = list(values)
        if auto_select_all:
            self.selected = set(self.values)
        else:
            self.selected &= set(self.values)
        self._refresh_label()
        if self.panel is not None and self.panel.winfo_ismapped():
            self._render_list()
            self._autosize()

    def get_selected(self):
        return [v for v in self.values if v in self.selected]

    # ---------------------------------------------------------- 展开 / 收起
    def _toggle(self, _e=None):
        if (self.panel is not None and self.panel.winfo_exists()
                and self.panel.winfo_ismapped()):
            self._close_panel()
        else:
            self._open_panel()

    def _open_panel(self):
        if self.panel is None or not self.panel.winfo_exists():
            try:
                self._build_panel()
            except Exception:
                # 宿主已被销毁（如切主题重建界面后残留的旧实例）—— 安静退场
                self.panel = None
                return
        try:
            self.panel.pack(fill='x', pady=(6, 0))
        except Exception:
            return
        try:
            self.arrow.config(text='▲')
        except Exception:
            pass
        try:
            self._search_var.set('')
        except Exception:
            pass
        self._render_list()
        self._autosize()

    def _close_panel(self, _e=None):
        if self.panel is not None and self.panel.winfo_exists():
            try:
                self.panel.pack_forget()
            except Exception:
                pass
        try:
            self.arrow.config(text='▼')
        except Exception:
            pass

    # 兼容旧名字（界面 / 自检 / 外部可能还引用）
    _open_popup = _open_panel
    _close_popup = _close_panel

    # ---------------------------------------------------------- 主框文字
    def _refresh_label(self):
        if not self.values:
            self.label.config(text=self.placeholder, fg=C_HINT)
        elif not self.selected:
            self.label.config(text='未选择（点此展开）', fg=C_HINT)
        else:
            names = [v for v in self.values if v in self.selected]
            if len(names) <= 3:
                txt = '、'.join(names)
            else:
                txt = '、'.join(names[:3]) + ' 等 %d 个' % len(names)
            self.label.config(text=txt, fg=C_TEXT2)
        if self.on_change:
            try:
                self.on_change(self.get_selected())
            except Exception:
                pass

    # ---------------------------------------------------------- 面板构建
    def _build_panel(self):
        outer = tk.Frame(self.panel_parent, bg=C_CARD, highlightbackground=C_BORDER,
                         highlightthickness=1)
        self.panel = outer

        sbox = tk.Frame(outer, bg=C_CARD)
        sbox.pack(fill='x', padx=8, pady=(8, 4))
        self._search_var = tk.StringVar()
        ent = tk.Entry(sbox, textvariable=self._search_var, font=F_SMALL,
                       bg=C_SOFT, fg=C_TEXT2, relief='flat', bd=0,
                       highlightthickness=1, highlightbackground=C_BORDER)
        ent.pack(fill='x', ipady=3)
        self._search_var.trace_add('write', lambda *_: self._render_list())

        ops = tk.Frame(outer, bg=C_CARD)
        ops.pack(fill='x', padx=8, pady=2)
        sub_button(ops, '全选', self._select_all, padx=8).pack(side='left')
        sub_button(ops, '清空', self._clear_all, padx=8).pack(side='left',
                                                              padx=(4, 0))
        sub_button(ops, '确定', self._close_panel, padx=10).pack(side='right')

        lbox = tk.Frame(outer, bg=C_CARD, highlightbackground=C_BORDER,
                        highlightthickness=1)
        lbox.pack(fill='x', padx=8, pady=(2, 8))
        self._cv = tk.Canvas(lbox, bg=C_CARD, highlightthickness=0, bd=0,
                             height=self.LIST_WANT_H)
        sb = ttk.Scrollbar(lbox, orient='vertical', command=self._cv.yview,
                           style='Thin.Vertical.TScrollbar')
        self._cv.configure(yscrollcommand=sb.set)
        self._cv.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')
        inner = tk.Frame(self._cv, bg=C_CARD)
        win = self._cv.create_window((0, 0), window=inner, anchor='nw')
        inner.bind('<Configure>',
                   lambda _e: self._cv.configure(scrollregion=self._cv.bbox('all')))
        self._cv.bind('<Configure>',
                      lambda e: self._cv.itemconfig(win, width=e.width))
        self._list_inner = inner
        self._bind_wheel_all()

    # ---------------------------------------------------------- 列表渲染
    def _render_list(self):
        if not self._list_inner or not self._list_inner.winfo_exists():
            return
        for w in self._list_inner.winfo_children():
            w.destroy()
        kw = ''
        try:
            kw = (self._search_var.get() or '').strip().lower()
        except Exception:
            pass
        self._vars = {}
        for v in self.values:
            if kw and kw not in v.lower():
                continue
            var = tk.BooleanVar(value=(v in self.selected))
            self._vars[v] = var
            tk.Checkbutton(self._list_inner, text=v, variable=var, font=F_SMALL,
                           bg=C_CARD, activebackground=C_CARD, fg=C_TEXT2,
                           selectcolor=C_CARD, cursor='hand2',
                           highlightthickness=0, bd=0, anchor='w',
                           command=lambda _v=v, _var=var: self._on_check(_v, _var)
                           ).pack(fill='x', padx=6, pady=1)
        self._bind_wheel_all()
        try:
            self._cv.yview_moveto(0)
        except Exception:
            pass

    # ---------------------------------------------------------- 滚轮
    def _bind_wheel_all(self):
        """给面板内每个控件（含每一行复选框）都挂上滚轮。

        少挂一个，指针落在它上面时滚轮就失灵 —— 这正是旧版的问题。
        """
        if self.panel is None or not self.panel.winfo_exists():
            return
        stack = [self.panel]
        while stack:
            w = stack.pop()
            try:
                w.bind('<MouseWheel>', self._on_wheel, add='+')
                stack.extend(w.winfo_children())
            except Exception:
                pass

    def _on_wheel(self, e):
        """面板内滚轮：滚列表本身，并吃掉事件不再穿透。"""
        try:
            if self._cv is not None and self._cv.winfo_exists():
                self._cv.yview_scroll(-1 if getattr(e, 'delta', 0) > 0 else 1,
                                      'units')
        except Exception:
            pass
        return 'break'

    # ---------------------------------------------------------- 尺寸自适应
    def _autosize(self):
        """按当前窗口实测剩余空间夹取列表高度，避免撑破页面把面板裁掉。

        面板是页内展开，撑高的部分由下方「运行日志」卡片（`expand=True`）让出；
        但它不能让到没有，所以这里用「窗口高 − 触发框下沿 − 面板装饰高 −
        底部固定占用（dock / 间距 / 日志卡最少保留）」来夹取。
        """
        if self._cv is None or not self._cv.winfo_exists():
            return
        h = self.LIST_WANT_H
        try:
            self.panel.update_idletasks()
            chrome = max(self.panel.winfo_reqheight()
                         - self._cv.winfo_reqheight(), 0)
            top = (self.frame.winfo_rooty()
                   - self.frame.winfo_toplevel().winfo_rooty())
            win_h = self.frame.winfo_toplevel().winfo_height()
            avail = (win_h - top - self.frame.winfo_height()
                     - chrome - self.BOTTOM_RESERVE)
            h = int(max(self.LIST_MIN_H, min(self.LIST_MAX_H, avail)))
        except Exception:
            pass
        try:
            self._cv.configure(height=h)
        except Exception:
            pass

    # ---------------------------------------------------- 勾选 / 全选 / 清空
    def _on_check(self, v, var):
        if var.get():
            self.selected.add(v)
        else:
            self.selected.discard(v)
        self._refresh_label()

    def _select_all(self):
        for v, var in self._vars.items():
            var.set(True)
            self.selected.add(v)
        self._refresh_label()

    def _clear_all(self):
        for v, var in self._vars.items():
            var.set(False)
            self.selected.discard(v)
        self._refresh_label()

    # ---------------------------------------------------------- 点外面收起
    def _on_global_click(self, e):
        """点在面板外 → 收起。面板已是同窗口的子控件，沿控件链判断即可，
        不再需要算窗口坐标。"""
        if (self.panel is None or not self.panel.winfo_exists()
                or not self.panel.winfo_ismapped()):
            return
        w = getattr(e, 'widget', None)
        while w is not None:
            if w is self.panel or w is self.frame:
                return
            w = getattr(w, 'master', None)
        self._close_panel()


# ================================================================== 按供应商导出
def _safe_sheet_name(name, maxlen=31):
    """Excel sheet 名安全化：去非法字符、截断到 31 字符、非空兜底。"""
    s = re.sub(r'[\[\]\*\?/\\:]', '_', str(name or '')).strip()
    s = s[:maxlen]
    return s or 'Sheet'

def _find_supplier_col(df):
    """在清洗后的表里定位供应商列（支持多种列名）。

    优先精确匹配常见列名，再退到正则模糊匹配（含 供应商 / 供方 / 厂商 /
    vendor / supplier）。不同账套的原始导出模板不完全一样，列名可能是
    「供应商.名称」「供应商名称」「供应商」「厂商」「供方」等任意一种。
    """
    for name in ('供应商.名称', '供应商名称', '供应商',
                 '供方', '厂商', '厂商名称', '供货商'):
        if name in df.columns:
            return name
    for c in df.columns:
        if re.search(r'供应商|供方|厂商|供货商|vendor|supplier',
                     str(c), re.IGNORECASE):
            return c
    return None

def _short_date():
    """形如 9.15 的短日期（月.日，不补零）。"""
    from datetime import datetime
    d = datetime.now()
    return '%d.%d' % (d.month, d.day)


_SHORTNAME_CACHE = {'mtime': None, 'data': {}}


def _load_shortname_map():
    """同目录若有 supplier_shortnames.json，用它做「全名 -> 缩写」的覆盖。

    文件格式（示例）：
        {
          "昆山旭翊克电子有限公司": "旭翊克",
          "深圳市华富洋供应链有限公司": "华富洋"
        }
    匹配规则：key 等于全名，或 key 是全名的子串。
    """
    path = os.path.join(BASE_DIR, 'supplier_shortnames.json')
    try:
        m = os.path.getmtime(path)
    except OSError:
        return {}
    if _SHORTNAME_CACHE['mtime'] == m:
        return _SHORTNAME_CACHE['data']
    try:
        with open(path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        if not isinstance(data, dict):
            data = {}
    except Exception:
        data = {}
    _SHORTNAME_CACHE['mtime'] = m
    _SHORTNAME_CACHE['data'] = data
    return data


def _supplier_short_name(name):
    """从公司全名提取简短标识（"缩写"）。

    例：
      '昆山旭翊克电子有限公司'          -> '旭翊克'
      '深圳市华富洋供应链有限公司'      -> '华富洋'
      '苏州东山精密制造股份有限公司'    -> '东山精密'
    """
    if not name:
        return ''
    raw = str(name).strip()
    mapping = _load_shortname_map()
    for k, v in mapping.items():
        if k == raw or (k and k in raw):
            return str(v).strip() or raw
    s = re.sub(r'[（(][^）)]*[）)]', '', raw).strip()
    for suf in ('股份有限责任公司', '股份有限公司', '有限责任公司',
                '集团有限公司', '有限公司', '公司', '集团', '厂'):
        if s.endswith(suf):
            s = s[:-len(suf)]
            break
    for pre in ('深圳', '苏州', '昆山', '上海', '广州', '东莞', '宁波', '杭州',
                '南京', '无锡', '常州', '天津', '北京', '合肥', '仪征', '珠海',
                '中山', '佛山', '厦门', '青岛', '武汉', '成都', '重庆'):
        if s.startswith(pre) and len(s) > len(pre) + 1:
            s = s[len(pre):]
            break
    for kw in ('供应链管理', '供应链', '精密制造', '精密', '电子科技', '电子',
               '科技', '制造', '实业', '贸易', '机电', '自动化', '电气',
               '仪器', '仪表', '材料', '新材'):
        if s.endswith(kw) and len(s) > len(kw) + 1:
            s = s[:-len(kw)]
            break
    s = s.strip()
    if not s:
        s = raw[:6]
    if len(s) > 6:
        s = s[:6]
    return s


def export_by_supplier(bucket, out_dir, suppliers, on_log=None):
    """按供应商拆分导出（★ 每个供应商单独一个 xlsx）。

    每个供应商：
      · 一个独立文件，命名 = <供应商缩写>研发订单<短日期>.xlsx（例：旭翊克研发订单9.18）
      · 文件内一个 sheet，同名；
      · sheet 内按账套顺序（上海 → 仪征 → 仪征委外 → 合肥 → 合肥委外）拼接，
        账套之间空一行；某供应商在某账套无订单 → 该段直接跳过；
      · 不再有【账套】标记，只在账套之间留一个空行。

    返回：写出的文件路径列表。
    """
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    ORDER = ['上海', '仪征', '仪征委外', '合肥', '合肥委外']
    header_font = Font(name='微软雅黑', size=10, bold=True, color='1F2937')
    header_fill = PatternFill(start_color='EAEEF3', end_color='EAEEF3', fill_type='solid')
    data_font = Font(name='微软雅黑', size=10, color='1F2937')
    # 【v2.3.7 追加】导出表边框改**黑色**（原来是 #D1D5DB 浅灰，打印偏淡）；
    #   与 everyweek_RD_PO.format_worksheet() 保持一致。
    #   ★ 8 位 ARGB：6 位会被 openpyxl 补成 "00xxxxxx"（alpha=00）。
    thin = Side(style='thin', color='FF000000')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center')
    left_a = Alignment(horizontal='left', vertical='center')

    date_tag = _short_date()
    tail = '研发订单%s' % date_tag                    # 例：研发订单9.18

    def _build_sheet_name(sup, used):
        """生成唯一的 sheet 名（也是单文件时的文件名主体）。"""
        short = _supplier_short_name(sup) or '未命名'
        max_short = 31 - len(tail)
        if len(short) > max_short:
            short = short[:max(max_short, 2)]
        base = _safe_sheet_name('%s%s' % (short, tail))
        name = base
        n = 1
        while name in used:
            n += 1
            suffix = '_%d' % n
            name = base[:31 - len(suffix)] + suffix
        used.add(name)
        return name

    out_files = []
    used_names = set()
    for sup in suppliers:
        name = _build_sheet_name(sup, used_names)

        # 收集该供应商在各账套里的订单（保留账套顺序）
        segments = []
        for tag in ORDER:
            df = bucket.get(tag)
            if df is None or df.empty:
                continue
            sup_col = _find_supplier_col(df)
            if sup_col is None:
                if on_log:
                    try:
                        on_log('  ⚠ 账套「%s」里找不到供应商列，跳过' % tag)
                    except Exception:
                        pass
                continue
            try:
                mask = df[sup_col].astype(str).str.strip() == str(sup).strip()
                sub = df[mask]
            except Exception:
                continue
            if not sub.empty:
                segments.append((tag, sub))

        # 每个供应商一个工作簿（单 sheet）
        wb = Workbook()
        ws = wb.active
        ws.title = name

        if not segments:
            ws.cell(row=1, column=1, value='（该供应商在本周数据中无订单）')
        else:
            row = 1
            max_cols = 0
            for seg_i, (tag, sub) in enumerate(segments):
                max_cols = max(max_cols, len(sub.columns))
                if seg_i > 0:
                    row += 1                          # ★ 账套之间的空行
                # 表头
                for i, col_name in enumerate(sub.columns, 1):
                    c = ws.cell(row=row, column=i, value=str(col_name))
                    c.font, c.fill, c.alignment, c.border = (
                        header_font, header_fill, center, border)
                row += 1
                # 数据
                for _, data_row in sub.iterrows():
                    for i, val in enumerate(data_row, 1):
                        if pd.isna(val):
                            val = ''
                        c = ws.cell(row=row, column=i, value=val)
                        c.font, c.alignment, c.border = data_font, left_a, border
                    row += 1

            # 列宽
            for col_i in range(1, max_cols + 1):
                max_len = 0
                for r_i in range(1, ws.max_row + 1):
                    v = ws.cell(row=r_i, column=col_i).value
                    if v is None:
                        continue
                    w = sum(2 if ord(ch) > 127 else 1 for ch in str(v))
                    if w > max_len:
                        max_len = w
                ws.column_dimensions[get_column_letter(col_i)].width = min(
                    max(max_len + 4, 12), 60)

        # 文件名 = <sheet 名>.xlsx
        fp = os.path.join(out_dir, '%s.xlsx' % name)
        n2 = 1
        while os.path.exists(fp):
            n2 += 1
            fp = os.path.join(out_dir, '%s(%d).xlsx' % (name, n2))
        try:
            wb.save(fp)
        except Exception as e:
            if on_log:
                try:
                    on_log('  ✗ 写出「%s」失败：%r' % (name, e))
                except Exception:
                    pass
            continue
        out_files.append(fp)

        if on_log:
            try:
                on_log('  · 已生成「%s.xlsx」：%d 个账套，共 %d 行' % (
                    name, len(segments), sum(len(s) for _, s in segments)))
            except Exception:
                pass

    if not out_files:
        raise RuntimeError('没有可导出的供应商数据')
    return out_files

# ═══════════════════════════════════════════════════════════════════════════
# 【第 2/4 批到此结束】
# 第 3/4 批从 `# ================================================================== 主界面`
# 开始，包含 ToolBoxApp 完整类（含「研发订单清洗」页的按供应商导出卡片、
# 多选下拉交互逻辑，其余与 v2.3 相同）。
# ═══════════════════════════════════════════════════════════════════════════
# ================================================================== 主界面
class ToolBoxApp:
    def __init__(self, root):
        self.root = root
        self.cfg = load_config()
        set_theme(self.cfg.get('theme', 'light'))
        self.pages = {}
        self.nav_buttons = {}
        self.cur = None
        self.embed_state = {}
        self.ui_q = queue.Queue()
        self._preload_pending = None
        self._last_bucket = None          # ★ 按供应商导出用：清洗结果的各账套 DataFrame

        # ★ v2.3.6 修「先跳空白框、再跳到中间」：tk.Tk() 一返回，Windows 就已经把
        #   这个默认窗口映射到屏幕上了（位置是系统层叠位，不在中间）。旧代码随后在
        #   _center() 里调 update_idletasks()，把「界面还没搭」的空窗口先推到屏幕上
        #   画出来；等 _build_all() 把界面搭完（几百毫秒）才真正挪到中间 ——
        #   肉眼看到的就是「空框先闪一下、内容再跳到中间」。
        #   现在：入口先 withdraw，搭建全程不可见；全部搭完由 _reveal() 一次性显形。
        try:
            root.withdraw()
        except Exception:
            pass
        root.title(APP_TITLE)
        root.configure(bg=C_BG)
        root.minsize(1180, 740)
        self._apply_icon()
        self._center(1440, 920)
        root.protocol('WM_DELETE_WINDOW', self.on_close)
        self._build_all('home')
        self._reveal()
        self.root.after(80, self._pump_ui)
        self._warm_up(delay=0)
        self._arm_preload()

    # ---------------- 显形（★ v2.3.6）
    def _reveal(self):
        """界面搭完后的「一次性显形」。

        先把最终几何摆正、让排队的 geometry 生效（此刻窗口仍是 withdraw 状态，
        屏幕上什么都看不到），再 deiconify —— 用户看到的第一帧就是搭好的完整界面，
        不会出现「先闪一个空框、内容再跳进来」。
        """
        try:
            self._center(1440, 920)          # 再确认一次尺寸/居中（仍不可见）
        except Exception:
            pass
        try:
            self.root.update_idletasks()     # 让排队的 geometry 先生效
        except Exception:
            pass
        try:
            self.root.deiconify()            # 到这一步才真正出现在屏幕上
        except Exception:
            pass
        try:
            self.root.update_idletasks()     # 处理映射/Configure，尺寸就此定型
        except Exception:
            pass
        try:
            self.root.lift()
        except Exception:
            pass

    # ---------------- 构建 / 重建
    def _reset_refs(self):
        for attr in ('home_cards', 'home_sync', 'settings_sync', 'set_rows', 'lb_side_state',
                     'po_lb', 'po_log_widget', 'po_btn', 'po_prog', 'po_status',
                     'sup_dropdown', 'btn_sup_export', 'sup_hint'):
            if hasattr(self, attr):
                try:
                    delattr(self, attr)
                except Exception:
                    pass

    def _build_all(self, first='home'):
        self._setup_style()
        self._build_sidebar()
        self._build_content()
        self.cur = None
        self.switch(first)
        try:
            self.root.after(60, self.apply_titlebar)
            self.root.after(320, self.apply_titlebar)
        except Exception:
            pass
        try:
            self.root.after(120, self._apply_icon)
            self.root.after(600, self._apply_icon)
        except Exception:
            pass

    def apply_theme(self, name, persist=True):
        want = 'dark' if str(name) == 'dark' else 'light'
        if want == (('dark' if is_dark() else 'light')):
            return
        self.cfg['theme'] = want
        if persist:
            save_config(self.cfg)
        self.rebuild()

    def rebuild(self):
        keep = self.cur or 'home'
        set_theme(self.cfg.get('theme', 'light'))
        if hasattr(self, 'lb_side_state'):
            del self.lb_side_state
        for w in list(self.root.winfo_children()):
            try:
                w.destroy()
            except Exception:
                pass
        self.pages, self.nav_buttons, self.embed_state = {}, {}, {}
        self._reset_refs()
        self.root.configure(bg=C_BG)
        self._build_all(keep)
        self._arm_preload()

    # ---------------- 基础
    def _center(self, w, h):
        g = self.cfg.get('window_geometry')
        self.root.update_idletasks()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        if g:
            try:
                self.root.geometry(g)
                return
            except Exception:
                pass
        w = max(min(w, sw - 60), 1120)
        h = max(min(h, sh - 80), 720)
        self.root.geometry('%dx%d+%d+%d' % (w, h, max((sw - w) // 2, 0),
                                            max((sh - h) // 2 - 10, 0)))

    def _apply_icon(self):
        """窗口 / 任务栏图标：用原来那个计算器图标，按 Windows 要求的精确尺寸设。"""
        ico = resolve_app_ico()
        if not ico or not os.path.exists(ico):
            return
        try:
            from PIL import Image, ImageTk
            frames = {}
            try:
                probe = Image.open(ico)
                for sz in probe.info.get('sizes', []):
                    x = Image.open(ico)
                    x.size = sz
                    frames[sz[0]] = x.convert('RGBA')
            except Exception:
                frames = {}
            if frames:
                picks = [frames[s] for s in sorted(frames) if s <= 64] or \
                        [frames[max(frames)]]
                self._icon_photos = [ImageTk.PhotoImage(p) for p in picks]
                self.root.iconphoto(True, *self._icon_photos)
        except Exception:
            pass
        try:
            import ctypes
            u = ctypes.windll.user32
            hwnd = _top_hwnd(self.root.winfo_id())
            small, big = _icon_px(hwnd)
            made = []
            for which, px in ((0, small), (2, small), (1, big)):
                h = u.LoadImageW(None, ctypes.c_wchar_p(ico), 1, px, px, 0x0010)
                if h:
                    made.append((which, h))
            if made:
                self._hicons = made
                for which, h in made:
                    u.SendMessageW(ctypes.c_void_p(hwnd), 0x0080, which, h)
        except Exception:
            pass

    def apply_titlebar(self):
        """深色主题时把系统标题栏也切成深色。"""
        try:
            import ctypes
            hwnd = _top_hwnd(self.root.winfo_id())
            val = ctypes.c_int(1 if is_dark() else 0)
            for attr in (20, 19):
                ctypes.windll.dwmapi.DwmSetWindowAttribute(
                    ctypes.c_void_p(hwnd), ctypes.c_uint(attr),
                    ctypes.byref(val), ctypes.sizeof(val))
            ctypes.windll.user32.SetWindowPos(
                ctypes.c_void_p(hwnd), None, 0, 0, 0, 0, 0x0037)
        except Exception:
            pass

    def titlebar_state(self):
        try:
            import ctypes
            hwnd = _top_hwnd(self.root.winfo_id())
            val = ctypes.c_int(-1)
            hr = ctypes.windll.dwmapi.DwmGetWindowAttribute(
                ctypes.c_void_p(hwnd), ctypes.c_uint(20),
                ctypes.byref(val), ctypes.sizeof(val))
            return val.value if hr == 0 else 'n/a(build 不支持)'
        except Exception:
            return 'n/a'

    def icon_state(self):
        try:
            import ctypes

            class ICONINFO(ctypes.Structure):
                _fields_ = [('fIcon', ctypes.c_bool), ('xHotspot', ctypes.c_uint),
                            ('yHotspot', ctypes.c_uint), ('hbmMask', ctypes.c_void_p),
                            ('hbmColor', ctypes.c_void_p)]

            class BITMAP(ctypes.Structure):
                _fields_ = [('bmType', ctypes.c_long), ('bmWidth', ctypes.c_long),
                            ('bmHeight', ctypes.c_long), ('bmWidthBytes', ctypes.c_long),
                            ('bmPlanes', ctypes.c_ushort), ('bmBitsPixel', ctypes.c_ushort),
                            ('bmBits', ctypes.c_void_p)]

            u, g = ctypes.windll.user32, ctypes.windll.gdi32
            hwnd = _top_hwnd(self.root.winfo_id())
            gclp = getattr(u, 'GetClassLongPtrW', None)
            if gclp is not None:
                gclp.restype = ctypes.c_void_p
                gclp.argtypes = [ctypes.c_void_p, ctypes.c_int]

            def size_of(h):
                if not h:
                    return None
                ii = ICONINFO()
                if not u.GetIconInfo(ctypes.c_void_p(int(h)), ctypes.byref(ii)):
                    return None
                bm = BITMAP()
                g.GetObjectW(ctypes.c_void_p(ii.hbmColor), ctypes.sizeof(BITMAP),
                             ctypes.byref(bm))
                out = (int(bm.bmWidth), int(bm.bmHeight))
                g.DeleteObject(ctypes.c_void_p(ii.hbmColor))
                g.DeleteObject(ctypes.c_void_p(ii.hbmMask))
                return out

            def got(which):
                h = u.SendMessageW(ctypes.c_void_p(hwnd), 0x007F, which, 0)
                if not h and gclp is not None:
                    h = gclp(ctypes.c_void_p(hwnd), -34 if which == 0 else -14)
                return size_of(h)

            wsm, wbg = _icon_px(hwnd)
            sm, bg = got(0), got(1)
            ok = (sm == (wsm, wsm)) and (bg == (wbg, wbg))
            return '%s 小图标=%s(应 %d) 大图标=%s(应 %d)' % (
                'OK' if ok else '★ 对不上，系统还会再缩一次', sm, wsm, bg, wbg)
        except Exception as e:
            return 'n/a(%r)' % (e,)

    def _setup_style(self):
        apply_ttk_theme()
        unify_tk_fonts()

    def _pump_ui(self):
        try:
            while True:
                fn = self.ui_q.get_nowait()
                try:
                    fn()
                except Exception:
                    traceback.print_exc()
        except queue.Empty:
            pass
        self.root.after(80, self._pump_ui)

    def post(self, fn, *a, **k):
        self.ui_q.put(lambda: fn(*a, **k))

    def on_close(self):
        try:
            self.cfg['window_geometry'] = self.root.geometry()
            save_config(self.cfg)
        except Exception:
            pass
        self.root.destroy()

    # ---------------- 左侧导航
    def _nav_paint(self, st, fill, icon_color, text_color, bold=False):
        st['row'].set_fill(fill)
        st['holder'].config(bg=fill)
        st['tx'].config(bg=fill, fg=text_color,
                        font=('微软雅黑', 10, 'bold') if bold else F_TEXT)
        ic = st['ic']
        ph = _icon_photo(st['icon'], 16, icon_color)
        if ph is not None:
            if isinstance(ic, tk.Label):
                ic.config(image=ph, bg=fill)
                ic.image = ph
            else:
                try:
                    ic.config(bg=fill)
                except Exception:
                    pass
        else:
            try:
                ic.config(bg=fill)
            except Exception:
                pass

    def _load_logo(self, height=24):
        try:
            from PIL import Image, ImageTk
        except Exception:
            return None
        names = ['派能科技LOGO英文彩横.png', 'pylontech_logo.png']
        dirs = [os.path.join(BASE_DIR, '工具源码'), RESOURCE_DIR, BASE_DIR]
        dirs += [t['dirs'][0] for t in TOOLS if t.get('dirs')]
        for d in dirs:
            for n in names:
                p = os.path.join(d, n)
                if not os.path.exists(p):
                    continue
                try:
                    raw = Image.open(p).convert('RGBA')
                    w = max(int(raw.width * height / max(raw.height, 1)), 1)
                    img = raw.resize((w, height), Image.LANCZOS)
                    if is_dark():
                        img = self._lift_logo_ink(img)
                    canvas_img = Image.new('RGBA', img.size, _hex2rgb(C_SIDEBAR) + (255,))
                    canvas_img.alpha_composite(img)
                    return ImageTk.PhotoImage(canvas_img.convert('RGB'))
                except Exception:
                    continue
        return None

    @staticmethod
    def _lift_logo_ink(img):
        ink = _hex2rgb(C_TEXT)
        px = img.load()
        for y in range(img.height):
            for x in range(img.width):
                r, g, b, a = px[x, y]
                if a == 0:
                    continue
                lum = 0.299 * r + 0.587 * g + 0.114 * b
                sat = max(r, g, b) - min(r, g, b)
                if lum >= 170 or sat >= 90:
                    continue
                f = ((170 - lum) / 170.0) * (a / 255.0)
                px[x, y] = (int(r + (ink[0] - r) * f),
                            int(g + (ink[1] - g) * f),
                            int(b + (ink[2] - b) * f), a)
        return img

    def _nav_section(self, parent, text):
        row = tk.Frame(parent, bg=C_SIDEBAR)
        row.pack(fill='x', padx=21, pady=(15, 3))
        tk.Label(row, text=text, font=('微软雅黑', 8), bg=C_SIDEBAR, fg=C_HINT,
                 anchor='w').pack(fill='x')

    def _build_sidebar(self):
        bar = tk.Frame(self.root, bg=C_SIDEBAR, width=214)
        bar.pack(side='left', fill='y')
        bar.pack_propagate(False)
        tk.Frame(self.root, bg=C_BORDER, width=1).pack(side='left', fill='y')

        brand = tk.Frame(bar, bg=C_SIDEBAR)
        brand.pack(fill='x', padx=18, pady=(20, 4))
        self.brand_logo = self._load_logo(22)
        if self.brand_logo is not None:
            tk.Label(brand, image=self.brand_logo, bg=C_SIDEBAR).pack(anchor='w')
        else:
            top = tk.Frame(brand, bg=C_SIDEBAR)
            top.pack(anchor='w')
            icon_tile(top, 'spark', 18, C_PRIMARY, None, box=32).pack(side='left')
            tk.Label(top, text=APP_NAME, font=('微软雅黑', 12, 'bold'), bg=C_SIDEBAR,
                     fg=C_TEXT).pack(side='left', padx=9)

        self._nav_section(bar, '总览')
        self._nav_item(bar, 'home', '首页', 'home', C_PRIMARY)
        self._nav_section(bar, '工具')
        for t in TOOLS:
            self._nav_item(bar, t['key'], t['name'], t['icon'], t['accent'])
        self._nav_section(bar, '系统')
        self._nav_item(bar, 'settings', '设置', 'sliders', C_MUTED)

        bottom = tk.Frame(bar, bg=C_SIDEBAR)
        bottom.pack(side='bottom', fill='x', padx=18, pady=14)
        tk.Frame(bottom, bg=C_BORDER, height=1).pack(fill='x', pady=(0, 10))
        self.lb_side_state = tk.Label(bottom, text='', font=F_TINY, bg=C_SIDEBAR,
                                      fg=C_HINT, justify='left', anchor='w')
        self.lb_side_state.pack(fill='x')
        self.refresh_sidebar_state()

    def _nav_item(self, parent, key, label, icon, accent=C_PRIMARY):
        row = Card(parent, radius=9, fill=C_SIDEBAR, border=None, height=36)
        row.pack(fill='x', padx=10, pady=1)
        row.pack_propagate(False)
        holder = tk.Frame(row, bg=C_SIDEBAR, width=38, height=36)
        holder.pack(side='left')
        holder.pack_propagate(False)
        ic = icon_label(holder, icon, 16, C_HINT, bg=C_SIDEBAR)
        ic.place(relx=0.5, rely=0.5, anchor='center')
        tx = tk.Label(row, text=label, font=F_TEXT, bg=C_SIDEBAR, fg=C_TEXT2, anchor='w',
                      cursor='hand2')
        tx.pack(side='left', fill='x', expand=True, padx=(0, 12))

        st = {'row': row, 'holder': holder, 'ic': ic, 'tx': tx, 'icon': icon,
              'accent': accent}
        self.nav_buttons[key] = st
        self._nav_paint(st, C_SIDEBAR, C_HINT, C_TEXT2)

        def click(_e=None):
            self.switch(key)

        def enter(_e=None):
            if self.cur != key:
                self._nav_paint(st, C_NAV_HOVER, C_MUTED, C_TEXT2)

        def leave(_e=None):
            if self.cur != key:
                self._nav_paint(st, C_SIDEBAR, C_HINT, C_TEXT2)

        for w in (row, holder, ic, tx):
            w.bind('<Button-1>', click)
            w.bind('<Enter>', enter)
            w.bind('<Leave>', leave)
            try:
                w.config(cursor='hand2')
            except Exception:
                pass

    def _highlight_nav(self, key):
        for k, st in self.nav_buttons.items():
            if k == key:
                self._nav_paint(st, C_NAV_ON, st['accent'], C_TEXT, bold=True)
            else:
                self._nav_paint(st, C_SIDEBAR, C_HINT, C_TEXT2)

    # ---------------- 右侧内容区
    def _build_content(self):
        self.content = tk.Frame(self.root, bg=C_BG)
        self.content.pack(side='left', fill='both', expand=True)
        for key, builder in (('home', self._page_home), ('settings', self._page_settings)):
            page = tk.Frame(self.content, bg=C_BG)
            page.pack_propagate(False)
            builder(page)
            self.pages[key] = page
        for t in TOOLS:
            page = tk.Frame(self.content, bg=C_BG)
            page.pack_propagate(False)
            if t['kind'] == 'embed':
                self._page_embed(page, t)
            else:
                self._page_custom_po(page, t)
            self.pages[t['key']] = page
        for page in self.pages.values():
            try:
                page.place(x=0, y=0, relwidth=1, relheight=1,
                           width=0, height=0)
                page.lower()
            except Exception:
                pass
        self._resize_job = None
        self._parked = False
        try:
            self.root.bind('<Configure>', self._on_root_resize, add='+')
        except Exception:
            pass

    def switch(self, key):
        if self.cur == key:
            return
        pend = self._preload_pending
        if pend:
            rest = [k for k in pend if k != key]
            self._preload_pending = None
            if rest:
                self.root.after(4000, self._arm_preload_from, rest)
        page = self.pages[key]
        try:
            page.place(x=0, y=0, relwidth=1, relheight=1,
                       width=0, height=0)
            page.lift()
        except Exception:
            pass
        self._highlight_nav(key)
        self.cur = key
        if key == 'home':
            self.refresh_source_status()
        elif key == 'settings':
            self.refresh_settings_status()
        if key in TOOLS_BY_KEY and TOOLS_BY_KEY[key]['kind'] == 'embed':
            self.root.after(60, lambda: self._ensure_embed(key))
        self._settle_page(key)

    def _settle_page(self, key):
        try:
            st = self.embed_state.get(key) or {}
            h = st.get('holder')
            if h is not None:
                h._last = None
                h.sync()
        except Exception:
            pass
        try:
            self.root.update_idletasks()
        except Exception:
            pass

    def _on_root_resize(self, e=None):
        if e is not None and getattr(e, 'widget', None) is not self.root:
            return
        try:
            if self._resize_job is not None:
                self.root.after_cancel(self._resize_job)
        except Exception:
            pass
        cur = getattr(self, 'cur', None)
        if not self._parked:
            self._parked = True
            for k, p in self.pages.items():
                if k != cur:
                    try:
                        p.place_forget()
                    except Exception:
                        pass
        try:
            self._resize_job = self.root.after(400, self._unpark_pages)
        except Exception:
            self._resize_job = None

    def _unpark_pages(self):
        self._resize_job = None
        self._parked = False
        cur = getattr(self, 'cur', None)
        for k, p in self.pages.items():
            try:
                p.place(x=0, y=0, relwidth=1, relheight=1,
                        width=0, height=0)
                if k == cur:
                    p.lift()
                else:
                    p.lower()
            except Exception:
                pass

    # ---------------- 后台预载
    def _warm_up(self, delay=0):
        """趁界面刚起来，在后台先把两笔固定开销付掉。"""
        self._warm_evt = threading.Event()

        def run():
            for mod in ('openpyxl', 'openpyxl.styles', 'openpyxl.utils',
                        'openpyxl.workbook', 'pandas', 'PIL', 'PIL.Image',
                        'PIL.ImageTk'):
                try:
                    if mod not in sys.modules:
                        __import__(mod)
                except Exception:
                    pass
            for k in list(_EMBED_SRC.keys()):
                try:
                    precompile_tool(k)
                except Exception:
                    pass
            try:
                self._warm_evt.set()
            except Exception:
                pass

        def go():
            try:
                threading.Thread(target=run, daemon=True).start()
            except Exception:
                try:
                    self._warm_evt.set()
                except Exception:
                    pass

        try:
            self.root.after(delay, go)
            self.root.after(8000, lambda: self._warm_evt.set())
        except Exception:
            go()

    def _arm_preload(self, delay=280):
        """把还没建的内嵌工具排进预载队列。"""
        if not self.cfg.get('preload_embeds', True):
            return
        self._preload_pending = [k for k, t in TOOLS_BY_KEY.items()
                                 if t.get('kind') == 'embed']
        if self._preload_pending:
            self.root.after(delay, self._preload_step)

    def _arm_preload_from(self, keys):
        if not self.cfg.get('preload_embeds', True):
            return
        self._preload_pending = [k for k in keys
                                 if (self.embed_state.get(k) or {}).get('app') is None]
        if self._preload_pending:
            self.root.after(200, self._preload_step)

    def _ui_yield(self, key):
        if self.cur == key:
            return
        try:
            self.root.update()
        except Exception:
            pass

    def _preload_step(self):
        pend = self._preload_pending
        if not pend:
            self._preload_pending = None
            return
        evt = getattr(self, '_warm_evt', None)
        if evt is not None and not evt.is_set():
            self.root.after(60, self._preload_step)
            return
        key = pend.pop(0)
        st = self.embed_state.get(key) or {}
        if st.get('app') is not None or self.cur == key:
            if pend:
                self.root.after(30, self._preload_step)
            else:
                self._preload_pending = None
            return
        self._preload_build(key)
        if self._preload_pending:
            self.root.after(150, self._preload_step)
        else:
            self._preload_pending = None

    def _preload_build(self, key):
        """★ v2.3：预载结束时按「当前页」决定 lift / lower。"""
        page = self.pages.get(key)
        st = self.embed_state.get(key) or {}
        if page is None or st.get('app') is not None or st.get('building'):
            return
        box = page.master
        try:
            bw, bh = int(box.winfo_width()), int(box.winfo_height())
        except Exception:
            return
        if bw < 80 or bh < 80:
            return
        st['building'] = True
        try:
            page.place(x=-6000, y=-6000, relwidth=1, relheight=1,
                       width=0, height=0)
            self._ensure_embed(key, True)
        except Exception:
            pass
        finally:
            st['building'] = False
            try:
                page.place(x=0, y=0, relwidth=1, relheight=1,
                           width=0, height=0)
                if self.cur == key:
                    page.lift()
                else:
                    page.lower()
            except Exception:
                pass

    # ---------------- 页头
    def _page_header(self, parent, title, subtitle=None, accent=C_PRIMARY, right=None,
                     icon=None, info=None):
        head = Card(parent, radius=14)
        head.pack(fill='x', padx=(PAGE_PAD, PAGE_PAD + GUTTER), pady=(14, 0))
        inner = tk.Frame(head, bg=C_CARD)
        inner.pack(fill='x', padx=CARD_INSET, pady=13)
        if icon:
            icon_tile(inner, icon, 19, accent, None, box=38).pack(side='left',
                                                                 padx=(0, 12))
        col = tk.Frame(inner, bg=C_CARD)
        col.pack(side='left', fill='x', expand=True)
        tk.Label(col, text=title, font=F_H1, bg=C_CARD, fg=C_TEXT).pack(anchor='w')
        if subtitle:
            tk.Label(col, text=subtitle, font=F_TINY, bg=C_CARD, fg=C_HINT,
                     anchor='w').pack(anchor='w', pady=(3, 0))
        if right is not None:
            right(inner)

        if info:
            panel = Card(parent, radius=12, fill=C_SOFT, border=C_BORDER)
            box = tk.Frame(panel, bg=C_SOFT)
            box.pack(fill='x', padx=CARD_INSET, pady=11)
            for line in info:
                r = tk.Frame(box, bg=C_SOFT)
                r.pack(fill='x', pady=1)
                tk.Label(r, text='·', font=F_SMALL, bg=C_SOFT, fg=C_HINT).pack(
                    side='left', padx=(0, 8))
                tk.Label(r, text=line, font=F_SMALL, bg=C_SOFT, fg=C_MUTED, anchor='w',
                         justify='left').pack(side='left', fill='x', expand=True)

            btn = sub_button(inner, '说明', None, icon='info', kind='ghost')

            def toggle(_e=None):
                if panel.winfo_ismapped():
                    panel.pack_forget()
                    btn.config(text='说明')
                else:
                    panel.pack(fill='x', padx=(PAGE_PAD, PAGE_PAD + GUTTER),
                               pady=(8, 0), after=head)
                    btn.config(text='收起')
            btn.config(command=toggle)
            btn.pack(side='right')
        return head

    def _status_line(self, parent, accent=C_PRIMARY):
        row = tk.Frame(parent, bg=C_CARD)
        row.pack(fill='x', padx=20, pady=(0, 12))
        return row

    # ================================================= 首页
    def _page_home(self, page):
        self._page_header(page, APP_NAME, icon='home')

        wrap, body, sync = scroll_area(page)
        wrap.pack(fill='both', expand=True, padx=14, pady=14)
        self.home_sync = sync

        grid = tk.Frame(body, bg=C_BG)
        grid.pack(fill='x')
        for i in range(len(TOOLS)):
            grid.grid_columnconfigure(i, weight=1, uniform='col')
        self.home_cards = {}
        for i, t in enumerate(TOOLS):
            c = Card(grid, radius=14, fill=C_CARD, border=C_BORDER)
            c.grid(row=0, column=i, sticky='nsew', padx=(0 if i == 0 else 10, 0))
            inner = tk.Frame(c, bg=C_CARD)
            inner.pack(fill='both', expand=True, padx=CARD_INSET, pady=17)
            icon_tile(inner, t['icon'], 22, t['accent'], None, box=44).pack(anchor='w')
            tk.Label(inner, text=t['name'], font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(
                anchor='w', pady=(13, 0))
            tk.Label(inner, text=t.get('short', ''), font=F_SMALL, bg=C_CARD, fg=C_MUTED,
                     wraplength=300, justify='left', anchor='w').pack(
                anchor='w', pady=(5, 0), fill='x')
            tk.Frame(inner, bg=C_CARD, height=26).pack(fill='x')
            self.home_cards[t['key']] = c

            bind_hover(c, lambda _w, cc=c, ac=t['accent']: cc.set_fill(C_CARD, ac),
                       lambda _w, cc=c: cc.set_fill(C_CARD, C_BORDER))
            bind_recursive(c, '<Button-1>', lambda _e, k=t['key']: self.switch(k))
            for w in (c, inner):
                try:
                    w.config(cursor='hand2')
                except Exception:
                    pass

        self.home_alert = Card(body, radius=12, fill=C_CHIP_ERR, border=C_BORDER)
        al = tk.Frame(self.home_alert, bg=C_CHIP_ERR)
        al.pack(fill='x', padx=14, pady=11)
        icon_label(al, 'info', 16, C_ERR, bg=C_CHIP_ERR).pack(side='left', padx=(0, 9))
        self.home_alert_lb = tk.Label(al, text='', font=F_SMALL, bg=C_CHIP_ERR, fg=C_ERR,
                                      anchor='w', justify='left')
        self.home_alert_lb.pack(side='left', fill='x', expand=True)
        sub_button(al, '去设置', lambda: self.switch('settings')).pack(side='right')

        self.refresh_source_status()

    def refresh_source_status(self):
        missing = [t for t in TOOLS
                   if not (has_embedded(t['key']) or find_tool_path(t, self.cfg))]
        self.ready_count = len(TOOLS) - len(missing)
        alert = getattr(self, 'home_alert', None)
        if alert is None:
            return
        try:
            if missing and self.cur == 'home':
                self.home_alert_lb.config(
                    text='找不到 %s 的原始脚本' % '、'.join(t['name'] for t in missing))
                if not alert.winfo_ismapped():
                    alert.pack(fill='x', pady=(12, 0))
            elif alert.winfo_ismapped():
                alert.pack_forget()
        except Exception:
            pass

    def refresh_sidebar_state(self):
        n = sum(1 for t in TOOLS
                if has_embedded(t['key']) or find_tool_path(t, self.cfg))
        if hasattr(self, 'lb_side_state'):
            self.lb_side_state.config(text='源码 %d / %d 就绪' % (n, len(TOOLS)),
                                      fg=C_HINT if n == len(TOOLS) else C_WARN)

    # ================================================= 内嵌型工具页
    def _page_embed(self, page, tool):
        key = tool['key']
        st = self.embed_state.setdefault(key, {'host': None, 'app': None,
                                               'ns': None, 'path': None})

        def right(inner):
            box = tk.Frame(inner, bg=C_CARD)
            box.pack(side='right')
            sub_button(box, '独立窗口', lambda: self.launch_external(key),
                       icon='external').pack(side='right', padx=(6, 0))
            sub_button(box, '重新加载', lambda: self.reload_embed(key),
                       icon='refresh').pack(side='right', padx=(6, 0))
            self._tool_pill(key, box, tool).pack(side='right', padx=(0, 10))

        info = ([tool['desc']] if tool.get('desc') else []) + list(tool.get('bullets') or [])
        self._page_header(page, tool['name'], None, tool['accent'], right,
                          icon=tool['icon'], info=info)

        area = tk.Frame(page, bg=C_BG)
        area.pack(fill='both', expand=True, padx=14, pady=(10, 14))
        st['area'] = area
        st['tool'] = tool
        st['holder'] = None
        st['placeholder'] = self._embed_placeholder(area, tool)

    def _tool_pill(self, key, parent, tool):
        holder = tk.Frame(parent, bg=C_CARD)
        p = pill(holder, 'idle')
        p.pack()
        st = self.embed_state.setdefault(key, {})
        st['pill'] = p
        return holder

    def _set_pill(self, key, text, kind):
        st = self.embed_state.get(key)
        if not st:
            return
        p = st.get('pill')
        if p is not None:
            pill_set(p, text, kind)

    def _embed_placeholder(self, area, tool, text=None):
        box = Card(area, radius=14)
        box.pack(fill='both', expand=True)
        inner = tk.Frame(box, bg=C_CARD)
        inner.place(relx=0.5, rely=0.44, anchor='center')
        icon_tile(inner, tool['icon'], 26, tool['accent'], None, box=52).pack()
        tk.Label(inner, text=text or '正在准备工作区…', font=F_TITLE, bg=C_CARD,
                 fg=C_TEXT2).pack(pady=(13, 0))
        return {'frame': box, 'inner': inner}

    def _ensure_embed(self, key, _force=False):
        """★ v2.3：屏幕外只做视觉归一；对齐/钉底全部挪到上屏之后。"""
        st = self.embed_state.get(key)
        if not st or st.get('app') is not None:
            return
        if st.get('building') and not _force:
            return
        tool = st['tool']
        path = find_tool_path(tool, self.cfg)
        if not path and not has_embedded(key):
            self._show_embed_error(key, '找不到原始脚本 %s' % tool['file'],
                                   '把 %s 放到「工具源码」文件夹，或在「设置」里指定它所在的目录。' % tool['file'])
            return
        st['path'] = path
        self._ui_yield(key)
        try:
            ns = load_tool_namespace(tool, path)
            entry = ns.get(tool['entry'])
            if entry is None:
                raise RuntimeError('源码里没有找到入口类 %s' % tool['entry'])

            if not self.cfg.get('dnd_in_embed'):
                for m in tool.get('disable_methods', []):
                    if hasattr(entry, m):
                        setattr(entry, m, _noop)

            holder = EmbedScroll(st['area'], bg=C_BG)
            holder.min_height = tool_min_height(tool, path)
            holder.place(x=-6000, y=-6000, relwidth=1, relheight=1)
            host = HostFrame(holder.inner, bg=C_BG)
            self._ui_yield(key)
            app = entry(host)
            host.pack(fill='both', expand=True)
            host.update_idletasks()
            self._ui_yield(key)

            ui = {'bars': 0, 'widgets': 0, 'strips': 0, 'badges': 0, 'rounds': 0,
                  'buttons': 0, 'clear_po': 0, 'fresh': 0, 'btn_fit': 0,
                  'sub_btns': 0, 'legend': 0, 'scroll': 0, 'btn_cols': 0,
                  'boxes': {}, 'dock': {}}

            # ==================== 屏幕外：只做视觉归一 ====================
            if self.cfg.get('hide_tool_bars', True):
                try:
                    ui['bars'] = len(strip_tool_bars(host, tool.get('bar_markers') or []))
                except Exception:
                    pass
            if self.cfg.get('unity_theme', True):
                try:
                    ui['strips'] = flatten_accent_strips(host)
                    mark_badge_labels(host)
                    mark_legend(host)
                    self._ui_yield(key)
                    ui['widgets'] = unify_widget_tree(host)
                    ui['rounds'] = round_tool_cards(host)
                    ui['badges'] = badge_headings(host, tool.get('accent', C_PRIMARY))
                    unify_badges(host, tool.get('accent', C_PRIMARY))
                    apply_ttk_theme()
                except Exception:
                    pass
            self._ui_yield(key)
            try:
                if self.cfg.get('unity_buttons', True):
                    ui['buttons'] = unify_primary_buttons(host)
                if key == 'bom':
                    ui['clear_po'] = inject_clear_pos(host, app)
                if self.cfg.get('unity_buttons', True):
                    ui['sub_btns'] = unify_tool_buttons(host)
                if self.cfg.get('fresh_tool_lists', True):
                    ui['fresh'] = reset_tool_lists(app, key)
                ui['legend'] = restyle_legend(host)
                ui['scroll'] = absorb_tool_scroll(app)
            except Exception:
                pass
            self._ui_yield(key)

            # ==================== 上屏（唯一一次可见变化） ====================
            ph = st.pop('placeholder', None)
            if ph:
                try:
                    ph['frame'].destroy()
                except Exception:
                    pass
            holder.place_forget()
            holder.pack(fill='both', expand=True)
            host.update_idletasks()

            # ============= 屏幕内：对齐 / 钉底 / 复检（同一 tick） =============
            try:
                ui['btn_fit'] = fit_tool_buttons(host)
            except Exception:
                pass
            ref = None
            try:
                ref = _ref_box(host)
                if ref is not None:
                    ui['boxes'] = align_tool_boxes(host, ref)
                    ui['dock'] = unify_bottom_dock(host, ref)
            except Exception:
                pass
            if self.cfg.get('unity_theme', True):
                try:
                    more = round_tool_cards(host)
                    if more:
                        ui['rounds'] = (ui.get('rounds') or 0) + more
                except Exception:
                    pass
            holder.watch(host)
            holder.autofit(host)
            holder.sync()
            self._ui_yield(key)
            try:
                ui['rounds2'] = refresh_rounds(host)
            except Exception:
                pass
            try:
                if ref is not None:
                    ui['boxes2'] = align_tool_boxes(host, ref)
                    ui['dock2'] = unify_bottom_dock(host, ref)
                    ui['btn_fit'] = (ui.get('btn_fit') or 0) + fit_tool_buttons(host)
                    ui['rounds3'] = refresh_rounds(host)
            except Exception:
                pass
            self._ui_yield(key)
            try:
                ui['btn_cols'] = align_btn_columns(host)
            except Exception:
                pass
            try:
                ui['pin'] = pin_tool_scroll(app, holder, host)
            except Exception:
                pass

            st['holder'], st['ns'], st['app'], st['host'] = holder, ns, app, host
            st['ui'] = ui
            st['needs'] = (host.winfo_reqheight(), holder.canvas.winfo_height())
            self._set_pill(key, '内嵌运行中', 'ok')
            self.refresh_source_status()
            self.refresh_sidebar_state()
        except Exception:
            tb = traceback.format_exc()
            self._show_embed_error(key, '加载失败', tb)
            try:
                self.log_to('home', tb)
            except Exception:
                pass

    def _show_embed_error(self, key, title, detail):
        st = self.embed_state.get(key)
        if not st:
            return
        self._set_pill(key, '未就绪', 'err')
        ph = st.get('placeholder')
        if not ph:
            return
        try:
            ph['inner'].destroy()
        except Exception:
            pass
        box = ph['frame']
        head = tk.Frame(box, bg=C_CARD)
        head.pack(fill='x', padx=16, pady=(16, 2))
        icon_label(head, 'info', 18, C_ERR, bg=C_CARD).pack(side='left', padx=(0, 9))
        tk.Label(head, text=title, font=F_TITLE, bg=C_CARD, fg=C_ERR,
                 anchor='w').pack(side='left')
        actions = tk.Frame(box, bg=C_CARD)
        actions.pack(fill='x', padx=16, pady=(12, 10))
        sub_button(actions, '重试加载', lambda: self.reload_embed(key),
                   icon='refresh').pack(side='left', padx=(0, 6))
        sub_button(actions, '去「设置」指定目录', lambda: self.switch('settings'),
                   icon='folder').pack(side='left')
        detail = (detail or '').strip()
        if '\n' in detail:
            txt = scrolledtext.ScrolledText(box, height=10, font=F_MONO, bg=C_SOFT,
                                            fg=C_ERR, relief='flat', bd=0, wrap='word',
                                            highlightthickness=1,
                                            highlightbackground=C_BORDER)
            txt.pack(fill='both', expand=True, padx=16, pady=(0, 16))
            txt.insert('1.0', detail)
            txt.config(state='disabled')
        else:
            tk.Label(box, text=detail, font=F_TEXT, bg=C_CARD, fg=C_TEXT2, justify='left',
                     anchor='w', wraplength=780).pack(fill='x', padx=16, pady=(0, 16))

    def log_to(self, key, text):
        pass

    def reload_embed(self, key):
        st = self.embed_state.get(key)
        if not st:
            return
        for attr in ('holder', 'host'):
            w = st.get(attr)
            if w is not None:
                try:
                    w.destroy()
                except Exception:
                    pass
                st[attr] = None
        ph = st.get('placeholder')
        if ph:
            try:
                ph['frame'].destroy()
            except Exception:
                pass
        clear_ns_cache()
        st.update({'app': None, 'ns': None, 'path': None})
        ph = self._embed_placeholder(st['area'], st['tool'], '正在重新加载…')
        st['placeholder'] = ph
        try:
            ph['frame'].pack(fill='both', expand=True)
        except Exception:
            pass
        self._set_pill(key, '重新加载中', 'busy')
        self.root.after(60, lambda: self._ensure_embed(key))

    def launch_external(self, key):
        tool = TOOLS_BY_KEY[key]
        path = find_tool_path(tool, self.cfg)
        if not path:
            messagebox.showwarning('提示', '找不到 %s，请先在「设置」里指定目录。' % tool['file'], parent=self.root)
            return
        try:
            if getattr(sys, 'frozen', False):
                cmd = [sys.executable, '--run-tool', key]
            else:
                cmd = [sys.executable, os.path.abspath(__file__), '--run-tool', key]
            flags = 0
            if WINDOWS and not getattr(sys, 'frozen', False):
                flags = 0x08000000
            subprocess.Popen(cmd, cwd=os.path.dirname(path), creationflags=flags)
        except Exception as e:
            messagebox.showerror('启动失败', '%r' % (e,), parent=self.root)

    # ================================================= 研发订单清洗（自建页）
    def _page_custom_po(self, page, tool):
        info = ([tool['desc']] if tool.get('desc') else []) + list(tool.get('bullets') or [])
        self._page_header(page, tool['name'], None, tool['accent'],
                          icon=tool['icon'], info=info)

        body = tk.Frame(page, bg=C_BG)
        body.pack(fill='both', expand=True, padx=(PAGE_PAD, PAGE_PAD + GUTTER), pady=14)

        # —— 1 选文件
        c1 = Card(body, radius=14)
        c1.pack(fill='x')
        r = tk.Frame(c1, bg=C_CARD)
        r.pack(fill='x', padx=CARD_INSET, pady=(13, 10))
        step_badge(r, 1, tool['accent']).pack(side='left')
        tk.Label(r, text='选择待清洗的 Excel', font=F_TITLE, bg=C_CARD,
                 fg=C_TEXT).pack(side='left', padx=(9, 7))
        tk.Label(r, text='.xlsx / .xls · 可多选', font=F_TINY, bg=C_CARD,
                 fg=C_HINT).pack(side='left')
        sub_button(r, '清空', self.po_clear).pack(side='right')
        sub_button(r, '添加目录', self.po_add_dir, icon='folder').pack(side='right',
                                                                     padx=(6, 0))
        sub_button(r, '浏览文件', self.po_add_files, icon='folder', padx=16).pack(
            side='right', padx=(6, 0))

        lw = Card(c1, radius=10, fill=C_SOFT, border=C_BORDER, height=134)
        lw.pack(fill='x', padx=CARD_INSET, pady=(0, 16))
        lw.pack_propagate(False)
        sb = ttk.Scrollbar(lw, orient='vertical', style='Thin.Vertical.TScrollbar')
        self.po_lb = tk.Listbox(lw, height=6, font=F_SMALL, bg=C_SOFT, fg=C_TEXT2,
                                relief='flat', bd=0, activestyle='none',
                                yscrollcommand=sb.set, highlightthickness=0,
                                selectbackground=C_SEL, selectforeground=C_TEXT)
        sb.config(command=self.po_lb.yview)
        sb.pack(side='right', fill='y', padx=(0, 4), pady=4)
        self.po_lb.place(x=12, y=4, relwidth=1, relheight=1, width=-26, height=-8)

        # —— 2 输出
        c2 = Card(body, radius=14)
        c2.pack(fill='x', pady=(12, 0))
        r2 = tk.Frame(c2, bg=C_CARD)
        r2.pack(fill='x', padx=CARD_INSET, pady=14)
        step_badge(r2, 2, tool['accent']).pack(side='left')
        tk.Label(r2, text='输出目录', font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(
            side='left', padx=(9, 7))
        tk.Label(r2, text='默认与原始脚本一致', font=F_TINY, bg=C_CARD,
                 fg=C_HINT).pack(side='left')
        sub_button(r2, '打开目录', self.po_open_out, icon='folder').pack(side='right')
        sub_button(r2, '更改', self.po_choose_out).pack(side='right', padx=(6, 0))
        self.var_po_out = tk.StringVar(value=self.cfg.get('po_out_dir')
                                       or tool.get('default_out', ''))
        fw = Card(r2, radius=9, fill=C_SOFT, border=C_BORDER, height=32, width=380)
        fw.pack(side='left', fill='x', expand=True, padx=(16, 0))
        fw.pack_propagate(False)
        tk.Entry(fw, textvariable=self.var_po_out, font=F_SMALL, bg=C_SOFT, fg=C_TEXT2,
                 relief='flat', highlightthickness=0, bd=0).place(
            x=10, y=4, relwidth=1, relheight=1, width=-20, height=-8)

        # —— 执行栏（钉在**最底部**）
        dock = Card(body, radius=14, height=DOCK_H)
        dock.pack(side='bottom', fill='x', pady=(12, 0))
        dock.pack_propagate(False)
        _dock_register(dock)
        di = tk.Frame(dock, bg=C_CARD)
        di.pack(fill='both', expand=True, padx=CARD_INSET, pady=DOCK_PADY)
        self.po_btn = primary_button(di, '开始清洗', self.po_run, icon='play',
                                     radius=10, width=MAIN_BTN_SIZE[0],
                                     height=MAIN_BTN_SIZE[1], align='center')
        self.po_btn.pack(side='right')
        left = tk.Frame(di, bg=C_CARD)
        left.pack(side='left', fill='both', expand=True, padx=(0, DOCK_GAP))
        self.po_prog = ttk.Progressbar(left, orient='horizontal', mode='determinate',
                                       style='Custom.Horizontal.TProgressbar')
        self.po_prog.pack(side='bottom', fill='x', pady=(DOCK_GAP // 2, 0))
        hint = tk.Frame(left, bg=C_CARD)
        hint.pack(side='top', fill='x', pady=(0, 4))
        tk.Label(hint, text='按文件名 / sheet 名自动分流', font=F_TINY, bg=C_CARD,
                 fg=C_HINT, anchor='w').pack(side='left')
        tk.Label(hint, text='上海 · 仪征 · 合肥 · 委外', font=F_TINY, bg=C_CARD,
                 fg=C_MUTED, anchor='w').pack(side='left', padx=(10, 0))
        self.po_status = tk.Label(left, text='选好文件后点「开始清洗」', font=F_SMALL,
                                  bg=C_CARD, fg=C_MUTED, anchor='w')
        self.po_status.pack(side='top', fill='x')

        # —— 3 按供应商拆分导出（★ v2.3.1 新增）
        c3 = Card(body, radius=14)
        c3.pack(fill='x', pady=(12, 0))
        h3 = tk.Frame(c3, bg=C_CARD)
        h3.pack(fill='x', padx=CARD_INSET, pady=(13, 8))
        step_badge(h3, 3, tool['accent']).pack(side='left')
        tk.Label(h3, text='按供应商拆分导出', font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(
            side='left', padx=(9, 7))
        tk.Label(h3, text='账套按序合并 · 一供一表', font=F_TINY, bg=C_CARD,
                 fg=C_HINT).pack(side='left')
        self.btn_sup_export = sub_button(h3, '按供应商导出', self._sup_export,
                                         icon='play', kind='primary', padx=16)
        self.btn_sup_export.pack(side='right')
        self.btn_sup_export.config(state='disabled')

        self.sup_box = tk.Frame(c3, bg=C_CARD)
        self.sup_box.pack(fill='x', padx=CARD_INSET, pady=(0, 14))
        sup_row = tk.Frame(self.sup_box, bg=C_CARD)
        sup_row.pack(fill='x')
        tk.Label(sup_row, text='选择供应商：', font=F_SMALL, bg=C_CARD,
                 fg=C_MUTED).pack(side='left', padx=(0, 8), pady=5)
        # ★ v2.3.7：面板改为在 sup_box 里**作为第二行向下展开**（不再是独立小窗）
        self.sup_dropdown = MultiSelectDropdown(
            sup_row, placeholder='请先清洗数据',
            on_change=self._sup_on_change, panel_parent=self.sup_box)
        self.sup_dropdown.frame.pack(side='left', fill='x', expand=True)
        self.sup_hint = tk.Label(sup_row, text='（清洗完成后列出全部供应商，默认全选）',
                                 font=F_TINY, bg=C_CARD, fg=C_HINT)
        self.sup_hint.pack(side='left', padx=(10, 0))

        # —— 4 日志
        c4 = Card(body, radius=14)
        c4.pack(fill='both', expand=True, pady=(12, 0))
        h = tk.Frame(c4, bg=C_CARD)
        h.pack(fill='x', padx=CARD_INSET, pady=(13, 8))
        step_badge(h, 4, tool['accent']).pack(side='left')
        tk.Label(h, text='运行日志', font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(
            side='left', padx=(9, 0))
        sub_button(h, '清空', lambda: self.po_log_widget.delete('1.0', 'end')).pack(
            side='right')
        lw4 = Card(c4, radius=10, fill=C_SOFT, border=C_BORDER)
        lw4.pack(fill='both', expand=True, padx=CARD_INSET, pady=(0, 16))
        sb4 = ttk.Scrollbar(lw4, orient='vertical', style='Thin.Vertical.TScrollbar')
        self.po_log_widget = tk.Text(lw4, height=8, font=F_MONO, bg=C_SOFT, fg=C_TEXT2,
                                     relief='flat', bd=0, wrap='word', highlightthickness=0,
                                     yscrollcommand=sb4.set)
        sb4.config(command=self.po_log_widget.yview)
        sb4.pack(side='right', fill='y', padx=(0, 3), pady=4)
        self.po_log_widget.place(x=12, y=6, relwidth=1, relheight=1, width=-26, height=-12)
        self.po_files = [p for p in self.cfg.get('po_files', []) if os.path.exists(p)]
        for p in self.po_files:
            self.po_lb.insert('end', p)
        self.po_log('就绪。选择本周导出的订单表（文件名或 sheet 名里带 上海/仪征/合肥/委外 即可自动分类）。')

    def po_log(self, text):
        try:
            self.po_log_widget.insert('end', text + '\n')
            self.po_log_widget.see('end')
        except Exception:
            pass

    def po_add_files(self):
        ps = filedialog.askopenfilenames(title='选择需要清洗的订单 Excel（可多选）',
                                         filetypes=[('Excel', '*.xlsx *.xls'), ('所有文件', '*.*')],
                                         parent=self.root)
        self._po_add(list(ps))

    def po_add_dir(self):
        d = filedialog.askdirectory(title='选择目录（该目录下所有 Excel 都会被加入）', parent=self.root)
        if not d:
            return
        got = []
        try:
            for f in sorted(os.listdir(d)):
                if f.lower().endswith(('.xlsx', '.xls')) and not f.startswith('~$'):
                    got.append(os.path.join(d, f))
        except Exception as e:
            messagebox.showerror('读取失败', '%r' % (e,), parent=self.root)
            return
        self._po_add(got)

    def _po_add(self, paths):
        n = 0
        for p in paths:
            if p and p not in self.po_files:
                self.po_files.append(p)
                self.po_lb.insert('end', p)
                n += 1
        if n:
            self.po_status.config(text='已选择 %d 个文件' % len(self.po_files))
            self.po_log('[文件] 新增 %d 个（合计 %d 个）' % (n, len(self.po_files)))

    def po_clear(self):
        self.po_files = []
        self.po_lb.delete(0, 'end')
        self.po_status.config(text='已清空')

    def po_choose_out(self):
        d = filedialog.askdirectory(title='选择输出目录', parent=self.root)
        if d:
            self.var_po_out.set(d)

    def po_open_out(self):
        d = self.var_po_out.get().strip()
        if d and os.path.isdir(d):
            try:
                os.startfile(d)
            except Exception:
                pass
        else:
            messagebox.showinfo('提示', '目录还不存在，清洗完成后会自动创建。', parent=self.root)

    def po_run(self):
        tool = TOOLS_BY_KEY['po']
        path = find_tool_path(tool, self.cfg)
        if not path:
            messagebox.showwarning('提示', '找不到 %s，请先在「设置」里指定目录。' % tool['file'], parent=self.root)
            return
        if not self.po_files:
            messagebox.showwarning('提示', '请先选择需要清洗的订单文件。', parent=self.root)
            return
        out = self.var_po_out.get().strip()
        if not out:
            messagebox.showwarning('提示', '请先指定输出目录。', parent=self.root)
            return

        self.cfg['po_out_dir'] = out
        self.cfg['po_files'] = list(self.po_files)
        save_config(self.cfg)

        self.po_btn.config(state='disabled', text='清洗中…')
        self.po_prog.config(value=0, maximum=max(len(self.po_files), 1))
        self.po_log('\n=========== 开始清洗 %d 个文件 ===========' % len(self.po_files))
        threading.Thread(target=self._po_worker, args=(tool, path, list(self.po_files), out),
                         daemon=True).start()

    def _po_worker(self, tool, path, files, out_dir):
        """复用原始脚本里的处理函数（不改它的代码，只调用它的函数）。"""
        try:
            ns = load_tool_namespace(tool, path)
        except Exception as e:
            self.post(self._po_done, False, '加载原始脚本失败：%r' % (e,))
            return
        try:
            import pandas as pd
        except Exception as e:
            self.post(self._po_done, False, '本机缺少 pandas，无法清洗：%r' % (e,))
            return

        order = ['上海', '仪征', '仪征委外', '合肥', '合肥委外']
        bucket = {k: [] for k in order}
        match_type = ns['match_table_type']
        clean_table = ns['clean_table']
        fmt_ws = ns['format_worksheet']

        total = len(files)
        for idx, fp in enumerate(files, start=1):
            name = os.path.basename(fp)
            self.post(self.po_log, '[%d/%d] 读取 %s' % (idx, total, name))
            ftype = match_type(name)
            try:
                sheets = pd.ExcelFile(fp).sheet_names
            except Exception as e:
                self.post(self.po_log, '  ! 打开失败，跳过：%r' % (e,))
                continue
            for sh in sheets:
                mt = match_type(sh) or ftype
                if not mt:
                    continue
                try:
                    df = pd.read_excel(fp, sheet_name=sh, skiprows=1)
                except Exception:
                    continue
                if df is None or df.empty:
                    continue
                df.columns = df.columns.astype(str).str.strip()
                try:
                    cleaned = clean_table(df, mt)
                except Exception as e:
                    self.post(self.po_log, '  ! 清洗 %s 出错：%r' % (sh, e))
                    continue
                if not cleaned.empty:
                    bucket[mt].append(cleaned)
                    self.post(self.po_log, '  + %s / %s：%d 行' % (name, sh, len(cleaned)))
            self.post(self.po_prog.config, {'value': idx})

        if not any(bucket.values()):
            self.post(self._po_done, False, '没有提取到符合条件的数据（检查：是否最近 7 天、是否研发部门）。')
            return

        # ★ v2.3.1：把各账套 concat 后存到实例上，供「按供应商导出」使用
        try:
            self._last_bucket = {
                tag: (pd.concat(bucket[tag], ignore_index=True) if bucket[tag] else None)
                for tag in order
            }
        except Exception:
            self._last_bucket = None

        try:
            os.makedirs(out_dir, exist_ok=True)
            out_path = os.path.join(out_dir, '%s研发订单.xlsx' % datetime_now_str())
            with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
                for sn in order:
                    if bucket[sn]:
                        merged = pd.concat(bucket[sn], ignore_index=True)
                        merged.to_excel(writer, sheet_name=sn, index=False)
                        fmt_ws(writer.sheets[sn])
                        self.post(self.po_log, '  → sheet「%s」%d 行' % (sn, len(merged)))
        except Exception as e:
            self.post(self._po_done, False, '写出 Excel 失败：%r' % (e,))
            return
        self.post(self._po_done, True, out_path)

    def _po_done(self, ok, payload):
        self.po_btn.config(state='normal', text='开始清洗')
        if ok:
            self.po_prog.config(value=self.po_prog['maximum'])
            self.po_status.config(text='✓ 完成：%s' % os.path.basename(payload))
            self.po_log('=========== 完成 ===========')
            self.po_log('输出：%s' % payload)
            # ★ v2.3.1：清洗成功后渲染供应商列表
            try:
                self._render_supplier_choices()
            except Exception:
                pass
            if messagebox.askyesno('完成', '已生成：\n%s\n\n现在打开输出目录吗？' % payload, parent=self.root):
                try:
                    os.startfile(os.path.dirname(payload))
                except Exception:
                    pass
        else:
            self.po_status.config(text='✗ 未完成')
            self.po_log('！' + payload)
            messagebox.showwarning('未完成', payload, parent=self.root)

    # ================================================= 按供应商拆分导出
    def _render_supplier_choices(self):
        """清洗完成后：把所有账套里出现过的供应商塞进下拉筛选器，并打日志。"""
        dropdown = getattr(self, 'sup_dropdown', None)
        if dropdown is None:
            return
        ORDER = ('上海', '仪征', '仪征委外', '合肥', '合肥委外')
        sups = set()
        bucket = getattr(self, '_last_bucket', None) or {}
        for tag in ORDER:
            df = bucket.get(tag)
            if df is None or df.empty:
                continue
            col = _find_supplier_col(df)
            if col is None:
                self.po_log('  ⚠ 账套「%s」里没有找到供应商列（列名：%s）'
                            % (tag, '、'.join(map(str, list(df.columns)[:8]))))
                continue
            n_sup = 0
            for v in df[col].astype(str).str.strip().unique():
                if v and v.lower() not in ('nan', 'none', ''):
                    sups.add(v)
                    n_sup += 1
            self.po_log('  · 账套「%s」：%d 行，%d 个供应商（列名：%s）'
                        % (tag, len(df), n_sup, col))

        if not sups:
            dropdown.set_values([], auto_select_all=False)
            self.btn_sup_export.config(state='disabled', text='按供应商导出')
            try:
                self.sup_hint.config(text='（本次清洗结果里没有识别到供应商列）', fg=C_WARN)
            except Exception:
                pass
            return
        dropdown.set_values(sorted(sups), auto_select_all=True)
        try:
            self.sup_hint.config(text='（共 %d 个供应商，默认全选）' % len(sups), fg=C_HINT)
        except Exception:
            pass
        self.btn_sup_export.config(state='normal', text='按供应商导出')

    def _sup_on_change(self, selected):
        """下拉选择变化时：更新导出按钮的文字提示。"""
        try:
            n = len(selected)
            self.btn_sup_export.config(
                text=('按供应商导出（%d）' % n) if n else '按供应商导出')
        except Exception:
            pass

    def _sup_export(self):
        bucket = getattr(self, '_last_bucket', None)
        if not bucket:
            messagebox.showwarning('提示', '请先点「开始清洗」生成清洗结果。', parent=self.root)
            return
        dropdown = getattr(self, 'sup_dropdown', None)
        if dropdown is None:
            return
        sups = dropdown.get_selected()
        if not sups:
            messagebox.showwarning('提示', '请至少选择一个供应商。', parent=self.root)
            return
        out = self.var_po_out.get().strip()
        if not out:
            messagebox.showwarning('提示', '请先指定输出目录。', parent=self.root)
            return
        try:
            os.makedirs(out, exist_ok=True)
        except Exception as e:
            messagebox.showerror('错误', '无法创建输出目录：%r' % (e,), parent=self.root)
            return

        self.btn_sup_export.config(state='disabled', text='导出中…')
        self.po_log('\n=========== 按供应商导出 %d 个 ===========' % len(sups))

        def _worker():
            try:
                path = export_by_supplier(
                    bucket, out, sups,
                    on_log=lambda m: self.post(self.po_log, m))
                self.post(self._sup_export_done, True, path)
            except Exception as e:
                self.post(self._sup_export_done, False, '%r' % (e,))

        threading.Thread(target=_worker, daemon=True).start()

    def _sup_export_done(self, ok, payload):
        self.btn_sup_export.config(state='normal', text='按供应商导出')
        if ok:
            files = payload or []
            self.po_log('=========== 供应商导出完成（%d 个文件）===========' % len(files))
            for f in files:
                self.po_log('  · %s' % os.path.basename(f))
            if files:
                head = files[0] if len(files) == 1 else (
                    '%s\n... 共 %d 个文件' % (os.path.basename(files[0]), len(files)))
                if messagebox.askyesno('完成',
                                       '已生成：\n%s\n\n现在打开目录吗？' % head,
                                       parent=self.root):
                    try:
                        os.startfile(os.path.dirname(files[0]))
                    except Exception:
                        pass
        else:
            self.po_log('！供应商导出失败：%s' % payload)
            messagebox.showerror('失败', '按供应商导出失败：\n%s' % payload,
                                 parent=self.root)

    # ================================================= 设置页
    def _page_settings(self, page):
        self._page_header(page, '设置', icon='sliders')
        wrap, body, sync = scroll_area(page)
        wrap.pack(fill='both', expand=True, padx=14, pady=14)
        self.settings_sync = sync

        c1 = Card(body, radius=14)
        c1.pack(fill='x')
        i1 = tk.Frame(c1, bg=C_CARD)
        i1.pack(fill='x', padx=CARD_INSET, pady=(14, 15))
        h1 = tk.Frame(i1, bg=C_CARD)
        h1.pack(fill='x')
        tk.Label(h1, text='工具源码', font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(side='left')
        sub_button(h1, '重新扫描', self.cfg_rescan, icon='refresh',
                   kind='ghost').pack(side='right')
        self.set_rows = tk.Frame(i1, bg=C_CARD)
        self.set_rows.pack(fill='x', pady=(11, 0))
        self.var_prefer_ext = tk.BooleanVar(value=self.cfg.get('prefer_external_source', False))
        tgr = tk.Frame(i1, bg=C_CARD)
        tgr.pack(fill='x', pady=(10, 0))
        _Toggle(tgr, '优先读取外部脚本（关=用一体化内联源码，改原始 .py 不再同步）',
                self.var_prefer_ext, command=self._toggle_prefer_ext).pack(anchor='w')

        c2 = Card(body, radius=14)
        c2.pack(fill='x', pady=(12, 0))
        i2 = tk.Frame(c2, bg=C_CARD)
        i2.pack(fill='x', padx=CARD_INSET, pady=(14, 15))
        tk.Label(i2, text='主题', font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(anchor='w')
        row = tk.Frame(i2, bg=C_CARD)
        row.pack(anchor='w', pady=(12, 0))
        self._build_theme_choices(row)

        tk.Label(body, text='%s %s   ·   配置文件 %s' % (APP_NAME, APP_VERSION, CONFIG_PATH),
                 font=F_TINY, bg=C_BG, fg=C_HINT, anchor='w').pack(fill='x', pady=(14, 8))
        rowb = tk.Frame(body, bg=C_BG)
        rowb.pack(anchor='w')
        sub_button(rowb, '打开配置目录', self.open_cfg_dir, icon='folder').pack(
            side='left', padx=(0, 6))
        sub_button(rowb, '生成打包配置', self.prepare_pack).pack(side='left')

        self.refresh_settings_status()

    def _build_theme_choices(self, parent):
        for w in parent.winfo_children():
            w.destroy()
        cur = self.cfg.get('theme', 'light')
        for value, label in (('light', '浅色'), ('dark', '深色')):
            self._theme_choice(parent, value, label, value == cur)

    def _theme_choice(self, parent, value, label, selected):
        cell = tk.Frame(parent, bg=C_CARD, cursor='hand2')
        cell.pack(side='left', padx=(0, 14))
        prev = _theme_preview(cell, value == 'dark', selected)
        prev.pack()
        tk.Label(cell, text=label, font=F_SMALL, bg=C_CARD,
                 fg=C_TEXT if selected else C_MUTED).pack(pady=(7, 0))
        bind_recursive(cell, '<Button-1>', lambda _e, v=value: self.apply_theme(v))

    def refresh_settings_status(self):
        holder = getattr(self, 'set_rows', None)
        if holder is not None:
            for w in holder.winfo_children():
                w.destroy()
            for t in TOOLS:
                p = find_tool_path(t, self.cfg)
                emb = has_embedded(t['key'])
                ok = bool(emb or p)
                r = tk.Frame(holder, bg=C_CARD)
                r.pack(fill='x', pady=3)
                tk.Label(r, text='●', font=('Arial', 7), bg=C_CARD,
                         fg=C_OK if ok else C_ERR).pack(side='left', padx=(0, 8))
                tk.Label(r, text=t['name'], font=F_SMALL, bg=C_CARD, fg=C_TEXT2,
                         width=13, anchor='w').pack(side='left')
                tip = ('外部脚本 %s' % p) if p else (
                    '内联源码（未在磁盘找到 %s，资源可能缺）' % t['file'])
                tk.Label(r, text=tip, font=F_TINY, bg=C_CARD,
                         fg=C_HINT if ok else C_ERR, anchor='w').pack(side='left', fill='x',
                                                                      expand=True)
                if not p:
                    sub_button(r, '指定目录', self.cfg_add_dir, padx=9).pack(side='right')
        self.refresh_source_status()
        self.refresh_sidebar_state()

    def _toggle_prefer_ext(self):
        global _PREFER_EXTERNAL
        on = bool(self.var_prefer_ext.get())
        self.cfg['prefer_external_source'] = on
        _PREFER_EXTERNAL = on
        save_config(self.cfg)
        clear_ns_cache()
        self.refresh_settings_status()
        for t in TOOLS:
            if t['kind'] == 'embed' and self.embed_state.get(t['key'], {}).get('app'):
                self.reload_embed(t['key'])

    def cfg_add_dir(self):
        d = filedialog.askdirectory(title='选择包含原始脚本的目录', parent=self.root)
        if not d:
            return
        dirs = self.cfg.setdefault('tool_dirs', [])
        if d not in dirs:
            dirs.insert(0, d)
        self.cfg_save(quiet=True)
        clear_ns_cache()
        self.refresh_settings_status()

    def cfg_rescan(self):
        clear_ns_cache()
        self.refresh_settings_status()
        for t in TOOLS:
            if t['kind'] == 'embed' and self.embed_state.get(t['key'], {}).get('app'):
                self.reload_embed(t['key'])

    def _collect_cfg(self):
        return self.cfg

    def cfg_save(self, quiet=True):
        self._collect_cfg()
        save_config(self.cfg)
        self.refresh_sidebar_state()
        if not quiet:
            messagebox.showinfo('已保存', '设置已保存到：\n%s' % CONFIG_PATH, parent=self.root)

    def open_cfg_dir(self):
        try:
            os.startfile(CONFIG_DIR)
        except Exception as e:
            messagebox.showerror('打开失败', '%r' % (e,), parent=self.root)

    def prepare_pack(self):
        n = prepare_tools_folder(self.cfg)
        spec_path = make_spec()
        messagebox.showinfo('完成',
                            'v1.9 已把源码内联进本文件，这里只需收集资源：\n'
                            '已把 %d 个资源文件收集到：\n%s\n\n并生成打包配置：\n%s\n\n'
                            '接下来只需在命令行执行：\npyinstaller %s'
                            % (n, os.path.join(BASE_DIR, '工具源码'), spec_path,
                               os.path.basename(spec_path)), parent=self.root)
        self.refresh_settings_status()


def datetime_now_str():
    from datetime import datetime
    return datetime.now().strftime('%Y.%m.%d')


# ═══════════════════════════════════════════════════════════════════════════
# 【第 3/4 批到此结束】
# 第 4/4 批从 `# ===== 打包辅助` 开始，到文件末尾（main / __main__ 入口）。
# ═══════════════════════════════════════════════════════════════════════════
# ------------------------------------------------------------------ 打包辅助
def _detect_assets(tool, path=None):
    """从源文件里扫出它自己会去读的同目录资源（图标/配置等）。"""
    got = set()
    src = None
    try:
        src = embedded_source(tool['key'])
    except Exception:
        src = None
    if src is None and path and os.path.isfile(path):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                src = f.read()
        except Exception:
            return got
    for m in re.finditer(
            r'os\.path\.join\(\s*(?:RESOURCE_DIR|BASE_DIR)\s*,\s*["\']([^"\']+)["\']',
            src or ''):
        got.add(m.group(1))
    return got


def prepare_tools_folder(cfg=None, dst=None):
    """把三个原始脚本（及其同目录资源）复制到「工具源码」目录，方便打包进 exe。"""
    cfg = cfg or load_config()
    dst = dst or os.path.join(BASE_DIR, '工具源码')
    os.makedirs(dst, exist_ok=True)
    import shutil
    n = 0
    for t in TOOLS:
        p = find_tool_path(t, cfg)
        names = set(t.get('assets', [])) | _detect_assets(t, p)
        for name in names:
            for d in [os.path.dirname(p)] if p else []:
                s = os.path.join(d, name)
                if os.path.exists(s):
                    try:
                        shutil.copy2(s, os.path.join(dst, name))
                        n += 1
                    except Exception:
                        pass
                    break
    for name in ('calculator_hd.png', 'calculator_hd.ico'):
        for d in _search_dirs(cfg):
            s = os.path.join(d, name)
            if os.path.exists(s):
                try:
                    shutil.copy2(s, os.path.join(dst, name))
                except Exception:
                    pass
                break
    return n


def make_spec(dst=None):
    """生成 PyInstaller 的 .spec：把「工具源码」整体打进 exe，方便换电脑部署。"""
    script = os.path.abspath(__file__).replace('\\', '/')
    tools_dir = os.path.join(BASE_DIR, '工具源码')
    datas = []
    if os.path.isdir(tools_dir):
        datas.append("(r'%s', '工具源码')" % tools_dir.replace('\\', '/'))
    icon = ''
    try:
        cand = resolve_app_ico(BASE_DIR)
        if cand and os.path.exists(cand):
            icon = os.path.abspath(cand).replace('\\', '/')
    except Exception:
        icon = ''
    spec = """# -*- mode: python ; coding: utf-8 -*-
# 由 研发工具箱.py --make-spec 自动生成；直接执行：pyinstaller %s.spec
a = Analysis(
    [r'%s'],
    pathex=[r'%s'],
    binaries=[],
    datas=[%s],
    hiddenimports=['pandas', 'openpyxl', 'PIL', 'PIL.Image', 'PIL.ImageTk', 'ctypes'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='%s',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None%s,
)
""" % (APP_NAME, script, BASE_DIR.replace('\\', '/'), ', '.join(datas), APP_NAME,
       (",\n    icon=r'%s'" % icon) if icon else '')
    dst = dst or os.path.join(BASE_DIR, '%s.spec' % APP_NAME)
    with open(dst, 'w', encoding='utf-8') as f:
        f.write(spec)
    return dst


# ------------------------------------------------------------------ 独立窗口入口
def run_tool_standalone(key):
    """`--run-tool <key>`：像单独运行那个脚本一样，把原工具开在自己的窗口里。"""
    tool = TOOLS_BY_KEY.get(key)
    if not tool:
        return 2
    cfg = load_config()
    path = find_tool_path(tool, cfg)
    if not path and not has_embedded(key):
        _fatal('找不到 %s\n\n请把它放到「%s」文件夹，或用 --tool-dir 指定目录。'
               % (tool['file'], os.path.join(BASE_DIR, '工具源码')))
        return 3
    try:
        ns = load_tool_namespace(tool, path)
        if tool['kind'] == 'embed':
            root = tk.Tk()
            ns[tool['entry']](root)
            root.mainloop()
        else:
            ns['main']()
    except Exception:
        _fatal(traceback.format_exc()[-2000:])
        return 1
    return 0


def _fatal(msg):
    """CLI 入口的收尾提示：**只有可交互终端才弹模态框**。"""
    headless = bool(os.environ.get('RD_TOOLBOX_NO_DIALOG'))
    if not headless:
        try:
            headless = (sys.stdin is None) or (not sys.stdin.isatty())
        except Exception:
            headless = True
    if headless:
        try:
            sys.stderr.write(msg + '\n')
        except Exception:
            pass
        return
    try:
        import tkinter.messagebox as mb
        r = tk.Tk()
        r.withdraw()
        mb.showerror(APP_TITLE, msg)
        r.destroy()
    except Exception:
        sys.stderr.write(msg)


# ------------------------------------------------------------------ 自检
def _top_hwnd(hwnd):
    """Tk 的 winfo_id() 给的是**客户区**窗口，再往上一层才是带标题栏的框架窗口。"""
    try:
        parent = ctypes.windll.user32.GetParent(ctypes.c_void_p(int(hwnd)))
        return int(parent) if parent else int(hwnd)
    except Exception:
        return int(hwnd)


def _icon_px(hwnd):
    """这个窗口所在屏的 DPI → Windows 实际会来取的 (小图标, 大图标) 像素尺寸。"""
    dpi = 96
    try:
        dpi = int(ctypes.windll.user32.GetDpiForWindow(ctypes.c_void_p(int(hwnd))) or 96)
    except Exception:
        try:
            hdc = ctypes.windll.user32.GetDC(None)
            dpi = int(ctypes.windll.gdi32.GetDeviceCaps(ctypes.c_void_p(hdc), 88)) or 96
            ctypes.windll.user32.ReleaseDC(None, ctypes.c_void_p(hdc))
        except Exception:
            dpi = 96
    k = dpi / 96.0
    return max(int(round(16 * k)), 16), max(int(round(32 * k)), 32)


def _capture_window(hwnd, path):
    """只抓本程序自己的窗口（PrintWindow），不截取屏幕上的其它内容。"""
    from ctypes import wintypes
    from PIL import Image

    user32 = ctypes.windll.user32
    gdi32 = ctypes.windll.gdi32
    hwnd = wintypes.HWND(_top_hwnd(hwnd))
    rect = wintypes.RECT()
    user32.GetWindowRect(hwnd, ctypes.byref(rect))
    w, h = rect.right - rect.left, rect.bottom - rect.top
    if w <= 0 or h <= 0:
        raise RuntimeError('窗口尺寸异常 %dx%d' % (w, h))
    hdc = user32.GetWindowDC(hwnd)
    memdc = gdi32.CreateCompatibleDC(hdc)
    bmp = gdi32.CreateCompatibleBitmap(hdc, w, h)
    old = gdi32.SelectObject(memdc, bmp)
    try:
        if not user32.PrintWindow(hwnd, memdc, 2):
            gdi32.BitBlt(memdc, 0, 0, w, h, hdc, 0, 0, 0x00CC0020)

        class BMIH(ctypes.Structure):
            _fields_ = [('biSize', wintypes.DWORD), ('biWidth', wintypes.LONG),
                        ('biHeight', wintypes.LONG), ('biPlanes', wintypes.WORD),
                        ('biBitCount', wintypes.WORD), ('biCompression', wintypes.DWORD),
                        ('biSizeImage', wintypes.DWORD), ('biXPelsPerMeter', wintypes.LONG),
                        ('biYPelsPerMeter', wintypes.LONG), ('biClrUsed', wintypes.DWORD),
                        ('biClrImportant', wintypes.DWORD)]

        bi = BMIH()
        bi.biSize = ctypes.sizeof(BMIH)
        bi.biWidth = w
        bi.biHeight = -h
        bi.biPlanes = 1
        bi.biBitCount = 32
        buf = ctypes.create_string_buffer(w * h * 4)
        if not gdi32.GetDIBits(memdc, bmp, 0, h, buf, ctypes.byref(bi), 0):
            raise RuntimeError('GetDIBits 失败')
        Image.frombuffer('RGB', (w, h), buf, 'raw', 'BGRX', 0, 1).save(path)
    finally:
        gdi32.SelectObject(memdc, old)
        gdi32.DeleteObject(bmp)
        gdi32.DeleteDC(memdc)
        user32.ReleaseDC(hwnd, hdc)
    return path


def _count_widgets(w):
    n = 0
    try:
        for c in w.winfo_children():
            n += 1 + _count_widgets(c)
    except Exception:
        pass
    return n


def _is_ancestor(a, b):
    while b is not None:
        if b is a:
            return True
        try:
            b = b.master
        except Exception:
            return False
    return False


def _clip_to_viewport(w, root_stop):
    """把控件的包围盒**裁进**它所在滚动画布的可视区，返回 (x, y, w, h) 或 None。"""
    try:
        x, y = w.winfo_rootx(), w.winfo_rooty()
        r, b = x + w.winfo_width(), y + w.winfo_height()
    except Exception:
        return None
    p = w.master
    while p is not None and p is not root_stop:
        if isinstance(p, tk.Canvas) and p.winfo_ismapped():
            try:
                l, t = p.winfo_rootx(), p.winfo_rooty()
                cr, cb = l + p.winfo_width(), t + p.winfo_height()
                x, y = max(x, l), max(y, t)
                r, b = min(r, cr), min(b, cb)
                if r - x <= 0 or b - y <= 0:
                    return None
            except Exception:
                pass
        p = p.master
    return x, y, r - x, b - y


def find_text_overlaps(host, limit=5):
    """★ v2.2：找「文字叠在一起」的地方（网格哈希，O(n²) → O(n·k)）。"""
    items = []
    stack = [host]
    while stack:
        w = stack.pop()
        try:
            stack.extend(w.winfo_children())
        except Exception:
            pass
        try:
            if w.winfo_class() not in ('Label', 'Message'):
                continue
            if not str(w.cget('text') or '').strip() or not w.winfo_ismapped():
                continue
            box = _clip_to_viewport(w, host)
            if box is None:
                continue
            x, y, ww, hh = box
            if ww < 5 or hh < 5:
                continue
            items.append((w, x, y, ww, hh, str(w.cget('text')).strip()[:26]))
        except Exception:
            continue

    CELL = 60
    grid = {}
    for idx, it in enumerate(items):
        x, y, ww, hh = it[1], it[2], it[3], it[4]
        gx0, gy0 = x // CELL, y // CELL
        gx1, gy1 = (x + ww) // CELL, (y + hh) // CELL
        for gx in range(gx0, gx1 + 1):
            for gy in range(gy0, gy1 + 1):
                grid.setdefault((gx, gy), []).append(idx)

    bad = []
    seen = set()
    for bucket in grid.values():
        if len(bucket) < 2:
            continue
        for ii in range(len(bucket)):
            i = bucket[ii]
            a = items[i]
            for jj in range(ii + 1, len(bucket)):
                j = bucket[jj]
                pair = (i, j) if i < j else (j, i)
                if pair in seen:
                    continue
                seen.add(pair)
                b = items[j]
                if _is_ancestor(a[0], b[0]) or _is_ancestor(b[0], a[0]):
                    continue
                ox = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
                oy = min(a[2] + a[4], b[2] + b[4]) - max(a[2], b[2])
                if ox > 3 and oy > 3:
                    bad.append('重叠 %dx%d：%r ∩ %r' % (ox, oy, a[5], b[5]))
                    if len(bad) >= limit:
                        return bad[:limit], len(items)
    return bad[:limit], len(items)


def find_btn_misalign(host):
    """★ v2.0：量化「同一列里的按钮有没有对齐」。"""
    bad = []
    for run in _col_groups(host):
        if len(set(it[2] for it in run)) < 2:
            continue
        if len(set(it[3] for it in run)) == 1:
            continue
        bad.append('列不齐(卡内右对齐列): %s' % ' | '.join(
            '%s(x=%d,w=%d)' % (str(it[0]._v16_text)[:14], it[1], it[3])
            for it in run))
    return bad


def run_selftest(shot_dir=None):
    """无人工干预自检：依次切页 → 等内嵌工具装载 → 抓自己窗口的图 → 写报告 → 退出。"""
    root = tk.Tk()
    log, errors = [], []

    def hook(exc, val, tb):
        errors.append(''.join(traceback.format_exception(exc, val, tb)))
    root.report_callback_exception = hook

    app = ToolBoxApp(root)
    try:
        app.cfg['preload_embeds'] = False
        app._preload_pending = None
    except Exception:
        pass
    try:
        app.apply_theme('light', persist=False)
        root.geometry('1440x920+40+20')
    except Exception:
        pass

    def size_of(w):
        try:
            return '%dx%d' % (w.winfo_width(), w.winfo_height())
        except Exception:
            return '?'

    plan = [('首页', 'home', '01_home'),
            ('BOM 二供识别', 'bom', '02_bom'),
            ('BOM 成本核算', 'cost', '03_cost'),
            ('研发订单清洗', 'po', '04_po'),
            ('小窗 · BOM', ('geom', '1180x780', 'bom'), '05_bom_small'),
            ('设置', 'settings', '06_settings'),
            ('深色 · 首页', ('theme', 'dark', 'home'), '07_dark_home'),
            ('深色 · BOM', 'bom', '08_dark_bom'),
            ('深色 · 设置', 'settings', '09_dark_settings')]
    idx = [0]

    def finish():
        log.append('环境：Python %s / %s / 主题 %s'
                   % (sys.version.split()[0],
                      '打包模式' if getattr(sys, 'frozen', False) else '源码模式', THEME))
        log.append('工具源码就绪：%s / %s' % (getattr(app, 'ready_count', -1), len(TOOLS)))
        try:
            log.append('窗口图标源：%s' % (find_icon_source() or '未找到（用自绘兜底）'))
            log.append('图标实际生效尺寸：%s' % app.icon_state())
            log.append('深色标题栏属性回读：%s' % app.titlebar_state())
        except Exception:
            pass
        if errors:
            log.append('---- 回调异常 %d 条 ----' % len(errors))
            log.extend(errors[:5])
        else:
            log.append('回调异常：0')
        try:
            with open(os.path.join(BASE_DIR, 'selftest_report.txt'), 'w', encoding='utf-8') as f:
                f.write('\n'.join(log))
        except Exception:
            pass
        for line in log:
            print(line)
        sys.stdout.flush()
        root.destroy()

    def next_step():
        i = idx[0]
        if i >= len(plan):
            root.after(200, finish)
            return
        label, key, shot = plan[i]
        try:
            if isinstance(key, tuple):
                if key[0] == 'theme':
                    app.apply_theme(key[1], persist=False)
                    root.geometry('1440x920+40+20')
                    try:
                        app.apply_titlebar()
                    except Exception:
                        pass
                    app.switch(key[2])
                elif key[0] == 'geom':
                    root.geometry(key[1] + '+40+20')
                    app.switch(key[2])
            else:
                app.switch(key)
        except Exception:
            log.append('[%s] 切页异常：%s' % (label, traceback.format_exc()))

        def check():
            try:
                root.update_idletasks()
                root.update()
                root.update_idletasks()
                root.update()
                root.update_idletasks()
                root.update()
            except Exception:
                pass
            real_key = key[2] if isinstance(key, tuple) else key
            page = app.pages.get(real_key)
            log.append('[%s] 页面尺寸=%s 控件数=%d 当前页=%s 主题=%s'
                       % (label, size_of(page), _count_widgets(page), app.cur, THEME))
            try:
                al = measure_page_align(page)
                if al is None:
                    b = (app.embed_state.get(real_key, {}).get('ui') or {}).get('boxes') or {}
                    ref, clr = b.get('ref'), b.get('card_lr')
                    if ref and clr:
                        al = (ref[0], ref[1], clr[0], clr[1],
                              clr[0] - ref[0], ref[1] - clr[1])
                if al:
                    log.append('    左右对齐：页头卡片=(%d,%d) 下方卡片=(%d,%d) '
                               '偏差=(左 %+d / 右 %+d)%s'
                               % (al[0], al[1], al[2], al[3], al[4], al[5],
                                  '  OK' if (al[4] == 0 and al[5] == 0) else '  ← 未对齐'))
            except Exception:
                pass
            if real_key in TOOLS_BY_KEY and TOOLS_BY_KEY[real_key]['kind'] == 'embed':
                st = app.embed_state.get(real_key, {})
                host = st.get('host')
                holder = st.get('holder')
                holder_pin_y = holder_pin_h = None
                try:
                    if holder is not None and st.get('app') is not None:
                        _cv = getattr(st['app'], 'main_canvas', None)
                        if _cv is not None and holder.canvas is not None:
                            _ch = holder.canvas.winfo_height()
                            _dock = None
                            for _d in _DOCK_BOX['docks']:
                                _p = _d.master
                                while _p is not None and _p is not host:
                                    _p = _p.master
                                if _p is host:
                                    _dock = _d
                                    break
                            if _dock is not None:
                                holder_pin_h = _dock.winfo_height()
                                holder_pin_y = (_dock.winfo_rooty()
                                                + holder_pin_h
                                                - (holder.canvas.winfo_rooty() + _ch))
                except Exception:
                    pass
                _src_kind = ('外部脚本' if _PREFER_EXTERNAL else '内联')
                _src_path = st.get('path') or '（磁盘上没这份 .py，资源目录已回退）'
                log.append('    内嵌对象=%s  宿主区尺寸=%s  代码来源=%s  资源目录=%s'
                           % (type(st.get('app')).__name__ if st.get('app') else '未加载',
                              size_of(host) if host is not None else '-',
                              _src_kind, _src_path))
                if holder is not None:
                    log.append('    需求高度=%s 最小高度=%s 工作区高度=%s 竖直滚动条=%s'
                               % (holder.inner.winfo_reqheight(), holder.min_height,
                                  holder.canvas.winfo_height(), holder.scroll_shown))
                if host is not None:
                    try:
                        bad, total = find_text_overlaps(host)
                        log.append('    文本重叠：%d 处（可见文本 %d 个）%s'
                                   % (len(bad), total,
                                      ('\n        ' + '\n        '.join(bad)) if bad else ''))
                        try:
                            mis = find_btn_misalign(host)
                            log.append('    按钮列对齐：%d 处不齐%s'
                                       % (len(mis), ('\n        ' + '\n        '.join(mis))
                                          if mis else '  OK'))
                        except Exception as e:
                            log.append('    按钮列对齐检测失败：%r' % (e,))
                    except Exception as e:
                        log.append('    文本重叠检测失败：%r' % (e,))
                ui = st.get('ui') or {}
                log.append('    视觉统一：摘标题栏 %s / 抹竖条 %s / 圆角卡片 %s / 归一控件 %s 个'
                           % (ui.get('bars', '-'), ui.get('strips', '-'),
                              ui.get('rounds', '-'), ui.get('widgets', '-')))
                if ui:
                    log.append('    v1.5 增强：主按钮统一 %s 个 / 补「清空」按钮 %s 个 / 清空历史列表 %s 项'
                               % (ui.get('buttons', '-'), ui.get('clear_po', '-'),
                                  ui.get('fresh', '-')))
                    dk = ui.get('dock') or {}
                    log.append('    v1.6 归一：圆角小按钮 %s 个（行宽不足退回原宽 %s）'
                               ' / 图例色块归一 %s 组 / 工具滚动条并入外壳 %s'
                               ' / 操作栏高 %s 进度条 %sx%s'
                               % (ui.get('sub_btns', '-'), ui.get('btn_fit', '-'),
                                  ui.get('legend', '-'), ui.get('scroll', '-'),
                                  dk.get('h', '-'), dk.get('w', '-'), dk.get('ph', '-')))
                    log.append('    v1.7 钉底：内容内滚 %s / dock 底边距视口底 %s px / dock 高 %s'
                               % ('是' if ui.get('pin') else '否（内容一屏内）',
                                  holder_pin_y, holder_pin_h))
                    log.append('    v2.0 按钮列宽统一 %s 个'
                               % (ui.get('btn_cols', '-'),))
            if real_key == 'po':
                try:
                    b = getattr(app, '_last_bucket', None) or {}
                    dd = getattr(app, 'sup_dropdown', None)
                    log.append('    v2.3.1 供应商导出：账套数=%d / 下拉候选=%d / 已选=%d'
                               % (sum(1 for v in b.values() if v is not None),
                                  len(dd.values) if dd is not None else 0,
                                  len(dd.get_selected()) if dd is not None else 0))
                except Exception as e:
                    log.append('    v2.3.1 供应商检测失败：%r' % (e,))
            if shot and shot_dir:
                p = os.path.join(shot_dir, 'selftest_%s.png' % shot)
                try:
                    _capture_window(root.winfo_id(), p)
                    log.append('    截图 -> %s' % p)
                except Exception as e:
                    log.append('    截图失败：%r' % (e,))
            idx[0] += 1
            root.after(250, next_step)

        root.after(1700, check)

    root.after(600, next_step)
    root.mainloop()
    return 0


# ------------------------------------------------------------------ 入口
def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)

    if '--run-tool' in argv:
        i = argv.index('--run-tool')
        return run_tool_standalone(argv[i + 1] if len(argv) > i + 1 else '')

    if '--prepare' in argv:
        n = prepare_tools_folder()
        print('已收集 %d 个资源文件到 %s（源码已内联，不再单独复制）'
              % (n, os.path.join(BASE_DIR, '工具源码')))
        return 0

    if '--icon' in argv:
        p = resolve_app_ico(BASE_DIR)
        print('已生成图标 %s' % p)
        _fatal('已生成应用图标：\n%s\n\n（由原计算器图标转成 ICO，含 16~256 共 9 个尺寸，'
               '打包时由 spec 引用）' % p)
        return 0

    if '--make-spec' in argv:
        n = prepare_tools_folder()
        p = make_spec()
        print('已生成 %s（内含 %d 个资源文件）' % (p, n))
        print('打包：pyinstaller %s' % os.path.basename(p))
        _fatal('已生成打包配置：\n%s\n\n收集到 %d 个资源文件。\n\n'
               '现在执行这句就能出 exe：\npyinstaller %s'
               % (p, n, os.path.basename(p)))
        return 0

    if '--tool-dir' in argv:
        i = argv.index('--tool-dir')
        d = argv[i + 1] if len(argv) > i + 1 else ''
        if d and os.path.isdir(d):
            cfg = load_config()
            dirs = cfg.setdefault('tool_dirs', [])
            if d not in dirs:
                dirs.insert(0, d)
            save_config(cfg)

    if '--selftest' in argv:
        shot = None
        if '--shot' in argv:
            j = argv.index('--shot')
            shot = argv[j + 1] if len(argv) > j + 1 else os.path.join(BASE_DIR, 'selftest')
        if shot:
            os.makedirs(shot, exist_ok=True)
        return run_selftest(shot)

    try:
        root = tk.Tk()
        # ★ v2.3.6：tk.Tk() 返回时窗口已被 Windows 映射，先隐藏；
        #   由 ToolBoxApp._reveal() 在界面搭完后一次性显形，消除启动空白框。
        root.withdraw()
        ToolBoxApp(root)
        root.mainloop()
    except Exception:
        msg = traceback.format_exc()
        try:
            with open(os.path.join(BASE_DIR, 'toolbox_error.log'), 'w', encoding='utf-8') as f:
                f.write(msg)
        except Exception:
            pass
        _fatal(msg[-1800:])
        return 1
    return 0


if __name__ == '__main__':
    if sys.stdout is None:
        sys.stdout = open(os.devnull, 'w', encoding='utf-8')
    if sys.stderr is None:
        sys.stderr = open(os.devnull, 'w', encoding='utf-8')
    sys.exit(main())