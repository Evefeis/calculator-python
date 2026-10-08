# -*- coding: utf-8 -*-
"""
派能科技 · 研发工具箱（单文件整合版） v2.3.6
================================================================
左侧选功能 · 右侧直接干活 —— 一个程序里集成三个工具：

    ① BOM 二供识别      ->  BOM二供识别工具.py
    ② BOM 成本核算      ->  account_v2.9.1.py
    ③ 研发订单清洗      ->  everyweek_RD_PO.py

【v1.9 起：三个工具的源码已内联在本文件里（这是你要的「一个文件」）】
    源码以 zlib+base64 压缩存放在文末的 _EMBED_SRC 里，运行时解压后 exec，
    exe 走到哪都不用再带「工具源码」目录里的 .py，也不会去磁盘上找旧版本。
    三个原始 .py 文件本身一个字都没改，仍然留在「工具源码」目录里做备份对照。
    ⚠ 代价：改上面的原始 .py 不再自动同步到这里。要「改脚本就跟着变」，
      在「设置 → 优先读取外部脚本」打开即可（默认关闭=用内联版本）。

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
      点击展开、带搜索、全选 / 清空 / 确定），勾选后一键导出每个供应商一张
      sheet 的 Excel。
    · sheet 命名：<供应商缩写>研发订单<短日期>，例：旭翊克研发订单9.18。
      · 缩写自动提取（去地域前缀 / 公司后缀 / 行业通用词）；
      · 同目录 supplier_shortnames.json 可手动指定（全名或子串皆可匹配）。
    · sheet 内按账套顺序（上海 → 仪征 → 仪征委外 → 合肥 → 合肥委外）拼接，
      账套之间空一行；某供应商在某账套无订单 → 该段直接跳过。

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
APP_VERSION = 'v2.3.6'
APP_TITLE = '派能科技 · %s %s' % (APP_NAME, APP_VERSION)
APP_ID = 'pylontech.rd.toolbox.v236'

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
        'file': 'account_v2.9.1.py',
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
    'cost': ('account_v2.9.1.py',
      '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'),
    'po': ('everyweek_RD_PO.py',
      'eNrVWm1z28YR/s5fgcLjDhjTsCTHTqMpPJPU9qc2k5mkk+koHAxEHElUIMABoFCKqo7kxJHl'
      'l1AevyhNlNhuZFtxY8mKHcvW      i/1nBJD65L/Q3bsDcCRBxXbTD9FIFHB3+9zu3u7e3i'
      '2tWt31Asn1cxZ7CsYsJyCeZPjwmCt7bi1pikcEYwWpbNnEtAzbrRSk      GvF9o0JG3YkY'
      'pGF4juVUfEZvGgEJrBqJAeL3goSfJrEDIyasG44JM8Nv3WTEbp049ckJW/WDSZv4McY7tlVx'
      'asQJCtK7rmcS      ryCddvHtfSMAXp3Tlm0XpA8sk3TBjAeWnaBUSKCXXHu85ug2Qbpc7o'
      'AUrjfbV3cSCqn19efRzY1wu9m+fye8fD4XC6eCDoAk      flVk4Mj1iFyQSiBgxfUmtb/6'
      'xPuI9YOaXHPcJpocA8v5XC5Xsg3fl9733IoHWvzIcky3MZyT4EeW5fbO1t5cs7V5N1z9Llp8'
      '      3H7+Tbh5J/r2Vrj9tHVvEQbQgSYpS7puOVag64pP7DLqNcCZomsPokur4fLnrYUvdp'
      '/cl/MMGX9wnOq5biBpsL7qh2NKvrdP      pTgK/czqrhC3RgJvUpHfHBqYGDw6IGeNAsGs'
      'T41RADpt2D6sOv2XNRKWzrNGxwMCyjwcuPWa6wegzg+9cZKXpAPS7vNvo4uz      IHrY/L'
      '61s7p363EuQcF1OwtCRl89ay1vpuAljxBHb4CY6TwNyym7OutqWGZQFYVnBNW+BFViVaqBQD'
      'EBQ5VknsMS6CIvHTki      DSUjJoURVRgBmuoakaHTcqzUQ1MT04emJqfRXjrG28YosXU/'
      'MIJxny3jn7FFScDAEMhEoMnh3Bfh8ly4PRPevcCsQVVVUGwZ      PEZT5PDZantnbe+bs3'
      'tbl6H17XxBMpxS1fU0udG9ouKcat0ojSngBbYmTwBh3TAntKEB+jCpKYPHCtKxfDfTdW7qyD'
      'BwHFv+      qOGJfLueBb6tycCE9SlwadiAbxOnElS1o38YoM4EBm4ScMCa5YC/dTMaz8OY'
      '7GTtWLYm68Qrwaz7qnLg4L56K1c0+cBx+pOt      OT5HwhXoCbgaHIj1hM48XscIyV25NO'
      '55NMwFLmghZkN05U8MG1iGEK0ofLB0hI3OS28ANNiaVWYN0glpQCLgfdJAtrZGZEAb      '
      'J3IREOEpGYQAMHE6abZBlFynbFUUyiN+7KsCcXBZnoLppg9KyhSXYfrIFGV5Op8ZVLiOBK2V'
      'bNdnSssKc6pJ/MBzJ5Eih8Oh      h5QCHfcxX+EUGfGQu39QNT2jwduQRq8bQRWNON0IVc'
      'Mfw9iOLY4Bm6KSsMHjcXttY29mPrrww97STPvObPTkbPRoEbaXUxMl      YkfX53a3Hr/Y'
      'Phc216KL87s7zT8Fnn3kg6pVDsLlr4Hwxfa8XEgwcZpgsk58bUSRKYJ0GoUBS5TfUCdsf0Ki'
      '/+R8kRFxgUgw      7jmSbfmBkgoSa6XsejUj0FG3OrUEBT65dsAG6qZq+Y5BG8FHmelpsF'
      'XhC+iXdsBO7Vl1Jc960rXgM8dmBTEu7TNR74AeuHqc      HSgJnkfqtlEiiowxSz4sJzPk'
      'u7HBjMxAnSSGN63iUw0ctcoeTQMiKB1PQFf1QDpF/1muk8lhhzoM26Zs+YoZGxf0SJA5gNtJ'
      '      ZlllOYQ/LPqL4UwqYw0cgILAiDwlYk0jcrR4G6WBbX1v8RF9WrohF6lWQQ9G3VLp4o'
      'K+E40cf1MHUN3EDuBkBDCL+U6X5K2g      TP4ESHUbNpPude0wBrMcy0szGn10ko6EOQo0'
      'WcMcSZN3n3wdnr8FfCOn2DHpa2/x+QMXXnFWzqrquOAtKvdR6omB4TEG0MPo      8MNp/q'
      'dQNPzIx7YWTyw54JR91JzyT4VHCsi4LOL3WlNOUFEMDdrxqTJhhahR9ZhaAaaokAmNpSyp8x'
      'HPcz1fk0suBjPulSBv      QEXu1O2IIjJ2QhNUkZd+L3X0/pHrJl/kK1JzPyFxijpKggak'
      'EHRZAIInrwW0Q+iDJSbs2SjDIqZOmw59eVVCN+pwpMQMvZMI      QUvS7zQBuRhPlvKCNA'
      'gjOIUDUga6ZWLGhF0qpLtkQklp8tIhaZA5qc3BqDCvhsXk5zA+2U9GleEoKZyo2i4nQYfy44'
      'Up2cRw      9IDmtWxB4ElHa0o1L+/NzbUf3W+v/ju8dK1966LaOv84mpmV94kaKQwLE7tP'
      'zkc/b8jFbjdnHg6//ebotW0xLIcbP0U3n0Be      KBdTm7az5t+6Fz6bDe9eDZevo0uEC+'
      'faZ26nT7znV+QPIp7lKCMCizjZ9kzrPxfo0+otaMbTTDGfWJ0MwK+hWyobgv7vUqYM      '
      '/DqCpSa0NBOtn9n7bGVvcaWvcCbsZPoYmWzAUVjC5T2z0v5sZxcOjldmWzevhs3LgBs+/0zu'
      'UgOaArcwlhZyytbDrdbWDZj0      MKOWc5krK7LWK3YJ83ZwLEXkriA5Bo+mgpDR9X8Bp+'
      'HCpdbdB/2F5FP/E+fuoNhnbrm9utxem20/evqP6OcL7bVr8JREdTxY      ZjPEjJbteOHl'
      'r9RXYa0P7X5MttYf7m5ebq/fk3vZodivsTFzas+t4yhfrxl1AJpKeI4Xfhg8AVwzurTaWt8K'
      'v6O22O2z8Bc2      N2iWIuo9eW/f/Ty6uY3vf3n/PWrMYHfzF1lacy88ezvcvBJde7A318'
      'Sm9uqt3a0NgN7duZQ1W7Q009o6B0OU8Msb4ZPZPB0k      GlsWUbPZfv4gmrkbbj/Fzxs3'
      '1PDsj+HZ9Wj156NKa/5ptHoec+71M5Bit66u7M1chXw6nwUFDtl+hPcskI/LxYKgMRYwsjT2'
      '      EmK+lFgdnL4OdzxUZfH4Omvz/2aaR9rfFru/HR1P55JUR8dsGKJBd1onBoiRdG8osi'
      'yvI+AVc0KwU5FS4T2aOENeiFsZB6hc      rnc/FjairqjaLwGG/fK73Z0r0fwP4fq18P4i'
      'uHnq8G8r4fJc9HBF0OTu5iYEY6p+qsLdzeX2o7s8aOZzv5AA9SQJxZdms3kZ      5gmXHn'
      'Swkr7wA+A+HPxyMvJrK6qvljIPjbDApaqecq3g5Ud8LmS5tF8lJKAHij6pVvrOrSDRt5COFZ'
      'OTNyQTqJsO9I5Ujw9A      TjpzNs489IuyvOc6pPPID7nKGMVVGj6XpUoME/ZgvPwDSbDa'
      'QCXVuu8BfetTog0OFKRR1zZ5jgHrgtepg6eH3j76Fl/sGM+y      8f5OqFso7IDIaU69c+'
      'rU6aOASxyzpw2JqdI12Xdty+TQ4GvGKzCaxV1QtcCOaGkFQFiNJT1E26QcaFhdUWhZRpNxuJ'
      'wgnRw8      eezku7JwYPbw0vyVKAK3/krjR90gcGsvTcKNueGrntvQTatGHN9yHX9ksKiy'
      'K34Qe+h4YnI4Ck+bYFWe4VSIMlRA4poxoUMX      nluFq5heVE4uYg/kRHAEBjIL0zx49Z'
      'Ua6B8etMGCxCfR0vmgDbox++Pd+Mi7WQwQuKGxntj0ssqLy0vxD3aoyToLq94xCvcC      '
      'HIiMQqwe7MRIcLjJCZ7SZxyzecEDsscZcZUPBicVPyUtCmgy3iQTDxb5Ezi/W6WOpoZn1HV6'
      'vdxVceq9GciSInGi1+UNneQl      Oeu+U2z4vYcMXFubODBdenmP1x2scgnNPdVM3J1HBo'
      'ocKp9pENA3nLnU9JpQsnx6aYQBsldbMESHgwyWyvCKM6HKZ45kvPvj      NWUIJwEjU0pV'
      'w8tLJ6TBobfY+XOQ8QbNyBvH74UD8hjxRKyXXvY6lcYJRB/lyhLcNNVnUaWVQdxY4dQOMEoM'
      'dUh6swAc5wvS      8YF8sgfCoPhqWCwPdJYZ4swHVZoO676gYtbgjgf18UCPPXMkc2d82Y'
      'uLOAtEZoiJuZiBh8ExSGGLbEdFfYtT8szxgBQurIXn      V5LaM6u+0r64aKSPGshhZxFb'
      'iWvQ978Pl1ZYqYPlqqwqHW8zWONh6gEIUG9nUSK2Vnoxl/Qgr8QZrxEPD8MpQYFdrWpiKI6r'
      '      MYDuYjEwqKqjhk+bUsrUwkSZ4iIThv3D0mBBZJYX4spcvvbaVti8PixNxdNNY4VVKD'
      'PSqWimBOpnKW9v4hQTp+x0FEni4gVj      gV1x08IP1n2yhKH37pjE6LQeBRQpuSp05ER0'
      'sTSCX8To8nu8tLCccZLriCYQ9SosD6MFjxR6OIOZX1JDCtYpShddBhhw0qPo      XHd0Ez'
      't7g0aPxjuSbNC4B5uWTvWYqrwgiKyl7EPzmFXH3RxMsge0fx1qf30LosApjNTqweSrkgp3+Z'
      'rw0u/msncDxMtvjCOo      k+6bcFG/maEbo1+KsL8EYsQaEZFpZQtSYiVFEtytjxtnu3C4'
      '8VO4ejE6t8CilOjFsQtn4XVC9eDyyABxOHz6GH6jm9vhdjO8      eL397Eo4t8nKvUKUqB'
      'p+HJexdGjT45uOddo8Ldujm/EGvm8LqmH7rh+XRLmSY8jhbL2winm6ROn3uCA4uA3+xSZFjp'
      'oLreXN      +DIDgvn8DJaxqQD4jZvmAsS+8NyD1o93QFp2AYFfmlqaj66dY9H+xfasnN9v'
      'mzMt3EI8+eTwx+HG7d2dpY+jtWZ4eYXdP7ON      g3115WP2L1z4km8kDAZz3zECML6SQs'
      'KhaQL0pbtj9BzGNU0rbDxx6SpYQmOZlgvlg39TD9bUg/GJimMKu0lZnkqApkU2ae1d      '
      'FqnonpXuP393IVkQmewCj48mFlDFIf4jD08GigCIB8KK5XR8oQzjdYOO7Mz+0+jUvc13VzSY'
      'fWndnpcCFHM9MYjS9DowbM+V      OEaAGBCNSkYQ23RBYt+W02nZjq9OXwSs5LKQy6TriL'
      'fpI4BStIx0n2V8wAkDYLuf31curriem4AkKWI2CFFj7dqL7Yvh2Yd7      i/eTHCnX19Vy'
      'OQu/rIcT6jq99dJ1zB11nd97sUTyv9F9ZEQ='),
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
    """多选下拉筛选器：点击框展开带复选框的悬浮面板。

    · 主框显示当前选中项摘要（最多 3 个，多的显示「等 N 个」）
    · 面板里：搜索框 + 可滚动复选框列表 + 全选 / 清空 / 确定
    · 点主框或面板外任意位置 → 关闭面板
    """

    def __init__(self, parent, placeholder='请选择', on_change=None, bg=None):
        self.parent = parent
        self.on_change = on_change
        self.placeholder = placeholder
        self.bg = bg or C_CARD

        self.values = []
        self.selected = set()
        self._popup = None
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

    def set_values(self, values, auto_select_all=True):
        """设置候选值。auto_select_all=True 时默认全选。"""
        self.values = list(values)
        if auto_select_all:
            self.selected = set(self.values)
        else:
            self.selected &= set(self.values)
        self._refresh_label()

    def get_selected(self):
        return [v for v in self.values if v in self.selected]

    def _toggle(self, _e=None):
        if self._popup is not None and self._popup.winfo_exists():
            self._close_popup()
        else:
            self._open_popup()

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

    def _open_popup(self):
        if self._popup is not None and self._popup.winfo_exists():
            return
        pop = tk.Toplevel(self.parent)
        pop.overrideredirect(True)
        pop.configure(bg=C_BORDER)
        try:
            pop.attributes('-topmost', True)
        except Exception:
            pass

        self.frame.update_idletasks()
        x = self.frame.winfo_rootx()
        y = self.frame.winfo_rooty() + self.frame.winfo_height() + 2
        w = max(self.frame.winfo_width(), 320)
        h = 340
        sw = pop.winfo_screenwidth()
        sh = pop.winfo_screenheight()
        if y + h > sh - 20:
            y = max(self.frame.winfo_rooty() - h - 2, 10)
        if x + w > sw - 10:
            x = max(sw - w - 10, 10)
        pop.geometry('%dx%d+%d+%d' % (w, h, x, y))

        outer = tk.Frame(pop, bg=C_CARD)
        outer.pack(fill='both', expand=True, padx=1, pady=1)

        sbox = tk.Frame(outer, bg=C_CARD)
        sbox.pack(fill='x', padx=6, pady=(6, 2))
        self._search_var = tk.StringVar()
        ent = tk.Entry(sbox, textvariable=self._search_var, font=F_SMALL,
                       bg=C_SOFT, fg=C_TEXT2, relief='flat', bd=0,
                       highlightthickness=1, highlightbackground=C_BORDER)
        ent.pack(fill='x', ipady=3)
        self._search_var.trace_add('write', lambda *_: self._render_list())
        try:
            ent.focus_set()
        except Exception:
            pass

        ops = tk.Frame(outer, bg=C_CARD)
        ops.pack(fill='x', padx=6, pady=2)
        sub_button(ops, '全选', self._select_all, padx=8).pack(side='left')
        sub_button(ops, '清空', self._clear_all, padx=8).pack(side='left', padx=(4, 0))
        sub_button(ops, '确定', self._close_popup, padx=10).pack(side='right')

        lbox = tk.Frame(outer, bg=C_CARD, highlightbackground=C_BORDER,
                        highlightthickness=1)
        lbox.pack(fill='both', expand=True, padx=6, pady=(2, 6))
        cv = tk.Canvas(lbox, bg=C_CARD, highlightthickness=0, bd=0)
        sb = ttk.Scrollbar(lbox, orient='vertical', command=cv.yview,
                           style='Thin.Vertical.TScrollbar')
        cv.configure(yscrollcommand=sb.set)
        cv.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')
        inner = tk.Frame(cv, bg=C_CARD)
        win = cv.create_window((0, 0), window=inner, anchor='nw')
        inner.bind('<Configure>',
                   lambda _e: cv.configure(scrollregion=cv.bbox('all')))
        cv.bind('<Configure>',
                lambda e: cv.itemconfig(win, width=e.width))

        def _wheel(e):
            try:
                cv.yview_scroll(-1 if e.delta > 0 else 1, 'units')
            except Exception:
                pass
        cv.bind('<MouseWheel>', _wheel)
        inner.bind('<MouseWheel>', _wheel)
        self._list_inner = inner
        self._popup = pop
        self._render_list()
        try:
            self.parent.winfo_toplevel().bind('<Button-1>', self._on_global_click,
                                              add='+')
        except Exception:
            pass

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
                           selectcolor='#FFFFFF', cursor='hand2',
                           highlightthickness=0, bd=0, anchor='w',
                           command=lambda _v=v, _var=var: self._on_check(_v, _var)
                           ).pack(fill='x', padx=6, pady=1)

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

    def _close_popup(self, _e=None):
        if self._popup is not None:
            try:
                self._popup.destroy()
            except Exception:
                pass
            self._popup = None

    def _on_global_click(self, e):
        if self._popup is None or not self._popup.winfo_exists():
            return
        try:
            x, y = e.x_root, e.y_root
            px, py = self._popup.winfo_rootx(), self._popup.winfo_rooty()
            pw, ph = self._popup.winfo_width(), self._popup.winfo_height()
            if px <= x <= px + pw and py <= y <= py + ph:
                return
            fx, fy = self.frame.winfo_rootx(), self.frame.winfo_rooty()
            fw, fh = self.frame.winfo_width(), self.frame.winfo_height()
            if fx <= x <= fx + fw and fy <= y <= fy + fh:
                return
        except Exception:
            pass
        self._close_popup()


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
    thin = Side(style='thin', color='D1D5DB')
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
        tk.Label(self.sup_box, text='选择供应商：', font=F_SMALL, bg=C_CARD,
                 fg=C_MUTED).pack(side='left', padx=(0, 8), pady=5)
        self.sup_dropdown = MultiSelectDropdown(
            self.sup_box, placeholder='请先清洗数据',
            on_change=self._sup_on_change)
        self.sup_dropdown.frame.pack(side='left', fill='x', expand=True)
        self.sup_hint = tk.Label(self.sup_box, text='（清洗完成后列出全部供应商，默认全选）',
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