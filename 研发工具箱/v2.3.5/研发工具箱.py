# -*- coding: utf-8 -*-
"""
派能科技 · 研发工具箱（单文件整合版） v2.3.3
================================================================
左侧选功能 · 右侧直接干活 —— 一个程序里集成三个工具：

    ① BOM 二供识别      ->  BOM二供识别工具.py
    ② BOM 成本核算      ->  account_v2.8.1.py
    ③ 研发订单清洗      ->  everyweek_RD_PO.py

【v1.9 起：三个工具的源码已内联在本文件里（这是你要的「一个文件」）】
    源码以 zlib+base64 压缩存放在文末的 _EMBED_SRC 里，运行时解压后 exec，
    exe 走到哪都不用再带「工具源码」目录里的 .py，也不会去磁盘上找旧版本。
    三个原始 .py 文件本身一个字都没改，仍然留在「工具源码」目录里做备份对照。
    ⚠ 代价：改上面的原始 .py 不再自动同步到这里。要「改脚本就跟着变」，
      在「设置 → 优先读取外部脚本」打开即可（默认关闭=用内联版本）。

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
APP_VERSION = 'v2.3.5'
APP_TITLE = '派能科技 · %s %s' % (APP_NAME, APP_VERSION)
APP_ID = 'pylontech.rd.toolbox.v233'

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
        'file': 'account_v2.8.3.py',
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
    'cost': ('account_v2.8.3.py',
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

        root.title(APP_TITLE)
        root.configure(bg=C_BG)
        root.minsize(1180, 740)
        self._apply_icon()
        self._center(1440, 920)
        root.protocol('WM_DELETE_WINDOW', self.on_close)
        self._build_all('home')
        self.root.after(80, self._pump_ui)
        self._warm_up(delay=0)
        self._arm_preload()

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