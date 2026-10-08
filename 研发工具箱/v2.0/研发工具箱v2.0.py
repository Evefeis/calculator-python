# -*- coding: utf-8 -*-
"""
派能科技 · 研发工具箱（单文件整合版） v1.9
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
    内嵌模式：
        运行时把原始 .py 当模块 exec 到一个独立命名空间（互不污染、无重名冲突），
        再把它的主类挂到一个「伪装成 Tk 主窗口的 Frame」（HostFrame）上，
        原工具界面就原样长在右侧工作区里；切换页面只隐藏不销毁，状态不丢。
    独立窗口模式：
        用 `本程序 --run-tool <key>` 拉起子进程，原工具在自己的真实窗口里运行，
        原生拖放等功能完全可用。

【v1.2 视觉语言（同样不改源码，只是运行时改外观）】
    · 全局圆角：卡片 / 按钮 / 胶囊 / 输入框 / 导航选中态，圆角统一用 Pillow 画成位图
      垫在底下（Frame 天生直角），4 倍超采样 + LANCZOS，边缘干净
    · 白天/黑夜两套色表：设置里一点即换，整表替换后重建界面，内嵌工具一起跟着变
    · COLOR_ALIAS 把各工具的「同义异色」映射到外壳设计令牌；深色下再按亮度
      把浅色面翻成深色面、深色字翻成亮色字（饱和度高的是强调色，原样保留）
    · strip_tool_bars 摘掉工具自带的品牌标题栏（与外壳页头重复）
    · flatten_accent_strips 抹掉工具自带的左侧竖色条（三个工具统一没有）
    · badge_headings / unify_badges 分节序号统一成同一张 20×20 圆角徽标位图
      （工具各自的 width/pady 不一样，像素尺寸对不上，一眼就能看出来）
    · round_tool_cards 把工具里的卡片 Frame 也垫上圆角底图（外壳圆角了，工具还是直角会露馅）
    · _clean_text 去掉界面文案里的彩色 emoji 和 ▶，减少视觉噪点
    · 页面文案只留标题：细节收进「说明」，默认折叠
    · EmbedScroll：工具需要的空间比工作区高时自动给滚动条，绝不压缩（避免文字叠一起）

【v1.5 改动（同样只在运行时生效，三个原始脚本零改动）】
    · 【修 bug】unify_badges 把「灰蓝强调色」误判成灰阶：_sat() 返回的是 RGB 极差
      （0~255），工具里的 ACC_SLATE='#64748B' 极差恰好 39，卡在门槛 40 之下，
      于是「4 运行日志」的徽标被跳过 —— 保留方角 + 原灰蓝，和 1/2/3 的圆角蓝徽标
      摆在一起一眼可见。现在多一道亮度闸：只有「低饱和 **且** 够亮（lum > 0.66）」
      的浅灰面才算灰阶跳过；深色的灰蓝是实心色块，照收。
    · unify_primary_buttons：三个工具底部的「开始…」主按钮统一成同一规格的圆角按钮。
      原来是 tk.Button（天生直角），且各自 font/padx 不同 → 宽度、高度都对不上。
    · inject_clear_pos：给「采购订单数据库」工具条补一个「清空」按钮
      （「待识别 BOM」那张卡片本来就有，订单库这张漏了）。
    · reset_tool_lists：每次打开工具时把「待识别 BOM / 采购订单数据库」两个列表清空，
      免得看到的是上次遗留的过期订单表（当周处理当周数据更安全）。
      不想要这个行为的话，设置里 fresh_tool_lists 关掉即可。
    · 研发订单清洗页的执行栏移到最底部，与另外两个工具的底部操作栏位置一致。

【v1.9 改动】
    · ★ 源码内联：三个工具的代码整体打进本文件（压缩后约 40 KB）；
      运行时不再 open() 外部 .py，首开只做一次「解压 + compile + 建界面」。
    · 【修 bug】工具卡片里的按钮被换皮时丢了 pack 的 fill —— 原来 fill='x'
      撑满整列的按钮退化成「按文字自适应宽度」，同列两个按钮
      一个 119px 一个 62px、左边缘差 28px（就是截图里那个「按钮不齐」）。
      现在换皮时保留 fill/expand，并给自绘按钮加了尺寸变化重绘，
      同列按钮重新撑成同一宽度。
    · 保留并可开关：设置里「优先读取外部脚本」打开 = 回到旧行为（读磁盘最新 .py）。

【窗口 / 图标】
    · 应用图标沿用原来那张计算器图（工具源码里的 calculator_hd.png / .ico），
      逐尺寸 LANCZOS 重采样 + 多尺寸 ICO；自绘图标只在找不到原图标时兜底
    · 深色主题时通过 DWM 属性把 Windows 标题栏也变暗（否则白条配黑界面）

【打包（PyInstaller）—— 在装有 openpyxl / pandas / pillow 的环境里执行】
    python 研发工具箱.py --make-spec     # 收集源码 + 生成 spec（图标=原计算器图标）
    pyinstaller 研发工具箱.spec          # 出 exe

【源码查找顺序】配置文件里的目录 -> 工具原本的目录 -> exe 同级「工具源码」-> 打包内嵌副本

【附加入口】
    --run-tool bom|cost|po    独立窗口模式运行某个工具
    --prepare                 只收集原始脚本，不生成 spec
    --make-spec               收集原始脚本并生成 PyInstaller spec
    --icon                    按原图标重新生成应用 ICO
    --selftest --shot <目录>  逐页自检 + 只抓自己窗口的截图 + 写报告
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
APP_VERSION = 'v2.0'
APP_TITLE = '派能科技 · %s %s' % (APP_NAME, APP_VERSION)
APP_ID = 'pylontech.rd.toolbox.v20'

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

# ------------------------------------------------------------------ 设计令牌（浅色 / 深色两张表）
# 全套界面只引用下面的全局颜色名；切主题时整表替换 + 重建界面，工具源码依旧零改动。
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

# 压在实心强调色上的文字色。**两套主题都是白色**——白色不是「浅色面」，
# 不能按「浅色翻深色」的规则走，否则深色下按钮/徽标上的白字会变成近黑色。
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
    """强调色 -> 对应的浅底色（图标位、徽标底）。深色主题下换成一层暗色。"""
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
    # 别名表存的是令牌色值，必须跟着主题重算（模块首次导入时它还没定义，故用 globals 探测）
    _alias_fn = globals().get('_alias_table')
    _alias_d = globals().get('COLOR_ALIAS')
    if callable(_alias_fn) and isinstance(_alias_d, dict):
        _alias_d.clear()
        _alias_d.update(_alias_fn())
    # 图标/圆角位图都是按颜色缓存的，换主题必须清掉（模块首次导入时这两个表还没建好）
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
        'file': 'account_v2.8.1.py',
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
    'theme': 'light',              # light | dark
    'tool_dirs': [],
    'launch_mode': 'embed',        # embed | window
    'prefer_external_source': False,  # v1.9：True=仍读磁盘最新 .py（旧行为），False=用内联源码
    'dnd_in_embed': False,
    'unity_theme': True,           # 把内嵌工具的配色/字体统一到外壳视觉语言
    'unity_buttons': True,         # v1.5：底部「开始…」主按钮统一成同规格圆角按钮
    'fresh_tool_lists': True,      # v1.5：每次打开工具都清空它自带的文件列表
    'hide_tool_bars': True,        # 隐藏工具自带的品牌标题栏（避免与外壳页头重复）
    'po_out_dir': r'D:\工作\每周研发订单处理\处理后数据',
    'po_files': [],
    'window_geometry': '',
}


# 由 设置 →「优先读取外部脚本」控制；模块级工具函数要用，所以放在这里。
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
# 三个原始工具的代码全文（zlib+base64）。放这儿 = 一个文件走天下：
# 换电脑、拷 exe 都不用再带 工具源码\*.py。original .py 一个字没改。
_EMBED_SRC = {
    'bom': ('BOM二供识别工具.py',
      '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\
      mHu2O2GuvQXZTe7Zbr3Vk3DNdG11j7vC6HFXGD3uCqPHXWH0JFxb3dPpmunerE73ZnW6N6vTvVmd7s3qdG/WV66Z7s36yrVZ\
      vcdcM11RQ7Y7aleOQbYbx/oOu2a6EtbnYklSd7LggyMJFJ2Y1G5LMMNQv3ONSkhmbRKpq9ot071sr2tmnbK1WUOzYy7Z1D7S\
      7jyloU9/bMxUN59trT3GQJk749VH52i6qQQlZ4dlojsu07HzErugrGMXlB3YeYldUHZgF5Qd3nmJXVB2eBeU9bkJYZ+rhHf0\
      uUp44rBrpivqxOE6qF0HT8JlhUqzG92zm9yzm92zW9yzW12zI2H3bHeuRdy5FnHnWsSVa32ume7dSeY+XRbV+eWt1VmrjC7M\
      qY/OowObpIO8ai/Ow3+3J2bVhSkeAXrehJVW+hHwRj8S3tjHwNvpNkt1us9Sne6zVKf7LNXZ6zrQOntdBxpkN7lnN7tnuw20\
      z3c8TX2+i2nq811MU93HXMjuPubaXd3HXLur+5hrd3Ufc+0uyG50z25yz252z25xz251zXbVi5DtzrWIO9ci7lyLuHMt4sa1\
      voM7lY++gzuXw76DO5VDEj1Ri2zMdJFDkh11z465Z8ddshMJ10xXwhIJV8ISCVfCOttdM11r7mx3rfmLTtdMV9RfdNZB7dqo\
      Lzpdud2bcM10JazXndu97tzuTdQhzEUdkewm9+xm9+wW9+xW12wXdUSy3bkWcedaxJVrna6Z7v110DWzTln3vu52zXRH3e2O\
      utc1szZqGrvlllm7LA312p21pr75VZ1fqW2zEdw7VPK0TPSjUhT7eNi723fa2u72nXOoe6f+DFomtosy8V2UaXSM5aF5TR+T\
      91QVfjTsLR8Ve+vHxE71uPd+JKGeH4kexL3rFa037I07by3t3R2WqTl5kuzIh1+2U7yxj8c8ahp+LNwfs9u5YfrRsH9UrlNF\
      +9GwN35U7E0fFXvzR8Xe8lGxt3487IcP7FRhHd7pNgAtE91FmdguysR3UaZxF2WadlGmeRdlWnZRpnXnZXY+te/USMUSO5ec\
      nRuppExsF2V2LDndfTsvsQsO9O2CA3274EDfbjiw87HT3bfzsdN3eOclXFarJDu6C5SxXZSJu5PRuAuUO+RfX3vfjkceOWu1\
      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\
      zeXt2xPb69/5SHiIDyOzfAELq3u/3F+fYN8n8ebGxqZWHx6nzOfkoTbfUD5V9tGHHaHeNgxBiQdMZA6nRhwJFKrv9/vosXn0\
      8fKeDAzURmMrDtIPSk/OEAQH9ifaOxOAICgSb4aivLfUIXK0ozg8WBwsnhYaFw2aZA6mGxKNE5RSJegznnj4y77EgZpos7lC\
      6O9yqZxL45DoTZeKuMQpWcWro/lA9EDCPkwSndHOZp+3AcFgRep8nzTFm+Mt+3kqzo1tkailOx347olscze2t+5v7mgi3Ujw\
      /X+4o5pLgz7MFjPCRIDXmo2kSjI6XFJpnBfE83xEAlGVnQx1lnBbgoOS+b6jvQesxywMFjLqTRLNO0fPNUZ7xHzVO6nUcgs6\
      r26I1ERB2EG8tlggNIKrUiWXkdt8eXmoTPRAPt/mO+OzWWRDrs3P4s6Tf7BcCLLXMIFgTBKaT+CKBX/S+hyn48KPHDEkGDHw\
      FWZP30AAX1TwwWICJ+tMjdtYoAATVDSlKA3vv8otDg39H6Wb8jDwPtttiHAQFj1+318SaKP8FTo3KR7/FQC65NQpmQIMDdl6\
      HgDF2Xp0MAkpzOThYkweqZDSwxmiZk634TT/5z+fHBNYNkjFf/9ouVws+MWCbax0cXg4BTJPsJjnEmCJOFed0OecGmssOn5t\
      MwNLt81dtnlgMNMWroV758OUPOWioN7KQvuitfQe5Rz+hzDxDAYKEx5aO4QarWzIoY7SOUOaabat0paeKowOk3DGYgmYj4sS\
      pBl47ROfC0KX2tRFdWaN3ljzx8atysY1vCzr7SakSJ9JNB0+KudWqtO/VJdfajfm8DIasotCL8LcWn+49fadOv/r1tvHuJcy\
      M739zyWLVy3rqhMFi5WqKqqd2GQGUhZnnPKDQdAozNeAsgsfuUbrlkgYaTWzJdpLuVTeRw5jGUbEiTbGk6ETrrYPU52s3qiT\
      CiWkob+t1Y0ixnsm52RRaJoNdCG3V2FS+9h5NqVvripLdgFsI8pU0+eHjvTVbEwkbJPBrNM6afVb9YXzOomuxyzGPVuyS9uL\
      r7a/fYKHDKdntHvzNFVwLJfIDcm6mOjrEvPsSW3NprCL3+V9ZlhChsigcnFEny9P+5wA0UEzkjqBkYPES2GSBtoWAszaodvz\
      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\
      06+/nuWFwom2Ti692Gwut+ea8H8BCvjshg=='),
    'cost': ('account_v2.8.1.py',
      'eNrtfWtzFEey6Hf9ij7tc4IeGI+lEWBQrHwDhPBywxgW8Pr4yLoTo5mWNKvRzNzuEZKWqxvCRkjiKda8HwZsMPjBw2sMAgmI\
      OD9lre4ZffL+hJtZj+6q7uqZHgG7PicusWv1dFdlZWVlZWZlZWUVRitlq6qV7bYCfbInvUfL5E9/sssl/pyrTlZMu23QKo+y\
      Z419GS+U6Df+O2uVCqUh73d12DKzeXjjvRiBGqalZW14pBD5K1ZisFA084VssTyU1EZN284OmQPliaRWhfKsSLliliqTE0Va\
      n/9K2dXJoo/a3mwVoJZ2ForFpLatWBgqjZqlalLbWS5VAxXHqoWiV2/IrGZy5eLYaClTNBEELbx31we8xK5RwClJ/xwYaWt7\
      S+sO/tM6UtrHhVK+PG5rzqnrtbPXV7+/6C7OaDv27tLcI9dr12+HK7VVrcmuNg3+USKngLr5IvRrOFe2zNR+s7rXKueAJDsq\
      hW1AabMEz0Y60WZO5MxKVeslfwrlEgXiQQtDHLNNqzMtQty7i0A0EqSGGiD+q2RtGzrsnn1Rv3nC66J7/Lx7/Ln7eM49/ED7\
      eHdmx749e3fu+qB3v9E+0Z7u7Ewk8W3Pnr2f7Nh2YBu+bN+4zX/5/gd7tm/7wP+0NeGTgqKqdSt7QEoMli1t1B7SCiWtjzaX\
      1GgL7O/Wfh9/1vOe4WxpyKTo76ZMBowCg20ApKTWEUVT1v33WvnX1sZnRWqQtMF/GuuAKWFk1yW1XLZqDpWtye6PAL+P6Xdg\
      /3J+rGh2r+OMui6hZrZ0SnOOzjg/n1hZPryyeLk2/617/lJt+XztxuH6nSPO3CXn2RcKduvZs29vZu+2fQcye/f17tz17737\
      gcx9pJ/rOrb1bNsBiOHD9t3soWcfe9jRyx/eZw/v8zfvH2APu3vWJT1Yu/nn3fvZw14OdH8Pf+Bl9u9lDwf2eSD2Aj7kLTz0\
      8ocP2cMHPexhNy+zl7/5wwH2sK9XgLVvJ3/7CXvY/zF7OLCbl0vv7dm+B9/iwzb+trP3D9u241t86OEP+9kDRRIf+KeeHfxh\
      N384IMDq5W97D/CHj9nDTg709xzWXv7pwPseiP2fbP+IvN3/SW8ve9i5jT38YSd72M8/7ffevM8f9vKH/Rzoxp5tPR/wH5v2\
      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\
      dm7b2aMnxDFJ8zRJ7vmn7s05DAi/8sg9dXt1+jKGXeJd9Ru0AgCqDJerZTJ+M7fpPfTO05/cpTPOlRfOj5/9ujy3evilszyt\
      HcgV3zkwojkPnmq7evaQnC4kT3pt+dnqpSe/Ls/7niIwqHMwhwsYUR2+BkRKLy2mu8YU09libqyYrZatzHA+BYD0wL0Zkbmp\
      W6oY3erW9Nb05o2da2xaqi3c6SEa7CR4USZRaAkWTNiYaCEjF/o8yfAWRitlq6rtwhwRSfrnwIiyipVFy4mUSJHktbDqBc5A\
      r5Ch73t/+7aIDCRvac4CpmZ3Ty+svLiidWye6NiMISw3Zle/uujeOA1MsbJ4SutMT3Sm4f3K0pJz7CZ/f6u2dGT1+4vu4gzl\
      NHXsM7J8Btk007GZ43hgJLUXmZb8MAD5lGWSKWN0bE4CFgnW29Q+k9x8BQu81AfbPuz5jz37I9KaCM10pps305lOQqfW2AyZ\
      wN7EM2jGSAmBpNztRINF1CvkXJPFCvX7ZcaJ5BYvY6FfeSpoKc+7XMazidAss4Ujcl4JKfcyOavjgRb3dHiyZrxdIdgGUbC5\
      YTMHFuAELKuswM04pFSxPFTOFEaHQkGRDM/qGIadTuIWYAB+DoiKmTuyk6CNgx8tcxAYYBjxq1qmGe4/ws1b2SF6AadV9i61\
      IVvgEoGxhkq5smMomUIejPmsPSJiiHMUFIfv6ILfoES835ivzfAhQUuD5YwNXTJLJKMOWGbvvKNhJlzNGKePXt3J6Lo0LY5Y\
      eThQWaHhBvVD41MTh4anNhyagP9PTukCKaQRUFGCfAKMqtWR1H58DtEaX6aqw+aomRmzQUODfTOqKwv5qlJODN4zZlfLo6nf\
      e+7w1AGwNYZghO2BrBW4DKsKK/ChYebzfas33btlZ3ugyEA2NzJEFupQoj29ZWPPu0Egw4XcSAngd29uCye2jIHyARgOvA+l\
      Ucs7yb9AicGCWczHKAZ06Aa7+8X9+vMHq1dmVpfO4PVXATUICw3KEt3pdNx+eKinfg/rVxCU6DFXtwYKFbc0QPkGOtaxc9PO\
      rSIbyZM1wEcIPUPMN+TsYCsd7V4zgRr0or5Qha2BcgPVUkQxwQQLG/BgKK/efIwn7b44XJs/4TxYrs995167qbDYPa4pVzID\
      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'),
    'po':  ('everyweek_RD_PO.py',
      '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'),
}
_EMBED_TEXT = {}          # key -> 解压后的源码全文（懒加载，只解一次）


def embedded_source(key):
    """取内联的源码全文；没有内联返回 None（这种情况才回退到读磁盘）。"""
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


_EMBED_CODE = {}          # key -> (语法树已编译好的 code 对象, 文件名)；见 precompile_tool


def precompile_tool(key):
    """把内联源码先 compile 成 code 对象存着：exec 时可以少一次全文编译。"""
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
    """执行工具源码：有预编译好的 code 就直接用，否则现场 compile。"""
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
    """给工具一个「看起来像自己」的 __file__，它才会去正确的目录找自己的图标/配置。

    优先用磁盘上真有的那个 .py（本机开发 = 工具自己的目录，资源齐全）；
    磁盘上没有（换电脑部署）就退到「工具源码」目录里那个同名的位置——
    目录存在就够，工具的 BASE_DIR 能算出来即可。
    """
    if path and os.path.isfile(path):
        return path
    name = embedded_name(tool['key']) or tool['file']
    for d in (os.path.join(BASE_DIR, '工具源码'), os.path.join(RESOURCE_DIR, '工具源码'),
              BASE_DIR, RESOURCE_DIR):
        return os.path.join(d, name)
    return os.path.join(BASE_DIR, name)


# ------------------------------------------------------------------ 工具源码查找
def _search_dirs(cfg):
    """候选目录（按优先级）：

    ① 用户在「设置」里指定的目录（显式意图优先）
    ② 三个工具原本所在的目录（本机开发时永远用最新版本）
    ③ exe/脚本 同级的「工具源码」（换电脑部署时用）
    ④ 打包进 exe 的内部副本
    ⑤ 本文件所在目录
    """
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
    """找到该工具原始脚本的绝对路径；找不到返回 None。"""
    fname = tool['file']
    stem = os.path.splitext(fname)[0]
    dirs = _search_dirs(cfg)
    for d in dirs:                                    # 先精确匹配
        p = os.path.join(d, fname)
        if os.path.isfile(p):
            return os.path.abspath(p)
    for d in dirs:                                    # 再按前缀匹配（容忍版本号改名）
        try:
            if not os.path.isdir(d):
                continue
            for name in sorted(os.listdir(d)):
                if name.lower().endswith('.py') and name != os.path.basename(__file__):
                    if os.path.splitext(name)[0].startswith(stem):
                        return os.path.abspath(os.path.join(d, name))
        except Exception:
            continue
    if deep:                                          # 最后在配置目录里递归找一层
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
    """取这个工具要执行的源码全文。

    ★ v1.9：默认取**内联**在本文末的那份（`设置 → 优先读取外部脚本` 打开时才读磁盘，
     behaviour 和 v1.8 一致：本机改了原始 .py，外壳下一次打开就跟上了）。
    """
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
    """把工具源码作为模块执行到独立命名空间；不在原始 .py 上做任何改动。

    关键点：临时把 sys.frozen 置 False，让原脚本按「脚本模式」算 BASE_DIR
    ——也就是它自己所在目录，于是图标、配置 json 等资源跟平时双击运行完全一致。
    """
    src, stamp = tool_source(tool, path)
    key = (tool['key'],) + stamp
    if key in _NS_CACHE:
        return _NS_CACHE[key]

    ns = {
        '__name__': 'rdtoolbox_tool_%s' % tool['key'],   # 不是 __main__，不会自动跑它的 main()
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
        if stamp[0] == 'embed':        # 内联源码：复用预热编译好的 ast（没预热就现编）
            exec_tool_source(tool['key'], ns, tool_dir_for(tool, path))
        else:
            exec(compile(src, tool_dir_for(tool, path), 'exec'), ns)
    finally:
        if had_frozen:
            sys.frozen = frozen_val

    # 内嵌模式：原生拖放会改写子窗口的窗口过程，跟外壳的 Tk 窗口共存不稳，默认关掉
    _NS_CACHE[key] = ns
    return ns


def clear_ns_cache():
    _NS_CACHE.clear()


class HostFrame(tk.Frame):
    """伪装成 Tk 主窗口的 Frame：原始工具拿它当 root 用，界面就长在这里。

    configure / after / bind_all / winfo_* 等 Frame 本来就有；
    这里只把「只有顶层窗口才有的那几个方法」补成安全空操作。
    """

    def title(self, *a, **k):
        return ''

    def geometry(self, *a, **k):
        return ''

    def wm_geometry(self, *a, **k):
        return ''

    def minsize(self, *a, **k):
        return ''

    def maxsize(self, *a, **k):
        return ''

    def resizable(self, *a, **k):
        return ''

    def iconphoto(self, *a, **k):
        return ''

    def iconbitmap(self, *a, **k):
        return ''

    def iconname(self, *a, **k):
        return ''

    def protocol(self, *a, **k):
        return ''

    def attributes(self, *a, **k):
        return ''

    def wm_attributes(self, *a, **k):
        return ''

    def overrideredirect(self, *a, **k):
        return ''

    def transient(self, *a, **k):
        return ''

    def state(self, *a, **k):
        return 'normal'

    def wm_state(self, *a, **k):
        return 'normal'

    def withdraw(self):
        return ''

    def deiconify(self):
        return ''

    def group(self, *a, **k):
        return ''

    def wm_title(self, *a, **k):
        return ''

    def bell(self, *a, **k):
        return ''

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
# tkinter 的 Frame/Button 一定是直角，所以圆角统一用 Pillow 画成位图垫在底下：
# 4 倍超采样 + LANCZOS 缩放，边缘干净；位图不带透明通道（已把底色调和进去），
# 贴到 Canvas 上不会有锯齿或黑边。
_IMG_CACHE = {}


def _hex2rgb(c):
    s = str(c).strip().lstrip('#')
    if len(s) == 3:
        s = ''.join(ch * 2 for ch in s)
    if len(s) != 6:
        return (255, 255, 255)
    return tuple(int(s[i:i + 2], 16) for i in (0, 2, 4))


def _rounded_photo(w, h, radius, fill, outline=None, ow=1, backdrop=None):
    """圆角矩形位图（垫在控件底下当圆角底）。

    ⚠️ ★ 性能：老写法把**整块矩形**做 4 倍超采样——1165×419 的卡片要画
    4660×1676 ≈ 780 万像素再 LANCZOS 缩回来，实测单张 **207 ms**；一页 6 张卡片
    就卡掉 600 ms 以上，而且 <Configure> 在布局稳定之前会来回触发好几次，
    用户看到的就是「每打开一个板块都要卡几下，圆角才出来」。
    现在只对**四个角**做超采样，中间大片用普通矩形直接铺平，形状完全不变，
    单张降到 1~3 ms。
    """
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
        # 太扁 / 太小：退回整块超采样。这些尺寸本来就只有几十微秒到 1ms，
        # 而且小图整块超采样的抗锯齿比「只有四个角超采样」略细腻。
        ss = 4
        W, H = w * ss, h * ss
        im = Image.new('RGB', (W, H), brgb)
        rr = max(0, min(r * ss, W // 2, H // 2))
        box = [0, 0, W - 1, H - 1]
        ImageDraw.Draw(im).rounded_rectangle(
            box, radius=rr, fill=frgb, outline=orgb,
            width=max(1, lw * ss) if orgb else 0)
        im = im.resize((w, h), Image.LANCZOS)
    else:
        im = Image.new('RGB', (w, h), brgb)
        d = ImageDraw.Draw(im)
        # 中间整带 + 上下两条（都避开四角），这些都是纯色填充，代价极低
        d.rectangle([0, r, w - 1, h - 1 - r], fill=frgb)
        d.rectangle([r, 0, w - 1 - r, r - 1], fill=frgb)
        d.rectangle([r, h - r, w - 1 - r, h - 1], fill=frgb)
        if orgb:
            d.rectangle([r, 0, w - 1 - r, lw - 1], fill=orgb)
            d.rectangle([r, h - lw, w - 1 - r, h - 1], fill=orgb)
            d.rectangle([0, r, lw - 1, h - 1 - r], fill=orgb)
            d.rectangle([w - lw, r, w - 1, h - 1 - r], fill=orgb)
        # 四角：画一张 (2r×2r) 的「内切圆角」超采样图，裁四个象限贴回去。
        # 2r×2r + radius=r 正好退化成圆，四个象限就是四个圆角。
        # 用不透明的 RGB（底色打底）而不是 RGBA：透明边过渡会让 RGB 插值向黑，
        # 贴上去会在角上留一圈深色毛边。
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
    """父容器的「实际视觉底色」。

    Card 是把底色**画**出来的（Frame 自己的 bg 是它外层的底板色），所以嵌套卡片、
    卡片里的按钮/胶囊取底色时，必须取 Card 的 fill，否则圆角会压出一圈灰边。
    """
    fill = getattr(w, '_fill', None)
    if fill:
        return fill
    try:
        return w.cget('bg')
    except Exception:
        return C_BG


class Card(tk.Frame):
    """圆角卡片。用法和普通 Frame 完全一样（内容照常 pack 上去）。

    实现：Frame 自己刷成背景色，底下垫一张 Canvas 画圆角矩形，
    内容控件是后建的，天然盖在 Canvas 之上；圆角以外的部分是背景色，
    所以和底板无缝衔接，不会出现方角。
    """

    def __init__(self, parent, radius=12, fill=None, border=None, backdrop=None, **kw):
        self._backdrop = backdrop or _parent_bg(parent)
        tk.Frame.__init__(self, parent, bg=self._backdrop, highlightthickness=0, bd=0, **kw)
        self._fill = fill or C_CARD
        self._border = border
        self._radius = radius
        self._cv = tk.Canvas(self, bg=self._fill, highlightthickness=0, bd=0)
        self._cv.place(x=0, y=0, relwidth=1, relheight=1)
        tk.Misc.lower(self._cv)          # 注意：Canvas.lower 被 Tk 重载成 tag_lower 了
        self._img = None
        self._last = None
        self._cv.bind('<Configure>', self._redraw)

    def set_fill(self, color, border='__keep__'):
        self._fill = color
        if border != '__keep__':
            self._border = border
        try:                             # 未画出圆角底图时露出的也是卡片色，不露洞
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
            # 还没被 map：先按需求尺寸画一版，第一次露脸就是圆角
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
    """（兼容旧调用）圆角卡片。accent 参数保留但不再画左侧竖条——
    三个工具统一没有竖条纹，避免「为什么这个有一条、那个没有」。"""
    kw.pop('accent', None)
    return Card(parent, **kw)


class RButton(tk.Canvas):
    """自绘圆角按钮：主操作=实心强调色，次操作=白底描边，幽灵=无底无边。

    自绘原因：tk.Button 天生直角 + 一圈系统边线，跟这套圆角界面放一起很突兀。
    对外接口尽量兼容 tk.Button（config(text=/state=/command=)、invoke、['state']）。
    """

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
        # v1.5：主按钮可以钉死尺寸。三个工具底部那颗「开始…」必须长得一模一样，
        # 而按内容自适应宽度的话，「开始清洗」/「开始成本核算」/「开始识别二供」
        # 三个字数不同 → 宽度天然不等，摆一起就露馅。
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
        # v1.9：换皮时必须保留原按钮的 fill/expand（例如同列两个按钮都撑满整列），
        # 于是这里会被 pack 拉到比自然尺寸宽。Canvas 自己不会重画，
        # 得盯着尺寸变化补一张新的圆角底图，否则右边的拉长部分没有底图。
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
                # v1.5：钉死尺寸的主按钮，图标 + 文字当作一个整体居中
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
        """尺寸被 pack 拉伸后按新尺寸补画一次（只在真的变了尺寸时才画）。"""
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

    # ---- 兼容 tk.Button 的接口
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
            if not self._fixed_w:          # v1.5：钉死尺寸的主按钮不跟着文字改宽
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
        """text/bg/fg 任一为 None 时沿用该 kind 的默认配色。"""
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
    """一句话状态小标签（环境自检、模式提示）。"""
    c = Pill(parent, 'idle', text)
    c.render(text, tint or (C_CHIP_OK if ok else C_CHIP_ERR),
             fg or (C_OK if ok else C_ERR), None, dot=False)
    return c


_BADGE_FONT = {}


def _badge_font(px):
    """微软雅黑粗体；找不到就退回 Pillow 默认（字会难看，但绝不能崩）。"""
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
    """圆角序号徽标位图。

    做成位图而不是 Canvas 文字，是为了让**内嵌工具里那些被改造过的徽标**
    和外壳自己画的徽标像素级一致——工具各自的 width/pady 不一样（BOM 用
    width=3+pady=2，我们自己生成的是 width=2+pady=1），相邻两个卡片上的
    「1」「2」大小就不一样，一眼能看出来。
    """
    fg = fg or C_ON_ACCENT
    backdrop = backdrop or C_CARD
    key = ('badge', str(num), color, size, radius, fg, backdrop)
    hit = _IMG_CACHE.get(key)
    if hit is not None:
        return hit
    from PIL import Image, ImageDraw, ImageTk
    size = max(int(size), 6)
    ss = 8                                      # 徽标很小，超采样倍数给足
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
    """圆角徽标位图做成 Label —— 用来就地改造工具自带的「方角数字块」。"""
    bg = _parent_bg(parent)
    lb = tk.Label(parent, bd=0, highlightthickness=0, padx=0, pady=0,
                  width=0, height=0, bg=bg)
    lb._badge_img = _badge_photo(num, color, size, backdrop=bg)
    lb.config(image=lb._badge_img)
    return lb


def step_badge(parent, num, color=C_PRIMARY, size=20):
    """步骤序号圆角小方块——比「1  xxx」这种纯文本编号更整齐，也更好认。"""
    bg = _parent_bg(parent)
    c = tk.Canvas(parent, width=size, height=size, bg=bg, highlightthickness=0, bd=0)
    c._img = _badge_photo(num, color, size, backdrop=bg)
    c.create_image(0, 0, anchor='nw', image=c._img)
    return c


class _Toggle(tk.Frame):
    """自绘勾选 / 单选：纯色方块配矢量对勾、抗锯齿圆环。

    系统默认的勾选框是上一代的立体感控件，跟这套扁平界面放一起很跳；
    ttk 的 clam 主题又没法稳定地改指示器颜色（会直接画成空白）。所以自己画。
    """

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
                    self.mark.config(text='●' if on else '○', fg=C_PRIMARY if on else C_HINT,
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
    """把事件绑到整棵子树——让整张卡片都能点、都能 hover。"""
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
    """整棵子树 hover。离开时按指针坐标判断是否真的出了这张卡，
    否则在子控件之间移动会疯狂闪烁（Enter/Leave 是逐控件触发的）。"""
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
    """鼠标滚轮：指针在本区域内、且不在自带滚动的控件上时才滚动。

    嵌套滚动容易互相打架（列表/文本框自己也要滚），所以这里做一次让位判断。
    """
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
    """返回 (外壳容器, 真正放内容的 Frame)，内容超高时出现细滚动条。"""
    bg = bg or C_BG
    wrap = tk.Frame(parent, bg=bg)
    canvas = tk.Canvas(wrap, bg=bg, highlightthickness=0, bd=0)
    vsb = ttk.Scrollbar(wrap, orient='vertical', command=canvas.yview, style='Thin.Vertical.TScrollbar')
    canvas.configure(yscrollcommand=vsb.set)
    canvas.pack(side='left', fill='both', expand=True)
    # ★ v1.6：滚动条泊位常驻，内容区宽度不随「要不要滚动」变化（见 GUTTER）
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
    """工具自己声明的最小窗口高度（源码里的 root.minsize(w, h)）。

    低于这个高度它就会把内容压扁——典型症状是底部状态栏和别的文字叠在一起。
    所以宁可给它一条滚动条，也不压缩。这里只是「读一下它的声明」，源码零改动。
    """
    hit = tool.get('_min_h')
    if hit:
        return hit
    h = 600
    try:
        src = None
        try:                       # v1.9：优先用内联的那份，磁盘上没有也算得出来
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
    """内嵌工具容器：工具需要的空间比工作区高时，自动给一条细滚动条。

    三个原始工具都是按「自己那个窗口的高度」排版的，塞进更矮的区域会被压缩，
    典型症状就是底部状态栏和别的文字叠在一起。这里给它们一块至少等于
    自身需求高度的画布——装得下就完全不滚，装不下就滚，绝不压缩。
    """

    def __init__(self, parent, bg=None):
        bg = bg or C_BG
        tk.Frame.__init__(self, parent, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self.vsb = ttk.Scrollbar(self, orient='vertical', command=self.canvas.yview,
                                 style='Thin.Vertical.TScrollbar')
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.canvas.pack(side='left', fill='both', expand=True)
        # ★ v1.6：滚动条泊位常驻（见 GUTTER 的说明）——有没有滚动条，内容区一样宽
        self.gutter = tk.Frame(self, bg=bg, width=GUTTER)
        self.gutter.pack(side='right', fill='y', before=self.canvas)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor='nw')
        self.scroll_shown = False
        self.min_height = 0            # 工具自己声明的最小高度：低于它就不压缩，改给滚动条
        self._last = None
        self._host = None
        self._fit_at = None
        self._fit_job = None
        self.inner.bind('<Configure>', self.sync)
        self.canvas.bind('<Configure>', self._on_resize)
        self.canvas.configure(yscrollcommand=self.vsb.set)
        _bind_wheel(self, self.canvas)

    def watch(self, host):
        """接线：告诉容器「里面装的是谁」，之后压扁了会自动加高。"""
        self._host = host

    def _on_resize(self, _e=None):
        self.sync()
        ch = self.canvas.winfo_height()
        if self._host is None or ch <= 4:
            return
        # 只有变小的时候才需要重新试算（变大绝不会出现压扁）
        if self._fit_at is not None and ch >= self._fit_at - 2:
            return
        if self._fit_job is not None:
            try:
                self.after_cancel(self._fit_job)
            except Exception:
                pass
        self._fit_job = self.after(140, self.autofit)

    def autofit(self, host=None, step=40, tries=10):
        """自动试算：一旦发现工具里的文字被挤到互相重叠，就把画布加高一点，直到不再重叠。

        比写死一个最小高度靠得住——每个工具、每种窗口尺寸都能自适应；
        而且它不会去改工具源码，只是多给点地方、必要时给条滚动条。
        """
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
# 全部图标都在 24x24 网格上定义，用 Pillow 8 倍超采样后 LANCZOS 缩放，
# 所以是抗锯齿的干净线条；万一没装 Pillow，自动退回 Canvas 直绘（不打补丁也能跑）。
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
    """圆角色块 + 矢量图标，作为「应用图标位」使用（全局统一 30% 圆角）。"""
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
    """主题选择器里的缩略预览：一张小卡片 + 色块线条，一眼看出深浅。"""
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
    """追加式绑定，不会顶掉原工具自己写的 hover 处理（后绑定的后执行 → 以我为准）。"""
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


# ================================================================== 视觉统一引擎
# 内嵌的三个工具各有自己的配色（例如成本核算是 #0284C7 的天蓝 + 一堆灰阶）。
# 这里在**完全不动它们源码**的前提下，把「同义异色」映射到外壳的设计令牌上，
# 顺带把按钮统一成「主操作实心 / 次操作白底描边」两种形态。
def _alias_table():
    """别名表**必须在切主题时重算**——它存的是令牌的当前色值，
    若在模块导入时一次性求值，深色下会把标题刷成浅色主题的近黑色（黑字压黑底）。"""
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

# 工具界面里的彩色 emoji（📁📋💱🗑 等）和 ▶ —— 只改显示文案，不动任何变量与逻辑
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
    """相对亮度 0~1。"""
    r, g, b = _hex2rgb(hexv)
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255.0


def _sat(hexv):
    """粗略饱和度（RGB 极差）——用来区分「强调色」和「灰阶」。"""
    r, g, b = _hex2rgb(hexv)
    return max(r, g, b) - min(r, g, b)


def _map_color(v):
    """把工具源码里的颜色归一到外壳设计令牌。

    浅色主题：只认已知别名表（保守，不乱改）。
    深色主题：别名表之外再按亮度做事——浅色面翻成深色面、深色字翻成亮色字，
    饱和度高的是强调色，原样保留（否则蓝色主色会被误判成深色文字）。
    """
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
    if L <= 0.28:                     # 深色 → 亮色文字（饱和度不影响：深蓝标题也要提亮）
        return C_TEXT
    if _sat(s) > 60:                  # 中亮度的强调色：原样保留（否则蓝色主色会被判成文字）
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


# 老控件常用系统命名色（Windows 下是 SystemButtonFace 这类，深色主题下会变成一块亮斑）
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
    # 注意：bg 在 _OPT_KEYS 里排在 fg 前面，所以轮到 fg 时 bg 已经映射过了。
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


# 三个工具底部那颗主操作按钮的统一规格（逻辑像素）。
# 定死是因为「开始清洗 / 开始成本核算 / 开始识别二供」字数不同，
# 按内容自适应宽度出来的按钮宽窄不一，并排一看就知道不是一个软件。
MAIN_BTN_SIZE = (176, 44)


def _strip_btn_deco(t):
    """去掉按钮文字里的 ▶ 和多余空格（_clean_text 的纯函数版，不改控件）。"""
    t = _EMOJI_RE.sub('', str(t or ''))
    return re.sub(r'\s{2,}', ' ', t).strip()


def _is_main_action_btn(w):
    try:
        return w.winfo_class() == 'Button' and '开始' in str(w.cget('text'))
    except Exception:
        return False


def _mirror_btn(src, dst, delay=300):
    """把原按钮的 text / state 变化镜像到替代它的圆角按钮上。

    为什么需要：工具在跑任务时会 `self.btn_run.config(state='disabled')`、
    跑完再 `text='▶  开始成本核算', state='normal'`。替代按钮不跟着同步的话，
    视觉上一直是可点的亮蓝色（实际的重复点击仍会被原按钮的 state 挡住，
    因为新按钮点下去走的是 `src.invoke()` —— Tcl 在 disabled 时不会执行命令，
    所以这里只影响观感，不影响正确性）。
    """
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
    """把内嵌工具底部的「开始…」主按钮换成外壳的圆角按钮，并钉成同一尺寸。

    原来它们是 tk.Button —— 天生直角（跟这套圆角界面放一起很跳），而且各自
    font/padx 不同：BOM 是 微软雅黑11 + padx30、成本核算是 微软雅黑10 + padx26，
    两个按钮的宽和高都对不上。这里只换外观：**原按钮只藏不销毁**，
    新按钮点击时转调 `原按钮.invoke()`，命令、可用状态、运行中禁用全部照旧。
    """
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
            # 原按钮：撤下布局但**保留对象**（invoke 还要用），顺便标记一下免得再被扫到
            w.pack_forget()
            kw = {}
            for k in ('side', 'padx', 'pady', 'anchor'):
                if k in info:
                    kw[k] = info[k]
            kw.setdefault('side', 'right')
            # 不再 fill='y'：高度已经钉死，fill 会把 Canvas 拉长、圆角底图露出白边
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
# 三个工具的「栏位」原来是各写各的，并排一看就是三份不同的界面：
#   · 卡片外层内边距 14/16/17 都有、卡片内容 14/16/17/18/20 都有 —— 卡片就比
#     正上方那张页头卡片窄一截（「左右宽度和上面的不一致」）；
#   · 底部操作栏高度一个 98 一个 86，内边距 18/20/17 —— 进度条因此
#     969 / 961 / 987 三种宽度；成本核算那边还被图例+状态行挤得只剩 7px 高，
#     另一页同样是 18px（「进度条有的宽有的窄」）；
#   · 图例色块的 solid 边框用的是**底色本身**，白底色块的框就是白的，
#     压在白色卡面上等于没框（「图例标记有的带框有的不带」）；
#   · 工具自带的按钮是直角 tk.Button，外壳是圆角自绘按钮，混在一起很跳
#     （「按钮需要调整到和图片一样的格式」）。
# 下面这一组函数在**运行时**把它们掰到同一套规格，工具源码一行业都不用改。
DOCK_H = 96          # 底部操作栏高度的**下限**（真实高度按内容量出来，见 _dock_need）
DOCK_PADY = 8        # 操作栏内容层上下内边距
DOCK_GAP = 16        # 状态区与主按钮之间的间距
DOCK_SLACK = 4       # 量出来的内容高度之外再留的余量
BAR_THICK = 8        # 进度条粗细
BOX_MIN_W = 1000     # 只对「占满整行」的容器做边界对齐
CARD_INSET = 16      # 卡片内容相对卡片外框的缩进（页头卡片就是这个值）
PAGE_PAD = 14        # 卡片离页面左右边的距离
# ★ 滚动条泊位：**永远留着** 12px，不管这一页当下要不要滚动。
# 留着的原因：内嵌工具的内容区宽度 = 页面宽 - 泊位。泊位要是「要滚才有」，
# 那么工具页（要滚）比自建页（不用滚）窄 12px，卡片右边界就永远差一截——
# 「左右宽度和上面的不一致」根子在这。留成常驻泊位后，所有页面统一 1185，
# 而且有没有滚动条内容都不跳。
GUTTER = 12


# ★ 操作栏高度不写死，改成「量出来 + 三页共用一个值」：
#   这套界面开着高 DPI，「微软雅黑 9」一行就有 30px。写死的高度会把状态行压到
#   9px（文字被裁）、把进度条压到 2px（成本核算那页就是）。所以谁先量出更大的
#   需要，就把统一高度抬上去，并回头把**已经建好的**操作栏（含自建页那条）一起抬。
_DOCK_BOX = {'h': 0, 'docks': []}


def _dock_register(dock):
    try:
        if dock is not None and dock not in _DOCK_BOX['docks']:
            _DOCK_BOX['docks'].append(dock)
    except Exception:
        pass


def _dock_apply(h=None):
    """把统一高度刷到所有已登记的操作栏上（内嵌工具页 + 自建页）。"""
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
    """量出状态区（图例行 / 状态行 / 进度条）真正需要的高度，含各自间距。"""
    h = 0
    try:
        for k in inner.pack_slaves():
            a, b = _pad_pair(k.pack_info().get('pady', 0))
            h += max(int(k.winfo_reqheight()), 1) + a + b
    except Exception:
        pass
    return h


def _walk(widget, maxdepth=None):
    """深度优先遍历控件树（宽进宽出，遍历中改布局也不会炸）。

    ★ v1.8：可选 `maxdepth` 限深。每次 winfo_* 都是一次 Tcl 往返（几十 µs），
    全树几百个控件的遍历一趟就是几十毫秒——找进度条 / 图例这类「就在 dock
    底下三四层」的目标，限深后能把几百次往返砍到几十次。
    """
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
    """pack/grid 的 padx 可能是一个数，也可能是「左 右」两个数。"""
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
    """把 pack 里的 w 挪到「左边界 left、右边界 right」——改的是 padx，不是位置。

    只动内边距的好处：不动 pack 顺序、不动控件自身的对齐方式，
    窗口一变宽窄，控件跟着原来的规则走，不会因为写死坐标而错位。
    """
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
    """w 底下那些「占满整行」的内容容器（排除底部操作栏——它是 side='bottom'）。"""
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
    """顺着「只有一个内容容器」往下走，找到直接装着卡片的那一层。

    二供识别：host → wrap → 工具自己的画布 → main（下面是 4 张卡片）
    成本核算：host → main → main_content（下面也是 3 张卡片）
    两个工具层级不一样，但「再往下就有两张以上卡片了」这个判据是通用的。
    注意判据里「两张以上」用的是**矮的也算**（成本核算最后那张卡片只有 84px 高），
    只按高度筛会把卡片当成容器、一路钻到卡片里面去。
    """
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
    """参考线 = 页头卡片（页面上最靠上那张整宽卡片）。所有左右边界都向它看齐。"""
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
    """图例色块的底色是**数据色**（黄=待核准、橙=未匹配、白=不着色），
    不能被主题映射改写——深色主题下它同样是这几种颜色，否则图例就骗人了。
    这里打个标记，`_map_opts` 见到就跳过。"""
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
    """图例区 = 装着「…图例…」那行字的那一层容器（三个工具都靠这行字定位）。"""
    for w in _walk(host):
        if isinstance(w, tk.Label) and '图例' in _label_text(w):
            return w.master
    return None


def restyle_legend(host):
    """图例行归一：容器去掉自带边框/底色，色块统一尺寸 + 统一的 1px 描边，
    文字标签统一底色 / 字号 / 前景（v1.7）。

    Tk 的 `relief='solid'` 边框颜色取自控件自己的底色——白底色块的框就是白的，
    压在白色卡面上等于没框，于是就成了「有的带框有的不带」。改用 highlight
    描边（固定中性灰、随主题走），四块色块就完全一样了。

    v1.7：BOM 二供那行的容器和文字标签自带 `#F8FAFC` 灰底 + 边框（用户说的
    「背景有阴影」），成本核算那行是纯白、字号还是 8——两行放一起字号不同、
    底色也不同。这里把文字标签也一起归一：底色 = 卡面色、字号 = F_SMALL
    （标题加粗）、前景 = 外壳的次级文字色，标题去掉 emoji 和结尾冒号。
    """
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
            if not txt:                      # 色块
                sw.config(relief='flat', bd=0, highlightthickness=1,
                          highlightbackground=C_LINE, highlightcolor=C_LINE,
                          width=2, height=1, padx=0, pady=4, font=F_TINY,
                          bg=getattr(sw, '_v16_data_bg', None) or sw.cget('bg'))
            elif '图例' in txt:              # 「标记图例」标题
                clean = txt.rstrip('：:')
                if clean != str(sw.cget('text')):
                    sw.config(text=clean)
                sw.config(bg=C_CARD, fg=C_TEXT2, font=('微软雅黑', 9, 'bold'))
            else:                            # 说明文字
                sw.config(bg=C_CARD, fg=C_MUTED, font=F_SMALL)
        except Exception:
            continue
        n += 1
    return n


_FILE_BTN_HINT = ('浏览', '打开', '添加')

# 按钮宽度预算的诊断流水（`unify_tool_buttons` 每次跑都往里记一行）。
# 只给探针脚本读，界面不碰；出问题时能在不截图的情况下看清哪一行放不下。
_v16_btn_diag = []


def _btn_icon_for(text):
    """按钮图标：和「研发订单清洗」页保持同一套——
    文件/目录类给个文件夹图标，其余（清空/删除/优先/下移…）不给图标。"""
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
    """把工具自带的直角按钮换成外壳的圆角按钮（和自建页长得一样）。

    和 `unify_primary_buttons` 一个路子，只换皮：
    **原按钮只藏不销毁**，新按钮点击时转调 `原按钮.invoke()`——工具自己的
    command、可用状态、跨控件引用全都不受影响。
    位置按原 pack 顺序插回去（`before=` 原来的下一个兄弟），左右关系不变。

    ★ 宽度：一律按外壳自己的规格（`sub_button` 的 padx=13）建，这样同一段文案
    （「清空」「更改文件夹...」）在三个页面上必然同宽——工具各自设的 padx/bd 不同，
    照抄它们的宽度反而会出现「同字不同宽」。
    代价是有可能超出那一行：成本核算那张「订单价格参考库矩阵」标题行四个按钮挤在一起，
    标准宽会宽出十几个像素，最后一个被 pack 压扁、字被切（实测 `▼ 下移` 掉到 54px）。
    所以这里只负责「按标准宽建」，建完把原宽记在按钮上（`_v16_ow`）；
    等真正布局完，由 `fit_tool_buttons()` 找出被压扁的那些行、那一行退回原宽。
    这时候是替换阶段，host 还没 pack，量出来的宽度全是 1，预测不准，必须事后复检。
    """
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
            # 记下原宽 / 文案 / 图标，供 fit_tool_buttons 事后收窄
            new._v16_ow = ow
            new._v16_text = text
            new._v16_icon = icon
            new._v16_padx = padx
            if mgr == 'pack':
                w.pack_forget()
                kw = {'side': info.get('side', 'top')}
                # ★ v1.9：fill/expand 必须跟着抄过来 —— 原按钮写的是 fill='x'
                # 就说明它是「撑满整列」的（同列两个按钮因此同宽同左边缘）。丢掉
                # fill 会让它们退化成按文字自适应宽度，一长一短 ⇢ 就是「按钮不齐」。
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
    """把一个外壳圆角按钮收回到「原按钮的宽度」——只调内边距，不动字号。"""
    tw = _text_w(btn._v16_text, F_SMALL) + (21 if btn._v16_icon else 0)
    btn._padx = max(6, min(btn._v16_padx, (btn._v16_ow - tw) // 2))
    try:
        tk.Canvas.config(btn, width=btn._measure()[0])
        btn.update_idletasks()
    except Exception:
        pass
    btn._paint()


def fit_tool_buttons(host):
    """标准宽建完、**真正布局之后**的复检：哪一行被压扁了，那一行退回原宽。

    为什么不能在建的时候就算好：那时 host 还没 pack，`winfo_width()` 一律是 1，
    量不到任何可用宽度。只能先按统一规格建、事后看谁被 pack 压到小于自身需求宽，
    再把**同一行**（同一 pack 父容器）的按钮一起收回原宽——不然一行里高低不齐更难看。
    宁可个别行差十几个像素，也不能让字被切掉。
    """
    squeezed = set()
    for w in _walk(host):
        if getattr(w, '_v16_ow', None) is None:
            continue
        try:
            p = w.master
            # 父行还没量到真实宽度（滚动区/画布还没 sync）时一律不判——
            # 这时候子控件会被暂时压成 1px，误判成「放不下」就会把整页按钮全收窄。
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
    """两个按钮的「最近公共祖先容器」够不够局部？

    红框那三只就靠这一条认出来：「浏览文件…」自己一个壳、「添加目录 / 清空」
    共用一个壳，两个壳的父才是同一个小容器 —— 实测 1173x172，正好是卡片 1
    右上角那一块。而分属两张卡片的按钮（比如卡片 2 的「▼ 下移」和卡片 1 的
    「清空」）公共祖先会一路退到整个内容区，1173x873 —— 高度差一个量级。
    不用管嵌套深度、也不用猜哪一层才是卡片，只看公共祖先是不是一小块。
    """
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
    """把按钮聚成「一列一列」：右边缘齐平 + 上下紧挨着 + 属于同一小块。

    三条缺一不可，少一条就会误伤（v2.0 第一版只用了「同一张卡片」，
    结果把卡片 2 的「▼ 下移」也算进了卡片 1 那一列，被硬生生从 85px 拉到 119px）：
      · 右边缘齐平 —— 同一列的基本特征；
      · 上下紧挨着（间距不到按钮高的 1.5 倍）—— 排除「一张卡片里隔了好几行」；
      · 公共祖先是一小块 —— 排除「分属两张卡片、只是碰巧右边缘对齐」。

    横着排的一行按钮不参与（y 相同、宽度本来就该随字数变）。
    返回 [[(控件, x, y, w, h, fill), ...], ...]，每簇按 y 排好。
    """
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
    items.sort(key=lambda t: (t[2], t[1]))

    def same_col(a, b):
        if abs((a[1] + a[3]) - (b[1] + b[3])) > 18:
            return False
        if abs(a[2] - b[2]) > int(max(a[4], b[4], 20) * 1.5):
            return False
        return _kin_block(a[0], b[0], host)

    used = [False] * len(items)
    out = []
    for i in range(len(items)):
        if used[i]:
            continue
        run = [items[i]]
        used[i] = True
        grew = True
        while grew:                      # 顺着相邻关系把整列串起来
            grew = False
            for j in range(len(items)):
                if used[j]:
                    continue
                if any(same_col(x, items[j]) for x in run):
                    run.append(items[j])
                    used[j] = True
                    grew = True
        if len(run) > 1:
            run.sort(key=lambda t: t[2])
            out.append(run)
    return out


def _btn_set_width(btn, target):
    """把一个自绘按钮调到 target 宽（只改内边距，字号和文案都不动）。"""
    try:
        tw = int(btn._measure()[0]) - 2 * int(getattr(btn, '_padx', 13))
        if tw <= 0:
            return False
        padx = int(round((target - tw) / 2.0))
        if padx < 5 or padx > 40:                        # 差太多说明判断错了，别硬掰
            return False
        btn._padx = padx
        tk.Canvas.config(btn, width=int(btn._measure()[0]))
        btn.update_idletasks()
        btn._paint()
        return True
    except Exception:
        return False


def align_btn_columns(host):
    """★ v2.0：把同一列里的按钮统一到同一个宽度（截图红框那三只）。

    真因不是位置没算对，是**它们分属两个父容器**：
      · 「添加目录 / 清空」在同一个壳里、`fill='x'` 撑满，宽度由容器定死 119；
      · 「浏览文件…」另起一个壳、按文字自适应，撑成 131。
    于是右边缘齐平（都是右对齐），左边缘却凸出 12px —— 远看就是这一列没对齐。

    修法：一列里只要有「撑满型」按钮，就拿它的宽度当基准（容器给的动不了），
    自适应型的收到同一宽度；整列都是自适应型的，取最宽的那只当基准。
    只在父容器**之后**做——容器 padx 定稿了，撑满型的宽度才是最终值。
    """
    n = 0
    for run in _col_groups(host):
        if len(set(it[2] for it in run)) < 2:            # y 全一样 = 横排，放过
            continue
        widths = [it[3] for it in run]
        if len(set(widths)) == 1:
            continue                                     # 本来就齐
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
    """让内嵌工具**自己的**纵向滚动条退休，滚动交给外壳那一条。

    工具的画布高度是按「它自己那个窗口」算的，塞进外壳后总比窗口高一点点，
    于是它自己那条滚动条一直挂着、把内容区挤窄 12px——卡片就比正上方的页头
    卡片窄一截，「左右宽度和上面的不一致」正是这么来的。
    这里按内容把画布撑高：工具一算「装得下」，自己就把滚动条收了；
    多出来的高度由外壳的滚动条接管（工具源码不动）。
    """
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
        # 骗过工具自己的 _sync_scroll：它只在「状态变了」时才重排，
        # 先说「已经显示」，它就不会抢着把滚动条 pack 回来。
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
    """卡片 / 整行 / 操作栏的左右边界，全部向页头卡片看齐。

    做法是「量出实际像素再补内边距」，而不是写死坐标：窗口一改宽窄，
    各层按原规则重排，下一次量到的差值自动补上。
    """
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
        # 内容容器先铺满整页（成本核算那边它自己缩进了 16）
        # ★ 不在这里单独 idle：nudge 只改 padx（±几 px），卡片的宽度筛选
        # 门槛（BOX_MIN_W=1000，实际 ~1150）完全不受影响，攒到下面一起重排。
        # update_idletasks 是全树重排（几百个控件 15~30ms），能省一次是一次。
        if _nudge(cont, L, R):
            done['box'] += 1
        try:
            cards = [c for c in cont.winfo_children()
                     if isinstance(c, (tk.Frame, tk.Canvas))
                     and c.winfo_manager() == 'pack'
                     and c.winfo_width() >= BOX_MIN_W]
        except Exception:
            cards = []
        try:                                     # 给自检报告用：内容容器实际的左右边界
            done['cont_lr'] = (cont.winfo_rootx(),
                               cont.winfo_rootx() + cont.winfo_width())
        except Exception:
            pass
    done['kids'] = len(cards)
    for c in cards:
        if _nudge(c, L, R):
            done['cards'] += 1
    if cards:
        # ★ 只重排这一次：卡片的 padx 改完了，行对齐要按挪完之后的位置量；
        # 函数末尾不再量——调用方紧接着就会 idle。
        try:
            host.update_idletasks()
        except Exception:
            pass
        try:                                     # 卡片整体的左右边界（和页头卡片比对齐）
            xs = [(c.winfo_rootx(), c.winfo_rootx() + c.winfo_width())
                  for c in cards if c.winfo_width() > 1]
            if xs:
                done['card_lr'] = (min(x for x, _ in xs), max(x2 for _, x2 in xs))
        except Exception:
            pass
    # 卡片内部那些「占满整行」的小栏（标题行 / 工具栏 / 列表容器）再对齐到内容区
    # ★ v1.8：限深遍历——这些行都在卡片浅层，深层全是表格/文本内容，不必逐个量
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
    """量一页里所有**卡片**的左右边界，和页头卡片比。

    「左右宽度和上面的不一致」就是这些边界没对齐——页头卡片是一把尺，
    下面的卡片、底部操作栏都该和它同起止。这里把偏差量成数字写进自检报告：
    不用截图，也能一眼看出有没有哪一张歪了。
    返回 (页头左, 页头右, 下方最左, 下方最右, 左差, 右差)，量不到就返回 None。

    只认外壳自己的 `Card`（内嵌工具的卡片也已经被 `round_tool_cards` 换成了 Card）。
    刻意不看普通 Frame：滚动区那层「视口」天生比卡片宽 12px（它得把滚动条泊位
    也包进去），按 Frame 量会报出一堆假偏差。
    """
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
    hy, hl, hw = rows[0]                      # 页头卡片 = 最靠上那张卡片
    hr = hl + hw
    # 同一横排的几张卡（首页那三张工具卡）合起来算一条边界——它们各自只有 1/3 宽，
    # 单看每张都会「比页头窄」，合起来才是这一排实际占的宽度。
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
    """底部操作栏归一：卡片高度 / 内容内边距 / 进度条宽高 / 百分比标签 / 按钮间距。

    三个工具这一条原来各写各的：高度 98 与 86，内容内边距 18 / 20 / 17，
    于是进度条 969 / 961 / 987 三种宽度；成本核算那边还被图例和状态行挤到
    只剩 7px 高（另一页 18px）。这里统一成 DOCK_H + DOCK_GAP + BAR_THICK。
    """
    prog = None
    # ★ v1.8：dock 是 host 的直接子层，进度条就在它底下三四层——限深找，
    # 不用把整棵树（几百个控件）走一遍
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
        inner = prog.master          # 状态区（图例 / 状态行 / 进度条）
        di = inner.master            # 操作栏内容层
        dock = di.master             # 操作栏卡片
    except Exception:
        return {}
    out = {}
    L2 = R2 = None
    if ref is not None:
        L2, R2 = ref[0] + CARD_INSET, ref[1] - CARD_INSET
    # ★ 布局参数一次改完、统一重排。update_idletasks 是全树重排（几百个控件
    # 15~30ms/次），v1.7 在这里前后量了 4 次——首开一半时间耗在这上面。
    # 这些 configure 改的都是自己的 padx/pady/fill，不影响 di 的水平位置，
    # 所以对齐（_nudge）可以放到重排之后照常量。
    # 1) 内容层铺满操作栏；左侧状态区右侧留 DOCK_GAP；主按钮贴边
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
    # 2) 图例行 / 状态行 / 进度条：间距统一，进度条钉到底、铺满左侧状态区
    # （★ v1.8：图例就在 dock 里，不用再全树找一遍）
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
        host.update_idletasks()          # ① 统一重排一次
    except Exception:
        pass
    if L2 is not None:
        _nudge(di, L2, R2)
    # 3) 高度：按**量出来的**内容定，三页共用一个值。
    #    不能写死：这套界面开着高 DPI，「微软雅黑 9」一行就有 30px，
    #    写死 92 会把状态行压到 9px（文字被裁）、进度条压到 2px。
    try:
        need = _dock_need(inner) + 2 * DOCK_PADY + DOCK_SLACK
        _DOCK_BOX['h'] = max(int(_DOCK_BOX['h']), DOCK_H, int(need))
        _dock_apply(_DOCK_BOX['h'])
        out['h'] = _DOCK_BOX['h']
        out['need'] = int(need)
    except Exception:
        pass
    try:
        host.update_idletasks()          # ② dock 高度定稿后再量最终值
        out['w'] = prog.winfo_width()
        out['ph'] = prog.winfo_height()
        out['di'] = (di.winfo_rootx(), di.winfo_rootx() + di.winfo_width())
        out['inner'] = inner.winfo_height()
    except Exception:
        pass
    return out


def pin_tool_scroll(app, holder, host):
    """★ v1.7：底部操作栏固定在视口最下面（不随内容滚走）。

    用户诉求（截图红线）：操作栏装着进度条和「开始」按钮，滚上来滚下去
    既看不到进度也没法随时点，要求「固定显示」。

    做法（只对自带滚动画布的工具生效，BOM 二供识别有）：不再把工具的
    `main_canvas` 撑到**内容全高**（v1.6 `absorb_tool_scroll` 的做法），
    而是把它撑到**视口减去操作栏**的可用高度——内容在工具自己的画布里滚，
    工具根部的 dock 就一直钉在 host 底部 = 视口底部。滚动条照常退休
    （内容宽不变，对齐不受影响），滚轮走工具自己的 bind_all。
    工具源码零改动；成本核算没有滚动画布，维持原状（内容一屏装得下）。
    """
    cv = getattr(app, 'main_canvas', None)
    inner = getattr(app, 'main_frame', None)
    if cv is None or inner is None or holder is None or host is None:
        return 0
    dock = None
    for d in list(_DOCK_BOX['docks']):
        try:
            p = d.master
            while p is not None and p is not host:
                p = p.master
            if p is host:
                dock = d
                break
        except Exception:
            continue

    def _dock_h():
        try:
            if dock is not None:
                h = int(dock.winfo_height())
                if h > 1:
                    return h
                return max(int(dock.winfo_reqheight()), 1)
        except Exception:
            pass
        return int(_DOCK_BOX['h'] or 0)

    def resync(_e=None):
        try:
            ch = int(holder.canvas.winfo_height())
            avail = ch - _dock_h() - 2
            if avail > 80 and avail != int(cv.cget('height')):
                cv.configure(height=avail)
            # ★ 改了画布高度选项，host 的需求高度跟着变——但没有实际尺寸变化
            # 就不会触发 <Configure>，外壳 sync 会停在旧的窗口高度上（实测
            # 停在 1003，dock 被推到视口外 190px）。而且 reqheight 是惰性重算的，
            # 不跑一轮 idle 任务就拿不到新值——所以先 update_idletasks 再强制 sync。
            # 这里不做「变没变」的短路判断：每次 Configure 都收敛一遍，
            # 幂等且开销只有几次几何重算，换页/缩放的瞬间一定落到正确高度。
            host.update_idletasks()
            holder._last = None
            holder.sync()
        except Exception:
            pass

    try:
        sb = getattr(app, '_vsb', None)
        if sb is not None:
            sb.pack_forget()
        # 骗过工具自己的 _sync_scroll：它就不会把滚动条 pack 回来（内容宽度保持不变）
        app._vsb_visible = True
        # ★ 内容改为「工具画布内滚」，工具内容永远按需求高度排、不再被压缩，
        # 「发现文字重叠就把外壳画布加高」的 autofit 兜底失去了意义——而且它会
        # 抬高 min_height（实测抬到 833），让 sync 把 host 排到视口之外，
        # dock 就被推下去了。这里把它退役：清掉 min_height + 取消挂起的任务 + 置空。
        holder.min_height = 0
        try:
            if getattr(holder, '_fit_job', None) is not None:
                holder.after_cancel(holder._fit_job)
                holder._fit_job = None
        except Exception:
            pass
        holder.autofit = lambda host=None, step=40, tries=10: 0
        holder.canvas.bind('<Configure>', resync, add='+')
        host.bind('<Configure>', resync, add='+')
        resync()
        return 1
    except Exception:
        return 0


def clear_po_db(app, quiet=False):
    """清空内嵌工具的「采购订单数据库」。

    只动它自己的属性 + 调用它自己的刷新入口（`refresh_db_tree`），
    不复制、不重写它任何一行业务逻辑。清完把三列映射下拉和样本预览也归零，
    免得界面上还留着上一条记录的列映射。
    """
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
    """给「采购订单数据库」的工具条补一个「清空」按钮。

    「待识别 BOM」那张卡片本来就有清空入口，订单库这张只给了
    删除 / 优先 / 下移 —— 想一次清空整张库只能一行一行删。
    """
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
                bar = w.master               # 正是这个工具条的父 Frame
                break
        except Exception:
            continue
    if bar is None:
        return 0
    b = sub_button(bar, '清空', lambda: clear_po_db(app), padx=10)
    try:
        kids = bar.winfo_children()
        first = [k for k in kids if k is not b]
        # 排到「+ 添加订单表」左边（工具条里都是 side='left'，后 pack 的会排到最右）
        b.pack(side='left', padx=(2, 2), before=first[0] if first else None)
    except Exception:
        try:
            b.pack(side='left', padx=(2, 2))
        except Exception:
            return 0
    app._clear_pos_added = True
    return 1


def reset_tool_lists(app, key):
    """★ v1.5：每次打开工具时，把它自带的历史文件列表清空。

    工具会把自己配置里的「上次用的 BOM / 采购订单库」在启动时原样恢复出来，
    于是刚打开就躺着几行几天前的数据。做二供识别是「当周单当周比」——
    列表上已经有内容时，人很容易默认它就是对的，拿着旧订单表比对完还不知道。

    只清**运行时的列表**，不动工具的配置文件：这样它自己单独运行时该有的记忆
    照旧保留，只有在外壳里打开才是干净起点。
    （想关掉：设置里 fresh_tool_lists = false。）
    """
    if key != 'bom':
        return 0
    n = 0
    try:
        if getattr(app, 'bom_files', None):
            app.clear_boms()                 # 工具自己的入口：列表 + 控件 + 提示文字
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
    """★ v1.5：在**配色归一之前**，先把「实心色块 + 纯数字」的 Label 打上标记。

    为什么非抢在 unify_widget_tree 前面不可：归一阶段 `_map_color` 会按亮度重写底色，
    而工具里的灰蓝强调色 `#64748B`（亮 0.45、RGB 极差 39）在深色主题下会被判成
    「中低亮度文字色」→ 翻成 C_TEXT2。等轮到 unify_badges 那一趟，它从外观上已经
    和普通灰字一模一样，再也认不出自己本来是个实心徽标。
    （浅色主题下它倒是保留原色，但极差 39 又卡在 `_sat(bg) <= 40` 门槛之内被当灰阶。）
    所以两个主题都会漏掉它 —— 先把身份记在控件属性上，后面就不靠颜色猜了。
    """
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
            if bg == par:                            # 底色与父容器相同 → 只是普通数字文本
                continue
            if _sat(bg) <= 12 and _lum(bg) > 0.90:   # 近白 / 极浅的面 → 不是实心色块
                continue
            w._badge_block = True
            n += 1
        except Exception:
            continue
    return n


def badge_headings(widget, accent=C_PRIMARY):
    """把「1. 标题」这种纯文本编号换成彩色序号徽标，让三个工具的分节标题长得一样。"""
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
    """把工具自带的「实心色块 + 一位数字」序号块，就地换成统一的圆角徽标位图。

    以前只统一**颜色**，但工具各自的 width/pady 不同（BOM 是 width=3 + pady=2，
    成本核算那边是我们自己生成的 width=2 + pady=1），渲出来的像素尺寸对不上，
    用户直接就看出来了。现在统一成同一张 20×20 圆角位图：尺寸、圆角、字号全一致。
    """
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
            # 判据分两层：
            #   ① 预扫描标记最可靠 —— mark_badge_labels 在配色归一**之前**跑，
            #      那时底色还是工具的原始色，不会像深色主题下的 #64748B 那样被翻成文字色。
            #   ② 兜底仍看底色饱和度，但**加一道亮度闸**：_sat() 给的是 RGB 极差
            #      （0~255），工具里 ACC_SLATE='#64748B' 的极差 = 139-100 = 39，
            #      比门槛 40 只小 1 —— v1.5 之前就这么被当成「灰阶」跳过了，
            #      「4 运行日志」于是保留方角 + 原灰蓝，和 1/2/3 的圆角蓝徽标并排一眼可见。
            #      真正的灰阶是「淡而亮」的（#F1F5F9 亮 0.96 / #CBD5E1 亮 0.83），
            #      深色的灰蓝是实心色块，照收。
            # 注：**不要按前景判**——「白色前景」在深色主题下已被 _map_color 翻成近黑色，
            # 按「前景亮不亮」去判会一个都匹配不上（踩过：深色徽标全是方角方块）。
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
    """隐藏工具自带的品牌标题栏——它和外壳页头说的是同一件事，是「拼凑感」的主要来源。"""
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
    """抹掉工具自带的「左侧竖色条」。

    三个工具里只有 BOM 那个在每个分节卡片左侧画了一条 4px 的竖色条，
    放进同一个工作台就显得跟另外两个不是一套（也正是用户问「为什么只有这个有」的东西）。
    判定很保守：无子控件 + pack 在左侧 + 满高 + 宽 2~5px + 颜色是强调色（不是浅灰分隔线）。
    """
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
            # 高度要用**父卡片**的量：这条竖条自己 fill='y'、没有子控件，
            # 它的 winfo_height / reqheight 在没 map 时都是 1，拿它自己判必然漏掉
            #（改造正是趁 holder 还没 pack 时做的）。
            pm = w.master
            if max(w.winfo_height(), pm.winfo_height(), pm.winfo_reqheight()) < 40:
                continue                               # 矮的是角标/图例，不是竖条
            bg = str(w.cget('bg'))
            if _is_light(bg):                         # 浅灰是分隔线，留着
                continue
            w.pack_forget()
            n += 1
        except Exception:
            continue
    return n


def _is_surface(hexv):
    """像不像「卡片面」的颜色：很亮或很暗的**中性**色（不含强调色和浅灰边线）。"""
    try:
        r, g, b = _hex2rgb(hexv)
    except Exception:
        return False
    lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
    sat = max(r, g, b) - min(r, g, b)
    return sat <= 24 and (lum >= 0.88 or lum <= 0.26)


def _has_same_bg_descendant(w, bg, depth=3):
    """子树里有没有「和卡片同色」的子孙——用来确认这真是一块承内容的卡片面，
    而不是输入框外壳、分隔条这类同是 Frame 的东西。"""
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
    """把内嵌工具里的卡片 Frame 也变成圆角——外壳自己的卡片圆角了，
    工具里那些还是直角，两个拼在一个窗口里就露馅。

    工具里的卡片写法都一样：
        tk.Frame(parent, bg=卡片色, highlightbackground=边框色, highlightthickness=1)
    做法跟 Card 类一致：Frame 自己刷成**底板色**（这样四个角露出来的是页面底色，
    不会顶出白角），底下垫一张 Canvas 画圆角矩形，子控件照常盖在上面。

    判据保守，宁可少改也不要误伤：
      有边框 + 边框色≠底色 + 有子控件 + 子孙里有同色面 + 宽高够大。
    这样 1px 分隔条、输入框外壳、色块装饰都不会被当成卡片。
    """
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
            # 注意：不能再判 _is_surface(border)——浅灰边框也是「亮 + 中性」，
            # 那样会把所有候选全否掉（踩过，圆角卡片数一直是 0）。
            # 靠「边框色≠底色」就足以排掉输入框外壳那类同色 Frame。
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
    """给任意 Frame 垫一张圆角底图（Card 类的运行时版本，用来改造外来控件）。

    ⚠️ Canvas 的底色用 **fill** 而不是 backdrop：万一圆角底图还没画出来
    （控件还没被 map、拿不到真实尺寸），露出来的是一张**同色的直角卡片**，
    而不是一块和页面底色一样的「洞」——用户就不会看到「先破个洞再补上」。
    """
    radius = 14 if height >= 150 else (12 if height >= 90 else (10 if height >= 56 else 8))
    backdrop = _parent_bg(w.master)
    w.config(bg=backdrop, highlightthickness=0, highlightbackground=backdrop, bd=0)
    cv = tk.Canvas(w, bg=fill, highlightthickness=0, bd=0)
    cv.place(x=0, y=0, relwidth=1, relheight=1)
    tk.Misc.lower(cv)                  # Canvas.lower 被 Tk 重载成 tag_lower 了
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
        # 还没被 map，拿不到真实尺寸：先按**需求尺寸**画一版，
        # 这样它第一次露脸就已经是圆角的，不会先闪一下直角。
        rw, rh = w.winfo_reqwidth(), w.winfo_reqheight()
        if rw >= 3 and rh >= 3:
            paint(rw, rh, ('req', rw, rh))

    cv.bind('<Configure>', redraw)
    w._round_cv = cv
    w._round_redraw = redraw        # 显示之后按真实尺寸补画一次（refresh_rounds 用）
    w._round_done = True
    redraw()


def refresh_rounds(host):
    """控件真正显示出来之后，按**真实**尺寸把圆角底图补画一次。

    改造阶段 holder 还没 pack，只能按需求尺寸预估；真实宽度要到 pack 之后才定下来。
    渲染已经很快（几毫秒），所以这里同步补画一遍，等回到主循环时已经是最终形态，
    不会出现「先直角、再一格一格变圆角」的跳动。
    """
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
    """把 Tk 的默认字体族统一到微软雅黑，覆盖那些「没显式指定字体」的老控件。"""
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
    """**兜底**用的自绘图标：圆角蓝底 + 白色工具箱剪影（多尺寸 .ico）。

    正常情况下用不到——`resolve_app_ico()` 会优先用原来那张计算器图标
    （工具源码里的 calculator_hd.png / .ico）。只有连原图标都找不到、
    或者要在没装字体的机器上跑时，才退回这张自绘的。
    """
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
    for y in range(S):                                   # 竖直渐变（Pillow 没有渐变笔刷）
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
# 本来就该用成本核算工具那张「计算器 + 笔」的图标。v1.2 一度换成自绘图标（用户问
# 「我原来的图标呢」）；v1.3 改回原图，但**母版选错了**——优先拿了 calculator_hd.png，
# 而那张图四周留白约 7px、内部线条很柔（纵向梯度均值 0.83，锐利图标应 >8），
# 缩到标题栏的 16px / 任务栏的 32px 必然糊。
# 厂商的 calculator_hd.ico 是**满幅、逐尺寸单独优化**的（不透明像素比 PNG 版多 23%），
# 所以现在 **ICO 优先、PNG 只当替补**，自绘那张只在前两者都找不到时兜底。
ICON_SOURCE_NAMES = ('calculator_hd.ico', 'calculator_9292643.ico',
                     'calculator_hd.png', 'calculator_9292643.png')
# 覆盖 Windows 各档缩放会来取的尺寸：100%→16/32，125%→20/40，150%→24/48，
# 175%→28/56，200%→32/64，250%→40/80，300%→48/96。缺档就会被系统硬缩，照样糊。
ICON_SIZES = ((16, 16), (20, 20), (24, 24), (28, 28), (32, 32), (36, 36), (40, 40),
              (48, 48), (56, 56), (64, 64), (80, 80), (96, 96), (128, 128), (256, 256))


def _icon_search_dirs():
    # 必须和 _search_dirs 对齐：打包成单文件后，datas 里的「工具源码」被解到
    # sys._MEIPASS（即 RESOURCE_DIR），而不是 exe 所在目录（BASE_DIR）。
    # 少这一层的话，换台电脑跑 exe 就找不到 calculator_hd.png，图标悄悄退回自绘。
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
    """找「原来那个图标」（计算器 PNG / ICO）。"""
    for d in _icon_search_dirs():
        for n in ICON_SOURCE_NAMES:
            p = os.path.join(d, n)
            if os.path.exists(p):
                return p
    return None


def make_icon_ico(src, ico_path):
    """生成一张**多尺寸、逐档都是原生画质**的 ICO。

    两个要点：
    1. 档位要齐（`ICON_SIZES`）——缺档时 Windows 会拿最接近的那档硬缩，照样糊。
    2. **每一档都要单独、高质量地落盘**。只存 256 那一档、扔给 Windows 自己缩，
       16px 的标题栏图标必然是一团（v1.1 就是这么糊掉的）。
    Pillow 的 ICO 写入支持 `append_images`：只要给的目标尺寸和某张图完全一致，
    它就**原样使用**、不再重采样。于是：
      · 源是 ICO → 直接用厂商的原生档位（他们是按尺寸单独优化过的）；
      · 源是 PNG → 从原图逐档 LANCZOS（不要先缩到 256 再缩，二次采样更糊）；
      · 缺的档位才从最大档补。
    """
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
    for sz in ICON_SIZES:                       # 厂商 ICO 一般缺 20/40 这类档，补上
        if sz not in frames:
            frames[sz] = frames[biggest].resize(sz, Image.LANCZOS)
    base = frames[biggest]
    extras = [frames[s] for s in sorted(frames, key=lambda s: s[0]) if s != biggest]
    base.save(ico_path, format='ICO', sizes=sorted(frames), append_images=extras)
    return ico_path


def resolve_app_ico(work_dir=None):
    """返回一个可用的 ICO 路径：优先原图标（并补齐尺寸档），最后自绘兜底。

    即使源就是 ICO 也要过 `make_icon_ico`：厂商那张只有 7 档、缺 20/40/56/80/96，
    Windows 在 125% / 250% 缩放下取不到原生档就会硬缩一次。合并出来的那张档位齐全，
    且每一档都还是原生画质。
    """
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
            return src                     # 合并失败也要保住厂商那张，不能退到自绘
    for cand in (os.path.join(BASE_DIR, '%s.ico' % APP_NAME), dst):
        if os.path.exists(cand):
            return cand
    try:
        return make_app_icon(dst, os.path.join(work_dir, '%s.png' % APP_NAME))
    except Exception:
        return None


# ================================================================== 主界面
class ToolBoxApp:
    def __init__(self, root):
        self.root = root
        self.cfg = load_config()
        set_theme(self.cfg.get('theme', 'light'))
        self.pages = {}
        self.nav_buttons = {}
        self.cur = None
        self.embed_state = {}          # key -> {'ns':..., 'app':..., 'host':..., 'path':...}
        self.ui_q = queue.Queue()
        self._preload_pending = None   # ★ v1.8：后台预载队列（还没建的内嵌工具 key）

        root.title(APP_TITLE)
        root.configure(bg=C_BG)
        root.minsize(1180, 740)
        self._apply_icon()
        self._center(1440, 920)
        root.protocol('WM_DELETE_WINDOW', self.on_close)
        self._build_all('home')
        self.root.after(80, self._pump_ui)
        self._warm_up(delay=0)         # ★ v2.0：先开导入——预载要等它（见 _warm_up）
        self._arm_preload()            # ★ v1.8：界面起来之后，后台把内嵌工具提前建好

    # ---------------- 构建 / 重建
    def _reset_refs(self):
        for attr in ('home_cards', 'home_sync', 'settings_sync', 'set_rows', 'lb_side_state',
                     'po_lb', 'po_log_widget', 'po_btn', 'po_prog', 'po_status'):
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
        # 窗口映射之后 DWM 属性才生效，所以延一拍再刷标题栏
        try:
            self.root.after(60, self.apply_titlebar)
            self.root.after(320, self.apply_titlebar)
        except Exception:
            pass
        # 图标也要等窗口映射之后再设一次：建窗口那一刻 GetDpiForWindow 还取不到值，
        # 只能按 96 DPI 猜（高缩放屏上就会设成 16/32 而系统要 24/48，白糊）。
        try:
            self.root.after(120, self._apply_icon)
            self.root.after(600, self._apply_icon)
        except Exception:
            pass

    def apply_theme(self, name, persist=True):
        """切换浅色 / 深色：换掉色表后整个界面重建，内嵌工具的外观也跟着重算一次。"""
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
        # ★ v1.8：重建后内嵌工具全没了，重新排一轮后台预载（用户切页会自动让路）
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
        self.root.geometry('%dx%d+%d+%d' % (w, h, max((sw - w) // 2, 0), max((sh - h) // 2 - 10, 0)))

    def _apply_icon(self):
        """窗口 / 任务栏图标：用**原来那个计算器图标**，而且要按 Windows 要求的精确尺寸设。

        ★ 糊的真因（v1.4 定位，两个都是）：
        ① **母版选错了**：以前优先拿 `calculator_hd.png`。那张图四周留白约 7px、
           内部线条极柔（纵向梯度均值 0.83，锐利图标应 >8），缩到 16/32 本来就是一团。
           厂商的 `calculator_hd.ico` 是满幅、逐尺寸单独优化的，直接用它的原生帧。
        ② **`iconbitmap(default=ico)` 把 32×32 塞进了「小图标」槽位**：
           实测设完之后 `GetClassLongPtr(GCLP_HICONSM)` 拿到的是 32×32，
           而标题栏只要 16×16 → Windows 再缩一次 → 糊。改成自己按
           `SM_CXSMICON` / `SM_CXICON` 精确尺寸 LoadImage + WM_SETICON，
           测出来就是 16×16 / 32×32，不再有多余的一次缩放。
        """
        ico = resolve_app_ico()
        if not ico or not os.path.exists(ico):
            return
        # ① Tk 层：用 ICO 的**原生帧**做 iconphoto（不再把大图缩成小图）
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
        # ② Windows 层：按**这个窗口自己的 DPI** 算出的小/大图标尺寸来精确设置
        try:
            import ctypes
            u = ctypes.windll.user32
            hwnd = _top_hwnd(self.root.winfo_id())
            small, big = _icon_px(hwnd)
            made = []
            for which, px in ((0, small), (2, small), (1, big)):   # SMALL / SMALL2 / BIG
                h = u.LoadImageW(None, ctypes.c_wchar_p(ico), 1,    # IMAGE_ICON
                                 px, px, 0x0010)                    # LR_LOADFROMFILE
                if h:
                    made.append((which, h))
            if made:
                self._hicons = made
                for which, h in made:
                    u.SendMessageW(ctypes.c_void_p(hwnd), 0x0080, which, h)   # WM_SETICON
        except Exception:
            pass

    def apply_titlebar(self):
        """深色主题时把系统标题栏也切成深色（Win10 1809+ / Win11 的 DWM 属性）。

        否则深色界面顶着一个纯白标题栏，整窗看起来像没做完。
        """
        try:
            import ctypes
            hwnd = _top_hwnd(self.root.winfo_id())
            val = ctypes.c_int(1 if is_dark() else 0)
            for attr in (20, 19):            # 20=新版本号，19=旧版本号
                ctypes.windll.dwmapi.DwmSetWindowAttribute(
                    ctypes.c_void_p(hwnd), ctypes.c_uint(attr),
                    ctypes.byref(val), ctypes.sizeof(val))
            # 让非客户区立即重画（NOMOVE|NOSIZE|NOZORDER|NOACTIVATE|FRAMECHANGED）
            ctypes.windll.user32.SetWindowPos(
                ctypes.c_void_p(hwnd), None, 0, 0, 0, 0, 0x0037)
        except Exception:
            pass

    def titlebar_state(self):
        """回读「深色标题栏」属性（1=已生效）。

        自检截图**抓不到** DWM 合成的标题栏（PrintWindow 拿到的还是浅色那条），
        所以这项只能靠回读确认，不能靠看图——别因为截图是白的就以为没生效。
        """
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
        """回读窗口上**实际生效**的标题栏小图标 / 任务栏大图标尺寸。

        这是「图标清不清晰」唯一能自动验证的指标：小图标必须是 SM_CXSMICON
        （100% DPI 下 16）、大图标必须是 SM_CXICON（32）。只要对不上，
        系统就还会再缩一次 —— 那就是糊。截图看不出清晰度，只能靠这个数字。
        """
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
            if gclp is not None:                     # 64 位下必须改 restype，否则句柄被截断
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
        """主线程任务泵：工作线程只往里塞函数，界面更新统一回到主线程。"""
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
        """侧栏品牌位：优先用公司 LOGO（自带透明通道，先铺底色避免毛边）。"""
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
                    # 必须「先提亮、后合成」：合成后的图整块都是深底，
                    # 拿它做亮度判断会把背景也一起刷亮，变成一块白板。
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
        """深色主题专用：公司 LOGO 的深藏青字标会埋进深底。

        只处理**有像素的标记笔迹**（alpha>0），按笔迹深浅把低饱和的深色墨迹
        （字标，实测 RGB≈23,28,97）提亮成正文色；绿色→青色的图形标记是高饱和，
        原样保留，品牌色不跑偏。
        """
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
                f = ((170 - lum) / 170.0) * (a / 255.0)   # 半透明描边跟着减淡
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

    def switch(self, key):
        if self.cur == key:
            return
        # ★ v1.8：用户主动切页 → 后台预载让路（点击优先），剩下的稍后接着预载
        pend = self._preload_pending
        if pend:
            rest = [k for k in pend if k != key]
            self._preload_pending = None
            if rest:
                self.root.after(4000, self._arm_preload_from, rest)
        for k, p in self.pages.items():
            if k != key:
                p.pack_forget()
        page = self.pages[key]
        page.pack(fill='both', expand=True)
        self._highlight_nav(key)
        self.cur = key
        if key == 'home':
            self.refresh_source_status()
        elif key == 'settings':
            self.refresh_settings_status()
        if key in TOOLS_BY_KEY and TOOLS_BY_KEY[key]['kind'] == 'embed':
            self.root.after(60, lambda: self._ensure_embed(key))

    # ---------------- 后台预载（★ v1.8 首开卡顿的根治）
    def _warm_up(self, delay=0):
        """★ v2.0：趁界面刚起来，在后台先把两笔固定开销付掉。

          · pandas / openpyxl 的第一次 import（工具源码顶层就 import 了）；
          · 工具源码的编译（BOM 那份 2700 行）。

        ★★ 顺序是这一版的关键：**导入没结束之前，一行工具源码都不能 exec**。
        v1.9 是预热等 400ms、预载等 280ms —— 预载反而先跑，一头撞进
        「另一个线程正持有 import 锁」的等待里。实测那一页构建 1876 ms 里
        有 1135 ms 花在 `load_tool_namespace` 上；而等导入结束后，
        同一句 exec 只要 **1 ms**。白等一秒多，就为了抢那 120ms。
        现在预热 0 延迟开跑并置 `_warm_evt`，预载那边先看事件、导入完了才动手。
        """
        self._warm_evt = threading.Event()

        def run():
            # 三个工具顶层用到的东西全列上：openpyxl 的子模块是单独 import 的，
            # PIL 是「BOM 成本核算」用的 —— 少列一个，那一页的 exec 就得多等一次导入。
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
                    self._warm_evt.set()      # 线程起不来就别让预载干等
                except Exception:
                    pass

        try:
            self.root.after(delay, go)
            # 兜底：导入万一卡住（网络盘之类），8 秒后放行，别把预载永远锁死
            self.root.after(8000, lambda: self._warm_evt.set())
        except Exception:
            go()

    def _arm_preload(self, delay=280):
        """把还没建的内嵌工具排进预载队列。

        首开卡顿的根源是「建工具 + 版面归一」一次要 2 秒出头，全都压在用户
        点击的那一瞬间。这里在界面起来之后立刻把它们建好——等用户点开时
        已经是现成的（实测二次打开 ~3ms）。设置里 `preload_embeds` 可关。

        ★ v2.0：延迟从 1100ms 收到 280ms。预载现在是**完全不可见**的
        （见 `_preload_build`），越早开始，用户在「后台还在准备」这段窗口里
        点到没建好的页面的概率就越低。窗口一出现就开始，别等。
        """
        if not self.cfg.get('preload_embeds', True):
            return
        self._preload_pending = [k for k, t in TOOLS_BY_KEY.items()
                                 if t.get('kind') == 'embed']
        if self._preload_pending:
            self.root.after(delay, self._preload_step)

    def _arm_preload_from(self, keys):
        """预载被打断后的续载入口（只载还没建好的）。"""
        if not self.cfg.get('preload_embeds', True):
            return
        self._preload_pending = [k for k in keys
                                 if (self.embed_state.get(k) or {}).get('app') is None]
        if self._preload_pending:
            self.root.after(200, self._preload_step)

    def _ui_yield(self, key):
        """★ v2.0：后台构建到天然分界点时，让出一次主循环。

        离线构建虽然一帧都看不见，但 Tk 的建控件 + 几何重排还是实打实占着
        主线程，一页要 2 秒出头。整段霸占主线程 = 用户这段时间点什么都没反应
        （「很久才能用」）。在分界点让出一次，界面就一直是活的：点击进队列、
        窗口能重绘、鼠标不用等。

        两条纪律：
          · 用户正停在这一页时**不让**——这一页必须一次成型（v1.6 的教训：
            让用户看见未归一的原始界面再被逐格刷新，比多等一会儿难看得多）；
          · 让出期间用户若切走，后台这一轮照旧跑完：半成品在窗口外，
            谁也看不见，下一次切进来就是现成的。
        """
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
        # ★ v2.0：等后台把 pandas / openpyxl 导完再动手。不然第一句 exec 就卡在
        # 「另一个线程正持有 import 锁」上白等一秒多（见 _warm_up 的注释）。
        # 这里是轮询 + 重排，**不阻塞主线程**：等导入的这段时间界面照样能点。
        evt = getattr(self, '_warm_evt', None)
        if evt is not None and not evt.is_set():
            self.root.after(60, self._preload_step)
            return
        key = pend.pop(0)
        st = self.embed_state.get(key) or {}
        if st.get('app') is not None or self.cur == key:
            # 已经建好 / 用户正停在这页 → 跳过，直接下一个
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
        """★ v2.0：在**主窗口可视区之外**把一个内嵌工具建好（用户一帧都看不见）。

        v1.6~v1.9 的老做法是把页面 pack 进内容区来量几何，理由是「归一全靠
        winfo 量位置，不 map 量不到真实尺寸」。但 update_idletasks 本身就会
        处理重绘——实测构建一页有 **13 次**「待构建页整块盖住内容区」的时刻，
        用户看到的就是「界面来回跳」；而且页面在窗口里，每次重绘都要真画
        1225x920 像素，白花 1.4 秒。

        v2.0 换个放法：`place` 到 (-6000, -6000) —— 父容器（内容区）是 mapped 的，
        子控件照样拿得到真实几何（实测按钮坐标、卡片宽度、dock 高度与在线构建
        逐项相同），但它的屏幕矩形完全落在主窗口客户区之外，Windows 不会把
        窗口外的内容画出来。于是：几何是真的，视觉是零。

        构建失败照样走 `_show_embed_error` —— 那时用户切进来会看到错误卡，
        和以前一样。（`_ui_yield` 让出主循环时用户若切到这一页，`building`
        标记会挡住重入，页面保持占位卡直到本轮建完，不会露出半成品。）
        """
        page = self.pages.get(key)
        st = self.embed_state.get(key) or {}
        if page is None or st.get('app') is not None or st.get('building'):
            return
        box = page.master
        try:
            bw, bh = int(box.winfo_width()), int(box.winfo_height())
        except Exception:
            return
        if bw < 80 or bh < 80:        # 窗口还没量出来，等下一拍
            return
        st['building'] = True
        try:
            page.place(x=-6000, y=-6000, width=bw, height=bh)
            self._ensure_embed(key, True)      # _force：绕过防重入守卫，我们就是发起人
        except Exception:
            pass
        finally:
            st['building'] = False
            try:
                page.place_forget()
            except Exception:
                pass

    # ---------------- 页头
    def _page_header(self, parent, title, subtitle=None, accent=C_PRIMARY, right=None,
                     icon=None, info=None):
        """统一页头：圆角卡片 + 图标 + 标题（+ 可选一行说明）+ 右侧动作。

        默认只有标题，细节都收进「说明」里——界面上不需要把解释全摊开。
        """
        head = Card(parent, radius=14)
        # ★ v1.6：右边多留一个滚动条泊位，页头卡片宽度 = 工具内容区宽度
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
            # 撑一点高度：文案精简成一行后卡片会偏扁，留白让三张卡看起来是「有分量」的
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

        # 只有真出问题时才在首页出现提示——正常时首页就是三张卡，干干净净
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
        st = self.embed_state.get(key)
        if not st or st.get('app') is not None:
            return
        if st.get('building') and not _force:
            # ★ v2.0：这一页正在（窗口外）构建中。用户在这期间抢着切进来时
            # 不要重入——重入会把工具建两遍，两套控件一起挂在页面上。
            # 页面保持占位卡，本轮建完自然就位。
            # （`_force` 是给 `_preload_build` 自己用的：它就是那个「正在构建」的
            # 发起人，别把自己也挡在门外。）
            return
        tool = st['tool']
        path = find_tool_path(tool, self.cfg)      # 只用来定位资源目录，源码优先级见 tool_source
        if not path and not has_embedded(key):
            self._show_embed_error(key, '找不到原始脚本 %s' % tool['file'],
                                   '把 %s 放到「工具源码」文件夹，或在「设置」里指定它所在的目录。' % tool['file'])
            return
        st['path'] = path
        self._ui_yield(key)      # ★ v2.0：下一句是 exec 整份工具源码，等它前先让一次
        try:
            ns = load_tool_namespace(tool, path)
            entry = ns.get(tool['entry'])
            if entry is None:
                raise RuntimeError('源码里没有找到入口类 %s' % tool['entry'])

            if not self.cfg.get('dnd_in_embed'):      # 关掉不安全（会改写窗口过程）的原生拖放
                for m in tool.get('disable_methods', []):
                    if hasattr(entry, m):
                        setattr(entry, m, _noop)

            # 工具先在工作区里造出来，再决定「装不装得下」——装不下就给它滚动条，绝不压缩
            holder = EmbedScroll(st['area'], bg=C_BG)
            holder.min_height = tool_min_height(tool, path)
            host = HostFrame(holder.inner, bg=C_BG)
            self._ui_yield(key)      # ★ v2.0：下一句是工具自己造几百个控件，先让一次
            app = entry(host)
            host.pack(fill='both', expand=True)
            host.update_idletasks()        # 先让工具算出自身的需求尺寸
            self._ui_yield(key)      # ★ v2.0：几百个控件刚建完，这一下最费

            # —— 视觉统一：摘掉重复的品牌标题栏 / 竖色条，再把配色、字体、按钮形态归一到外壳
            # ★ 这一段必须在 holder.pack() **之前**做完。以前是「先显示、后改造」，用户会先看到
            # 没改造过的原始界面（直角卡片、方角徽标、工具自己的配色），再被一格一格刷新成圆角
            # ——「每打开一个板块都要卡几下，圆角才出来」就是这么来的。
            # 现在改造全程 holder 都没 pack，等回到主循环第一次绘制时已经是最终形态。
            ui = {'bars': 0, 'widgets': 0, 'strips': 0, 'badges': 0, 'rounds': 0,
                  'buttons': 0, 'clear_po': 0, 'fresh': 0, 'btn_fit': 0,
                  'sub_btns': 0, 'legend': 0, 'scroll': 0, 'btn_cols': 0,
                  'boxes': {}, 'dock': {}}
            if self.cfg.get('hide_tool_bars', True):
                try:
                    ui['bars'] = len(strip_tool_bars(host, tool.get('bar_markers') or []))
                except Exception:
                    pass
            if self.cfg.get('unity_theme', True):
                try:
                    ui['strips'] = flatten_accent_strips(host)
                    # ★ 必须抢在 unify_widget_tree **之前**：配色归一会把工具里
                    # 灰蓝强调色 #64748B 的底色按亮度改写成「文字色」，一旦改写完，
                    # unify_badges 就再也认不出它本来是个实心徽标了（「4 运行日志」漏网的原因）
                    mark_badge_labels(host)
                    # ★ v1.6：图例色块标一下「这是数据色」，别被主题映射改写
                    mark_legend(host)
                    self._ui_yield(key)   # ★ v2.0：配色归一是另一大块，前后各让一次
                    ui['widgets'] = unify_widget_tree(host)
                    ui['rounds'] = round_tool_cards(host)   # 必须在配色归一之后
                    ui['badges'] = badge_headings(host, tool.get('accent', C_PRIMARY))
                    unify_badges(host, tool.get('accent', C_PRIMARY))
                    apply_ttk_theme()
                except Exception:
                    pass
            self._ui_yield(key)      # ★ v2.0：分界点，让界面喘口气（此时 holder 还没 pack）
            # ★ v1.5：统一底部主按钮 + 补齐工具缺的清空入口 + 打开即清空历史列表。
            # 放在视觉统一**之后**：新按钮是外壳自己的 RButton，不该再被归一改写。
            try:
                if self.cfg.get('unity_buttons', True):
                    ui['buttons'] = unify_primary_buttons(host)
                if key == 'bom':
                    ui['clear_po'] = inject_clear_pos(host, app)
                # ★ v1.6：工具自带的直角按钮也换成外壳的圆角按钮。
                # 必须排在 inject_clear_pos **之后**——那个函数是靠「文字里有
                #『添加订单表』的 tk.Button」定位工具条的，换过就找不到了。
                if self.cfg.get('unity_buttons', True):
                    ui['sub_btns'] = unify_tool_buttons(host)
                if self.cfg.get('fresh_tool_lists', True):
                    ui['fresh'] = reset_tool_lists(app, key)
                # ★ v1.6：图例行归一（容器去框、色块统一尺寸和描边）
                ui['legend'] = restyle_legend(host)
                # ★ v1.6：收掉工具自己的纵向滚动条，改由外壳统一滚（内容区因此宽 12px）
                ui['scroll'] = absorb_tool_scroll(app)
            except Exception:
                pass
            self._ui_yield(key)      # ★ v2.0：换个按钮/图例这一段也不短，再让一次

            ph = st.pop('placeholder', None)
            if ph:
                try:
                    ph['frame'].destroy()
                except Exception:
                    pass
            holder.pack(fill='both', expand=True)
            # ★ v1.8：从这里到 _ensure_embed 结束，update_idletasks（=全树重排，
            # 几百个控件 15~30ms/次）从 ~12 次压到必要的 4~5 次——v1.7 首开
            # 一半以上的时间都耗在这上面。省的依据：读几何的步骤靠上游刚做的
            # 重排就够，改布局的步骤自己内部都会重排。
            host.update_idletasks()
            # ★ v1.6：按钮宽度复检。先用统一规格建的，这里才能量到真实宽度——
            # 谁被 pack 压扁了就说明那一行放不下标准宽，那一行整体退回原宽（不裁字优先）。
            # （复检只读不改；它若收了按钮宽度，align 开头那次重排会兜住。）
            try:
                ui['btn_fit'] = fit_tool_buttons(host)
            except Exception:
                pass
            # ★ v1.6：真实宽高到这一刻才量得准，所以版面归一排在这里。
            # 它只改各层的 padx（不改坐标、不改 pack 顺序），
            # 窗口改宽窄时按原规则重排，再由下一次量到的差值自动补平。
            ref = None
            try:
                ref = _ref_box(host)
                if ref is not None:
                    ui['boxes'] = align_tool_boxes(host, ref)
                    # align 末尾只改了 padx 不重排；dock 开头那次统一重排会兜住
                    ui['dock'] = unify_bottom_dock(host, ref)
            except Exception:
                pass
            # ★ 真实宽高到这一刻才定下来：隐藏期间窗口还没 map，`winfo_width()` 是 1，
            # 只能按 winfo_reqwidth 估；个别「子控件很窄、靠 pack 拉伸」的卡片会估小、
            # 被 `tw < 200` 那道门槛漏掉。所以这里再扫一遍补上（已处理的有
            # `_round_done` 标记，不会重复圆角）。仍在同一个回调里、没让出主循环，
            # 所以第一次绘制就已经是最终形态，用户看不到这一步。
            # （round_tool_cards 只补画圆角底图，不改几何，不用重排。）
            if self.cfg.get('unity_theme', True):
                try:
                    more = round_tool_cards(host)
                    if more:
                        ui['rounds'] = (ui.get('rounds') or 0) + more
                except Exception:
                    pass
            holder.watch(host)
            holder.autofit(host)          # 压扁了就加高（宁可出滚动条，也不让文字叠一起）
            holder.sync()
            self._ui_yield(key)      # ★ v2.0：版面归一最重的一段，插在中间让一次
            # 真实宽高定下来之后，按真实尺寸补画一次圆角底（几毫秒）：
            # 改造阶段只能按需求尺寸预估，不补这一下会有「直角先闪一下」。
            try:
                ui['rounds2'] = refresh_rounds(host)
            except Exception:
                pass
            # ★ v1.6：复检一遍。操作栏高度是按内容量出来的，量完会改高度，
            # 也可能让外壳的滚动条状态翻一下；再对齐一次把最后 1~2px 抹平。
            # （三个函数各自内部都有必要的重排，这里不再逐个补 idle。）
            try:
                if ref is not None:
                    ui['boxes2'] = align_tool_boxes(host, ref)
                    ui['dock2'] = unify_bottom_dock(host, ref)
                    ui['btn_fit'] = (ui.get('btn_fit') or 0) + fit_tool_buttons(host)
                    ui['rounds3'] = refresh_rounds(host)
            except Exception:
                pass
            self._ui_yield(key)      # ★ v2.0：第二轮归一（align/dock/fit）也不便宜
            # ★ v2.0：列宽统一放在两轮版面归一**之后**——容器的 padx 定稿了，
            # 「撑满型」按钮的宽度才是最终值，才能拿它当这一列的基准。
            try:
                ui['btn_cols'] = align_btn_columns(host)
            except Exception:
                pass
            # ★ v1.7：操作栏固定在视口底部。必须放在两轮归一**之后**——
            # dock 高度要等 `_dock_need` 量完内容、`_dock_apply` 定稿后才能算
            # 「视口 - dock」的可用高度；早了量到的高度是错的。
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
        if '\n' in detail:                                # 完整堆栈：给个可滚动文本框
            txt = scrolledtext.ScrolledText(box, height=10, font=F_MONO, bg=C_SOFT,
                                            fg=C_ERR, relief='flat', bd=0, wrap='word',
                                            highlightthickness=1,
                                            highlightbackground=C_BORDER)
            txt.pack(fill='both', expand=True, padx=16, pady=(0, 16))
            txt.insert('1.0', detail)
            txt.config(state='disabled')
        else:                                             # 一句话说明：直接显示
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
        # 占位卡片先上屏，避免工具重建期间这一页空一块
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
                flags = 0x08000000                     # CREATE_NO_WINDOW，避免闪黑框
            subprocess.Popen(cmd, cwd=os.path.dirname(path), creationflags=flags)
        except Exception as e:
            messagebox.showerror('启动失败', '%r' % (e,), parent=self.root)

    # ================================================= 研发订单清洗（自建页）
    def _page_custom_po(self, page, tool):
        info = ([tool['desc']] if tool.get('desc') else []) + list(tool.get('bullets') or [])
        self._page_header(page, tool['name'], None, tool['accent'],
                          icon=tool['icon'], info=info)

        body = tk.Frame(page, bg=C_BG)
        # ★ v1.6：右边留滚动条泊位，这一页的卡片宽度和两个内嵌工具页完全一致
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

        # —— 执行栏（★ v1.5：钉在**最底部**，与「BOM 二供识别」「BOM 成本核算」
        #    底部那条操作栏的位置一致。注意它必须排在日志卡片**之前** pack：
        #    tk 是按 pack 的调用顺序分配空间的，先声明 side='bottom' 才能从底部
        #    预留出来，否则后面那张 expand=True 的日志卡会把它整个挤没。）
        #   ★ v1.6：高度 / 内边距 / 进度条间距与另外两个工具的底部操作栏同规格。
        #   高度不写死——登记到 _DOCK_BOX，等内嵌工具页量出「图例行 + 状态行 +
        #   进度条」要多少，三页一起抬到同一高度（本机 DPI 下一行字就有 30px，
        #   写死会把内容压扁）。
        dock = Card(body, radius=14, height=DOCK_H)
        dock.pack(side='bottom', fill='x', pady=(12, 0))
        dock.pack_propagate(False)
        _dock_register(dock)
        di = tk.Frame(dock, bg=C_CARD)
        di.pack(fill='both', expand=True, padx=CARD_INSET, pady=DOCK_PADY)
        # 尺寸与另外两个工具底部的主按钮完全同一规格（见 MAIN_BTN_SIZE）
        self.po_btn = primary_button(di, '开始清洗', self.po_run, icon='play',
                                     radius=10, width=MAIN_BTN_SIZE[0],
                                     height=MAIN_BTN_SIZE[1], align='center')
        self.po_btn.pack(side='right')
        left = tk.Frame(di, bg=C_CARD)
        # 右侧留 DOCK_GAP：主按钮不再自带宽边，进度条宽度就和另两页一致
        left.pack(side='left', fill='both', expand=True, padx=(0, DOCK_GAP))
        self.po_prog = ttk.Progressbar(left, orient='horizontal', mode='determinate',
                                       style='Custom.Horizontal.TProgressbar')
        self.po_prog.pack(side='bottom', fill='x', pady=(DOCK_GAP // 2, 0))
        # 说明行：两个工具那条栏里有一行图例，这里放一行等高的说明，
        # 三页底部栏的视觉分量才一致（不然这页底下空一截）
        hint = tk.Frame(left, bg=C_CARD)
        hint.pack(side='top', fill='x', pady=(0, 4))
        tk.Label(hint, text='按文件名 / sheet 名自动分流', font=F_TINY, bg=C_CARD,
                 fg=C_HINT, anchor='w').pack(side='left')
        tk.Label(hint, text='上海 · 仪征 · 合肥 · 委外', font=F_TINY, bg=C_CARD,
                 fg=C_MUTED, anchor='w').pack(side='left', padx=(10, 0))
        self.po_status = tk.Label(left, text='选好文件后点「开始清洗」', font=F_SMALL,
                                  bg=C_CARD, fg=C_MUTED, anchor='w')
        self.po_status.pack(side='top', fill='x')

        # —— 日志
        c4 = Card(body, radius=14)
        c4.pack(fill='both', expand=True, pady=(12, 0))
        h = tk.Frame(c4, bg=C_CARD)
        h.pack(fill='x', padx=CARD_INSET, pady=(13, 8))
        step_badge(h, 3, tool['accent']).pack(side='left')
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
            if messagebox.askyesno('完成', '已生成：\n%s\n\n现在打开输出目录吗？' % payload, parent=self.root):
                try:
                    os.startfile(os.path.dirname(payload))
                except Exception:
                    pass
        else:
            self.po_status.config(text='✗ 未完成')
            self.po_log('！' + payload)
            messagebox.showwarning('未完成', payload, parent=self.root)

    # ================================================= 设置页
    def _page_settings(self, page):
        self._page_header(page, '设置', icon='sliders')
        wrap, body, sync = scroll_area(page)
        wrap.pack(fill='both', expand=True, padx=14, pady=14)
        self.settings_sync = sync

        # —— 1 工具源码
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
        # v1.9：源码已经内联，默认就是这个；想让外壳跟着外部 .py 变再打开它。
        self.var_prefer_ext = tk.BooleanVar(value=self.cfg.get('prefer_external_source', False))
        tgr = tk.Frame(i1, bg=C_CARD)
        tgr.pack(fill='x', pady=(10, 0))
        _Toggle(tgr, '优先读取外部脚本（关=用一体化内联源码，改原始 .py 不再同步）',
                self.var_prefer_ext, command=self._toggle_prefer_ext).pack(anchor='w')

        # —— 2 主题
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
                emb = has_embedded(t['key'])           # v1.9：内联副本在，就一定能跑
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
        """切换「用内联源码 / 用磁盘最新 .py」：切完要清命名空间缓存并重建已打开的工具。"""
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
        """把界面上的选择收进配置（设置页还没建好时也能安全调用）。"""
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


# ------------------------------------------------------------------ 打包辅助
def _detect_assets(tool, path=None):
    """从源文件里扫出它自己会去读的同目录资源（图标/配置等）。

    v1.9：源码已经内联进来，所以优先扫内联的那份（没内联的旧工具才读磁盘）。
    """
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
    for m in re.finditer(r'os\.path\.join\(\s*(?:RESOURCE_DIR|BASE_DIR)\s*,\s*["\']([^"\']+)["\']', src):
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
        # v1.9：源码已内联进本文件，**不再复制 .py**（exe 里也不再需要它们）；
        # 只需要把工具自己会读的图片/配置json带上。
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
    # 顺带把可用图标也带上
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
    try:                          # 用原来那个图标；多尺寸 ICO，标题栏/任务栏都不糊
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
    """CLI 入口的收尾提示：**只有可交互终端才弹模态框**。

    踩过的坑（v1.4 修）：`--prepare` / `--make-spec` 这类构建入口在没有可交互
    终端的场合（后台脚本、CI、输出被重定向）弹出模态框，会**永久阻塞**——
    打包流程看着像「跑完了」，其实一直卡在等那一下点击，产物还是旧的。
    所以先判 stdin 是不是终端；非交互就只打印、直接返回。
    需要强制静默时设环境变量 `RD_TOOLBOX_NO_DIALOG=1`。
    """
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
    """Tk 的 winfo_id() 给的是**客户区**窗口，再往上一层才是带标题栏的框架窗口。

    截图 / DWM 属性都得用框架窗口：抓客户区的话截图里没有标题栏，
    就验证不到「图标对不对」「深色标题栏有没有生效」。
    依旧只在本程序自己的窗口树上走一层，不会碰到别的进程。
    """
    try:
        parent = ctypes.windll.user32.GetParent(ctypes.c_void_p(int(hwnd)))
        return int(parent) if parent else int(hwnd)
    except Exception:
        return int(hwnd)


def _icon_px(hwnd):
    """这个窗口所在屏的 DPI → Windows 实际会来取的 (小图标, 大图标) 像素尺寸。

    ⚠️ ★ 用 `GetSystemMetrics(SM_CXSMICON/SM_CXICON)` 是靠不住的：它给的是
    「进程 / 主屏」的指标，而且同一进程里**前后会变**——实测建窗口那一刻拿到
    16/32，窗口显示之后变成 24/48（本机 150% 缩放）。于是大图标被按 32 设进去，
    系统还得再缩到 48 → 又糊了。
    `GetDpiForWindow()` 给的是**这个窗口自己**的 DPI，16 和 32 乘上缩放比才是正解。
    """
    dpi = 96
    try:
        dpi = int(ctypes.windll.user32.GetDpiForWindow(ctypes.c_void_p(int(hwnd))) or 96)
    except Exception:
        try:                                             # 老系统：取屏幕 LOGPIXELSX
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
        if not user32.PrintWindow(hwnd, memdc, 2):      # PW_RENDERFULLCONTENT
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
        bi.biHeight = -h                                # 负数 = 自上而下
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
    """把控件的包围盒**裁进**它所在滚动画布的可视区，返回 (x, y, w, h) 或 None。

    v1.7 起工具内容在自己的画布里滚：滚出视口的控件仍然 mapped、几何坐标也在，
    但画布会把超出部分**裁掉**——拿未裁剪的坐标去和钉底 dock 比包围盒，
    就是「内容底部那行字压到操作栏上」的假重叠（屏幕上其实什么都没发生，
    dock 在画布外面，画布内容根本伸不到它那里）。
    所以参与重叠检测前，先把包围盒裁进每一个 Canvas 祖先的可视区；
    裁完是空的（整个都在视口外）返回 None，直接不参与检测。
    """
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
    """找「文字叠在一起」的地方：内嵌工具里两个可见文本控件的包围盒相交即算。

    这正是「底部状态栏和别的字挤一块」那类问题的自动化验收条件。
    被滚动画布整个裁出可视区的控件不参与（看不见的东西不会和谁叠）。
    """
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
    bad = []
    for i in range(len(items)):
        for j in range(i + 1, len(items)):
            a, b = items[i], items[j]
            if _is_ancestor(a[0], b[0]) or _is_ancestor(b[0], a[0]):
                continue
            ox = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
            oy = min(a[2] + a[4], b[2] + b[4]) - max(a[2], b[2])
            if ox > 3 and oy > 3:
                bad.append('重叠 %dx%d：%r ∩ %r' % (ox, oy, a[5], b[5]))
    return bad[:limit], len(items)


def find_btn_misalign(host):
    """★ v2.0：量化「同一列里的按钮有没有对齐」。

    v1.9 的老口径按「父容器 + side + fill」分组，只能发现同一个父里被拉开的
    按钮。截图红框那三只正好分属**两个**父容器（「浏览文件…」自己一个壳），
    窄 12px、左边缘凸出，老口径照样报「0 处不齐」——自检绿着，用户截图里却
    明摆着歪。新口径和 `align_btn_columns` 共用一把尺子：同一张卡片里、
    右边缘齐平、上下堆叠的按钮算一列，列里宽度不一致就是「不齐」。
    """
    bad = []
    for run in _col_groups(host):
        if len(set(it[2] for it in run)) < 2:          # y 全一样 = 横排，不参与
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
    try:                # ★ v2.0：自检自己按顺序切页，别让后台预载来抢同一页
        app.cfg['preload_embeds'] = False
        app._preload_pending = None
    except Exception:
        pass
    try:                                             # 自检固定浅色 + 标准尺寸，不受上次设置影响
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
            log.append('图标实际生效尺寸（小/大必须等于系统指标，否则会被二次缩放=糊）：%s'
                       % app.icon_state())
            log.append('深色标题栏属性回读（1=已生效；截图看不到 DWM 画的标题栏）：%s'
                       % app.titlebar_state())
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
                    root.geometry('1440x920+40+20')     # 深色这几张统一用标准尺寸
                    try:
                        app.apply_titlebar()            # 系统标题栏也跟着变，截图才看得出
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
                # ★ v1.7 钉底的高度收敛要过几轮事件（resync → sync → 重排），
                # 多泵两轮再量，别把暂态写进报告。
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
                    # 内嵌页的卡片是工具自己的 Frame（不是外壳的 Card），Cookie 尺子量不到，
                    # 直接用版面对齐那一步量到的实际像素——那才是屏幕上真的边界。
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
                            _cvh = _cv.winfo_height()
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
                        # ★ v1.9：同列按钮有没有对齐（同一列 = 左边缘 + 宽度都要一致）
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
                    # ★ v1.5 三项：底部主按钮统一成同规格圆角 / 补齐工具缺的清空入口 /
                    #   打开即清空工具自带的历史文件列表
                    log.append('    v1.5 增强：主按钮统一 %s 个 / 补「清空」按钮 %s 个 / 清空历史列表 %s 项'
                               % (ui.get('buttons', '-'), ui.get('clear_po', '-'),
                                  ui.get('fresh', '-')))
                    # ★ v1.6 四项：工具自带直角按钮换成外壳圆角按钮（含因行宽不足退回原宽的个数）/
                    #   图例行归一（去容器框、色块统一描边）/ 工具自带滚动条并入外壳 /
                    #   底部操作栏三页同高（页码从左到右同一左右边界）
                    dk = ui.get('dock') or {}
                    log.append('    v1.6 归一：圆角小按钮 %s 个（其中行宽不足退回原宽 %s 个）'
                               ' / 图例色块归一 %s 组 / 工具滚动条并入外壳 %s'
                               ' / 操作栏高 %s 进度条 %sx%s'
                               % (ui.get('sub_btns', '-'), ui.get('btn_fit', '-'),
                                  ui.get('legend', '-'), ui.get('scroll', '-'),
                                  dk.get('h', '-'), dk.get('w', '-'), dk.get('ph', '-')))
                    # ★ v1.7：操作栏固定在视口底部（内容在工具自己的画布里滚）
                    log.append('    v1.7 钉底：内容内滚 %s / dock 底边距视口底 %s px / dock 高 %s'
                               % ('是' if ui.get('pin') else '否（内容一屏内）',
                                  holder_pin_y, holder_pin_h))
            if shot and shot_dir:
                p = os.path.join(shot_dir, 'selftest_%s.png' % shot)
                try:
                    _capture_window(root.winfo_id(), p)
                    log.append('    截图 -> %s' % p)
                except Exception as e:
                    log.append('    截图失败：%r' % (e,))
            idx[0] += 1
            root.after(250, next_step)

        root.after(1700, check)                          # 等内嵌工具装载完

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
        print('已生成 %s（内含 %d 个原始脚本）' % (p, n))
        print('打包：pyinstaller %s' % os.path.basename(p))
        _fatal('已生成打包配置：\n%s\n\n收集到 %d 个原始脚本。\n\n'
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
    if sys.stdout is None:                            # pythonw / -w 打包下 stdout 可能是 None
        sys.stdout = open(os.devnull, 'w', encoding='utf-8')
    if sys.stderr is None:
        sys.stderr = open(os.devnull, 'w', encoding='utf-8')
    sys.exit(main())
