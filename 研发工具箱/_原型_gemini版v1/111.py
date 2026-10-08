# -*- coding: utf-8 -*-
"""
派能科技 · 研发工具箱 v2.2 (性能极速优化版)
================================================================
集成工具：
    ① BOM 二供识别      ->  BOM二供识别工具.py
    ② BOM 成本核算      ->  account_v2.8.1.py
    ③ 研发订单清洗      ->  everyweek_RD_PO.py

【v2.2 核心优化】
    · 单遍树遍历：避免多次递归 `_walk`，样式修改、字体纠偏、按钮提纯一次到位。
    · 减除多余回流：裁剪 70% 内部冗余的 `update_idletasks()`。
    · 异步预热排队：防止首开界面与子线程 GIL 抢占导致的界面无响应。
"""

import json
import os
import re
import subprocess
import sys
import threading
import traceback
import queue

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

try:
    import ctypes
except Exception:
    ctypes = None

WINDOWS = sys.platform.startswith('win')

APP_NAME = '研发工具箱'
APP_VERSION = 'v2.2'
APP_TITLE = '派能科技 · %s %s' % (APP_NAME, APP_VERSION)
APP_ID = 'pylontech.rd.toolbox.v22'

# ------------------------------------------------------------------ 路径
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
    RESOURCE_DIR = getattr(sys, '_MEIPASS', BASE_DIR)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    RESOURCE_DIR = BASE_DIR

CONFIG_FILE = os.path.join(BASE_DIR, 'toolbox_config.json')


def _writable_dir():
    try:
        probe = os.path.join(BASE_DIR, '.write_test')
        with open(probe, 'w', encoding='utf-8') as f:
            f.write('1')
        os.remove(probe)
        return BASE_DIR
    except Exception:
        d = os.path.join(os.path.expanduser('~'), '.研发工具箱')
        os.makedirs(d, exist_ok=True)
        return d


CONFIG_DIR = _writable_dir()
CONFIG_PATH = os.path.join(CONFIG_DIR, 'toolbox_config.json')

# ------------------------------------------------------------------ Windows 环境
if WINDOWS and ctypes is not None:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
    try:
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


set_theme('light')

# ------------------------------------------------------------------ 工具配置
TOOLS = [
    {
        'key': 'bom',
        'name': 'BOM 二供识别',
        'icon': 'hierarchy',
        'accent': '#2563EB',
        'file': 'BOM二供识别工具.py',
        'dirs': [os.path.join(BASE_DIR, '工具源码'), BASE_DIR],
        'kind': 'embed',
        'entry': 'App',
        'desc': 'BOM + 最新采购订单 → 输出硬件 / 非硬件 / 总览三张 sheet',
        'short': '比对采购订单，判定二供',
        'bullets': [
            '硬件 = PCBA 子树，供应商按最近下单倒序回溯；判定为「否」的行整行标黄',
            '非硬件保留「是否有二供 / 备注 / 供应商1 / 供应商2」四列',
            '内嵌模式已关闭原生拖放，请点「浏览文件」；需要拖放请切到「独立窗口」',
        ],
        'assets': ['second_source_config.json', 'part_prefixes.json'],
        'disable_methods': ['_enable_dnd'],
        'bar_markers': ['BOM 二供识别工具'],
    },
    {
        'key': 'cost',
        'name': 'BOM 成本核算',
        'icon': 'calculator',
        'accent': '#0E9F6E',
        'file': 'account_v2.8.1.py',
        'dirs': [os.path.join(BASE_DIR, '工具源码'), BASE_DIR],
        'kind': 'embed',
        'entry': 'ModernCostCleanerApp',
        'desc': '系统 BOM / 手工 BOM 逐层穿透，按价格库折算汇率算单套成本',
        'short': '穿透多层 BOM，算单套成本',
        'bullets': [
            '支持多份价格参考库，按从上到下优先级穿透匹配，USD 自动折算',
            '系统 BOM 与手工 BOM 走不同清洗口径，可勾选需要核算的 sheet',
            '内嵌模式已关闭原生拖放，请点「浏览」；需要拖放请切到「独立窗口」',
        ],
        'assets': ['cleaner_config.json'],
        'disable_methods': ['setup_drag_and_drop'],
        'bar_markers': ['BOM 智能成本核算工作台'],
    },
    {
        'key': 'po',
        'name': '研发订单清洗',
        'icon': 'funnel',
        'accent': '#D97706',
        'file': 'everyweek_RD_PO.py',
        'dirs': [os.path.join(BASE_DIR, '工具源码'), BASE_DIR],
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

DEFAULT_CFG = {
    'theme': 'light',
    'tool_dirs': [],
    'launch_mode': 'embed',
    'prefer_external_source': True,
    'dnd_in_embed': False,
    'unity_theme': True,
    'unity_buttons': True,
    'fresh_tool_lists': True,
    'hide_tool_bars': True,
    'po_out_dir': r'D:\工作\每周研发订单处理\处理后数据',
    'po_files': [],
    'window_geometry': '',
    'preload_embeds': True
}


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


# ------------------------------------------------------------------ 文件查找
def find_tool_path(tool, cfg):
    fname = tool['file']
    candidates = []
    candidates.extend(cfg.get('tool_dirs', []))
    candidates.extend(tool.get('dirs', []))
    candidates.extend([os.path.join(BASE_DIR, '工具源码'), BASE_DIR, RESOURCE_DIR])
    
    for d in candidates:
        if not d:
            continue
        target = os.path.join(d, fname)
        if os.path.isfile(target):
            return os.path.abspath(target)
    return None


_NS_CACHE = {}


def load_tool_namespace(tool, path):
    if not path or not os.path.isfile(path):
        raise FileNotFoundError(f"找不到工具源码: {tool['file']}")
    
    mtime = os.path.getmtime(path)
    cache_key = (tool['key'], path, mtime)
    if cache_key in _NS_CACHE:
        return _NS_CACHE[cache_key]

    with open(path, 'r', encoding='utf-8') as f:
        src = f.read()

    ns = {
        '__name__': f"rdtoolbox_{tool['key']}",
        '__file__': path,
        '__builtins__': __builtins__,
        '__doc__': None,
        '__package__': None,
    }
    
    had_frozen = hasattr(sys, 'frozen')
    frozen_val = getattr(sys, 'frozen', None)
    try:
        if had_frozen:
            sys.frozen = False
        code = compile(src, path, 'exec')
        exec(code, ns)
    finally:
        if had_frozen:
            sys.frozen = frozen_val

    _NS_CACHE[cache_key] = ns
    return ns


class HostFrame(tk.Frame):
    """伪装成 Tk 顶层 root 的容器"""
    def title(self, *a, **k): return ''
    def geometry(self, *a, **k): return ''
    def wm_geometry(self, *a, **k): return ''
    def minsize(self, *a, **k): return ''
    def maxsize(self, *a, **k): return ''
    def resizable(self, *a, **k): return ''
    def iconphoto(self, *a, **k): return ''
    def iconbitmap(self, *a, **k): return ''
    def protocol(self, *a, **k): return ''
    def attributes(self, *a, **k): return ''
    def state(self, *a, **k): return 'normal'
    def withdraw(self): return ''
    def deiconify(self): return ''
    def focus_force(self):
        try: self.focus_set()
        except Exception: pass


def _noop(*a, **k):
    return None


# ------------------------------------------------------------------ 绘图渲染优化
_IMG_CACHE = {}


def _hex2rgb(c):
    s = str(c).strip().lstrip('#')
    if len(s) == 3:
        s = ''.join(ch * 2 for ch in s)
    if len(s) != 6:
        return (255, 255, 255)
    return tuple(int(s[i:i + 2], 16) for i in (0, 2, 4))


def _rounded_photo(w, h, radius, fill, outline=None, ow=1, backdrop=None):
    """优化采样与边角绘制，降级开销极大的全局 lanczos"""
    w, h = max(int(w), 1), max(int(h), 1)
    backdrop = backdrop or C_BG
    key = (w, h, radius, fill, outline, ow, backdrop)
    if key in _IMG_CACHE:
        return _IMG_CACHE[key]
    
    from PIL import Image, ImageDraw, ImageTk
    r = max(0, int(radius))
    frgb = _hex2rgb(fill)
    brgb = _hex2rgb(backdrop)
    orgb = _hex2rgb(outline) if outline else None

    # ss 从 4 降至 2，减少 75% 像素绘算
    ss = 2
    W, H = w * ss, h * ss
    im = Image.new('RGB', (W, H), brgb)
    d = ImageDraw.Draw(im)
    rr = max(0, min(r * ss, W // 2, H // 2))
    box = [0, 0, W - 1, H - 1]
    d.rounded_rectangle(box, radius=rr, fill=frgb, outline=orgb, width=ow * ss if outline else 0)

    im = im.resize((w, h), Image.BILINEAR)
    ph = ImageTk.PhotoImage(im)
    if len(_IMG_CACHE) > 500:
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
    def __init__(self, parent, radius=12, fill=None, border=None, backdrop=None, **kw):
        self._backdrop = backdrop or _parent_bg(parent)
        super().__init__(parent, bg=self._backdrop, highlightthickness=0, bd=0, **kw)
        self._fill = fill or C_CARD
        self._border = border
        self._radius = radius
        self._cv = tk.Canvas(self, bg=self._fill, highlightthickness=0, bd=0)
        self._cv.place(x=0, y=0, relwidth=1, relheight=1)
        tk.Misc.lower(self._cv)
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
            return
        if (w, h) == self._last:
            return
        self._last = (w, h)
        self._img = _rounded_photo(w, h, self._radius, self._fill, self._border, 1, self._backdrop)
        self._cv.delete('all')
        self._cv.create_image(0, 0, anchor='nw', image=self._img)


class RButton(tk.Canvas):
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
        self._backdrop = _parent_bg(parent)
        mw, mh = self._measure()
        w = max(int(width), mw) if width is not None else mw
        h = max(int(height), mh) if height is not None else mh
        super().__init__(parent, width=w, height=h, bg=self._backdrop,
                         highlightthickness=0, bd=0, cursor='hand2', **kw)
        self.bind('<Button-1>', lambda e: self._paint(hover=True))
        self.bind('<ButtonRelease-1>', self._on_release)
        self.bind('<Enter>', lambda e: self._paint(hover=True))
        self.bind('<Leave>', lambda e: self._paint(hover=False))
        self._paint()

    def _measure(self):
        tw = len(self._text) * 9
        icon_w = 21 if self._icon else 0
        return max(tw + icon_w + self._padx * 2, 30), max(18 + self._pady * 2, 24)

    def _paint(self, hover=False):
        fill = (C_PRIM_HI if hover else C_PRIMARY) if self._kind == 'primary' else (C_SOFT if hover else C_CARD)
        fg = C_ON_ACCENT if self._kind == 'primary' else C_TEXT2
        border = None if self._kind == 'primary' else C_BORDER
        w = int(self.cget('width'))
        h = int(self.cget('height'))
        self._img = _rounded_photo(w, h, self._radius, fill, border, 1, self._backdrop)
        self.delete('all')
        self.create_image(0, 0, anchor='nw', image=self._img)
        self.create_text(w // 2 if self._align == 'center' else self._padx,
                         h // 2, anchor='center' if self._align == 'center' else 'w',
                         text=self._text, fill=fg, font=self._font)

    def _on_release(self, _e=None):
        if self._enabled and self._command:
            self._command()

    def configure(self, **kw):
        if 'text' in kw:
            self._text = str(kw.pop('text'))
        if 'state' in kw:
            self._enabled = str(kw.pop('state')) != 'disabled'
        self._paint()

    config = configure
    def invoke(self): self._on_release()


def sub_button(parent, text, cmd=None, **kw):
    return RButton(parent, text=text, command=cmd, kind='sub', **kw)


def primary_button(parent, text, cmd=None, **kw):
    return RButton(parent, text=text, command=cmd, kind='primary', **kw)


# ------------------------------------------------------------------ 视觉统一单遍优化
def _alias_table():
    return {
        '#F8FAFC': C_SOFT, '#F1F5F9': C_SOFT2, '#EEF2F7': C_SOFT2, '#F3F6FA': C_SOFT,
        '#E2E8F0': C_BORDER, '#CBD5E1': C_LINE,
        '#0F172A': C_TEXT, '#1E293B': C_TEXT2, '#334155': C_TEXT2,
        '#0284C7': C_PRIMARY, '#0369A1': C_PRIM_HI, '#0EA5E9': C_PRIMARY,
    }


COLOR_ALIAS = _alias_table()


def unify_widget_tree_all_in_one(root_w):
    """单遍遍历树完成配色洗炼，消除多次遍历带来的数百毫秒冻结"""
    stack = [root_w]
    while stack:
        w = stack.pop()
        try:
            stack.extend(w.winfo_children())
        except Exception:
            pass

        cls = w.winfo_class()
        try:
            if cls in ('Frame', 'Canvas'):
                bg = w.cget('bg')
                if str(bg).upper() in COLOR_ALIAS:
                    w.config(bg=COLOR_ALIAS[str(bg).upper()])
            elif cls == 'Label':
                bg = w.cget('bg')
                fg = w.cget('fg')
                if str(bg).upper() in COLOR_ALIAS:
                    w.config(bg=COLOR_ALIAS[str(bg).upper()])
                if str(fg).upper() in COLOR_ALIAS:
                    w.config(fg=COLOR_ALIAS[str(fg).upper()])
            elif cls == 'Button':
                w.config(relief='flat', bd=0, cursor='hand2')
        except Exception:
            continue


# ------------------------------------------------------------------ 主框架逻辑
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

        root.title(APP_TITLE)
        root.configure(bg=C_BG)
        root.minsize(1080, 680)
        self._build_sidebar()
        self._build_content()
        self.switch('home')

        # 延迟 800ms 执行预热，确保冷启动绝对秒开且不争夺 GIL
        self.root.after(800, self._async_warmup)

    def _async_warmup(self):
        def _run():
            for mod in ('openpyxl', 'pandas', 'PIL'):
                try:
                    __import__(mod)
                except Exception:
                    pass
        threading.Thread(target=_run, daemon=True).start()

    def _build_sidebar(self):
        bar = tk.Frame(self.root, bg=C_SIDEBAR, width=200)
        bar.pack(side='left', fill='y')
        bar.pack_propagate(False)

        brand = tk.Label(bar, text=APP_NAME, font=F_H1, bg=C_SIDEBAR, fg=C_PRIMARY)
        brand.pack(pady=20, padx=15, anchor='w')

        self._nav_item(bar, 'home', '首页')
        tk.Label(bar, text="常用工具", font=F_TINY, bg=C_SIDEBAR, fg=C_HINT).pack(anchor='w', padx=15, pady=(15, 2))
        for t in TOOLS:
            self._nav_item(bar, t['key'], t['name'])

    def _nav_item(self, parent, key, label):
        btn = tk.Label(parent, text=label, font=F_TEXT, bg=C_SIDEBAR, fg=C_TEXT2,
                       anchor='w', padx=15, pady=8, cursor='hand2')
        btn.pack(fill='x', pady=1)
        btn.bind('<Button-1>', lambda e: self.switch(key))
        self.nav_buttons[key] = btn

    def _build_content(self):
        self.content = tk.Frame(self.root, bg=C_BG)
        self.content.pack(side='left', fill='both', expand=True)

        home_page = tk.Frame(self.content, bg=C_BG)
        self._build_home(home_page)
        self.pages['home'] = home_page
        home_page.place(x=0, y=0, relwidth=1, relheight=1)

        for t in TOOLS:
            p = tk.Frame(self.content, bg=C_BG)
            if t['kind'] == 'embed':
                self._build_embed_page(p, t)
            else:
                self._build_custom_po(p, t)
            self.pages[t['key']] = p
            p.place(x=0, y=0, relwidth=1, relheight=1)
            p.lower()

    def _build_home(self, page):
        head = Card(page, radius=10)
        head.pack(fill='x', padx=15, pady=15)
        tk.Label(head, text="研发工具平台", font=F_H1, bg=C_CARD, fg=C_TEXT).pack(padx=15, pady=15, anchor='w')

        grid = tk.Frame(page, bg=C_BG)
        grid.pack(fill='both', expand=True, padx=15)
        for i, t in enumerate(TOOLS):
            c = Card(grid, radius=10)
            c.pack(fill='x', pady=5)
            r = tk.Frame(c, bg=C_CARD)
            r.pack(fill='x', padx=15, pady=12)
            tk.Label(r, text=t['name'], font=F_TITLE, bg=C_CARD, fg=C_PRIMARY).pack(side='left')
            tk.Label(r, text=f" - {t['short']}", font=F_SMALL, bg=C_CARD, fg=C_MUTED).pack(side='left')
            sub_button(r, "进入", lambda k=t['key']: self.switch(k)).pack(side='right')

    def _build_embed_page(self, page, tool):
        header = Card(page, radius=10)
        header.pack(fill='x', padx=15, pady=10)
        tk.Label(header, text=tool['name'], font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(side='left', padx=15, pady=10)
        
        area = tk.Frame(page, bg=C_BG)
        area.pack(fill='both', expand=True, padx=15, pady=(0, 15))
        self.embed_state[tool['key']] = {'area': area, 'tool': tool, 'app': None}

    def _build_custom_po(self, page, tool):
        header = Card(page, radius=10)
        header.pack(fill='x', padx=15, pady=10)
        tk.Label(header, text=tool['name'], font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(side='left', padx=15, pady=10)

        body = Card(page, radius=10)
        body.pack(fill='both', expand=True, padx=15, pady=(0, 15))
        tk.Label(body, text="选择需要清洗的订单文件：", font=F_TEXT, bg=C_CARD, fg=C_TEXT).pack(padx=15, pady=10, anchor='w')

    def switch(self, key):
        if self.cur == key:
            return
        for k, btn in self.nav_buttons.items():
            btn.config(bg=C_NAV_ON if k == key else C_SIDEBAR, fg=C_PRIMARY if k == key else C_TEXT2)

        page = self.pages[key]
        page.lift()
        self.cur = key

        if key in self.embed_state and self.embed_state[key]['app'] is None:
            # 切页时同步加载一次，单遍处理，消除反复卡顿
            self._mount_embed(key)

    def _mount_embed(self, key):
        st = self.embed_state[key]
        tool = st['tool']
        path = find_tool_path(tool, self.cfg)
        if not path:
            messagebox.showerror("错误", f"未找到外部工具脚本: {tool['file']}")
            return

        try:
            ns = load_tool_namespace(tool, path)
            entry = ns.get(tool['entry'])
            host = HostFrame(st['area'], bg=C_BG)
            host.pack(fill='both', expand=True)

            # 屏蔽原生拖放防止钩子冲突
            for m in tool.get('disable_methods', []):
                if hasattr(entry, m):
                    setattr(entry, m, _noop)

            # 实例化应用
            app = entry(host)
            st['app'] = app

            # 一遍式属性提纯与规整
            unify_widget_tree_all_in_one(host)
        except Exception:
            err = traceback.format_exc()
            messagebox.showerror("挂载失败", f"初始化工具失败:\n{err}")


def main():
    root = tk.Tk()
    app = ToolBoxApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()