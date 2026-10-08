# -*- coding: utf-8 -*-
"""生成 研发工具箱v2.3.6.py —— 内嵌成本核算换成 account_v2.9.1 + 修启动空白框。

做四件事：
  1. 把 _EMBED_SRC['cost'] 换成本地 account_v2.9.1.py（zlib+base64 内联）
  2. 版本号 v2.3.5 -> v2.3.6（APP_VERSION / APP_ID / 文件头 docstring / TOOLS 里的 file 标签）
  3. 补 v2.3.6 更新说明
  4. 修「打开先跳空白框、再跳到中间」：
     入口 root.withdraw() + __init__ 兜底 withdraw + 界面搭完 _reveal() 一次性显形

用法：<venv-python> switch_to_291_toolbox.py
"""
import ast
import base64
import io
import os
import shutil
import sys
import zlib

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLBOX_IN = os.path.join(HERE, '研发工具箱.py')
TOOLBOX_OUT = os.path.join(HERE, '研发工具箱v2.3.6.py')
NEW_TOOL = r'D:\calculator_python\pythonProject1\account_v2.9.1.py'
NEW_NAME = 'account_v2.9.1.py'

for p in (TOOLBOX_IN, NEW_TOOL):
    if not os.path.exists(p):
        sys.exit('✗ 找不到 %s' % p)

print('工具箱模板：%s' % os.path.basename(TOOLBOX_IN))
print('新工具源码：%s' % NEW_TOOL)


def read_lf(path):
    with io.open(path, 'r', encoding='utf-8', newline='') as f:
        return f.read().replace('\r\n', '\n')


# ------------------------------------------------------------------ 1. 压缩新源码
code = read_lf(NEW_TOOL)
b64 = base64.b64encode(zlib.compress(code.encode('utf-8'))).decode('ascii')
print('新 cost base64 长度：%d 字符（%.1f KB）' % (len(b64), len(b64) / 1024.0))

t = read_lf(TOOLBOX_IN)

# ------------------------------------------------------------------ 2. 重建 _EMBED_SRC
tree = ast.parse(t)
embed_node = None
for node in tree.body:
    if isinstance(node, ast.Assign):
        for tgt in node.targets:
            if isinstance(tgt, ast.Name) and tgt.id == '_EMBED_SRC':
                embed_node = node
                break
    if embed_node:
        break
if embed_node is None:
    sys.exit('✗ 没找到 _EMBED_SRC 定义')

embed = ast.literal_eval(embed_node.value)
print('原有 key：%s' % list(embed.keys()))
if 'cost' not in embed:
    sys.exit('✗ _EMBED_SRC 里没有 cost 项')
print('cost：%s  ->  %s' % (embed['cost'][0], NEW_NAME))
embed['cost'] = (NEW_NAME, b64)

lines = t.splitlines(keepends=True)
start, end = embed_node.lineno - 1, embed_node.end_lineno - 1


def fmt_b64(s, indent='      '):
    if not s:
        return "''"
    return '\n'.join("%s'%s'" % (indent, s[i:i + 72])
                     for i in range(0, len(s), 72))


block = ['_EMBED_SRC = {\n']
for k in embed.keys():
    fname, data = embed[k]
    block.append("    '%s': ('%s',\n" % (k, fname))
    block.append(fmt_b64(data) + '),\n')
block.append('}\n')
t = ''.join(lines[:start]) + ''.join(block) + ''.join(lines[end + 1:])

# ------------------------------------------------------------------ 3. 文本改写
DOC_TAG_OLD = '派能科技 · 研发工具箱（单文件整合版） v2.3.3'
DOC_TAG_NEW = '派能科技 · 研发工具箱（单文件整合版） v2.3.6'

DOC_LIST_OLD = '''    ② BOM 成本核算      ->  account_v2.8.1.py'''
DOC_LIST_NEW = '''    ② BOM 成本核算      ->  account_v2.9.1.py'''

DOC_ANCHOR_OLD = '【v2.3.1 新增（研发订单清洗页）】'
DOC_ANCHOR_NEW = '''【v2.3.6 更新（同步成本核算 v2.9.1 + 修启动观感）】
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

【v2.3.1 新增（研发订单清洗页）】'''

APP_VER_OLD = "APP_VERSION = 'v2.3.5'"
APP_VER_NEW = "APP_VERSION = 'v2.3.6'"

APP_ID_OLD = "APP_ID = 'pylontech.rd.toolbox.v233'"
APP_ID_NEW = "APP_ID = 'pylontech.rd.toolbox.v236'"

COST_FILE_OLD = "        'file': 'account_v2.8.3.py',"
COST_FILE_NEW = "        'file': 'account_v2.9.1.py',"

INIT_OLD = '''        root.title(APP_TITLE)
        root.configure(bg=C_BG)
        root.minsize(1180, 740)
        self._apply_icon()
        self._center(1440, 920)
        root.protocol('WM_DELETE_WINDOW', self.on_close)
        self._build_all('home')
        self.root.after(80, self._pump_ui)'''
INIT_NEW = '''        # ★ v2.3.6 修「先跳空白框、再跳到中间」：tk.Tk() 一返回，Windows 就已经把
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
        self.root.after(80, self._pump_ui)'''

REVEAL_OLD = '''    # ---------------- 构建 / 重建
    def _reset_refs(self):'''
REVEAL_NEW = '''    # ---------------- 显形（★ v2.3.6）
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
    def _reset_refs(self):'''

MAIN_OLD = '''    try:
        root = tk.Tk()
        ToolBoxApp(root)
        root.mainloop()'''
MAIN_NEW = '''    try:
        root = tk.Tk()
        # ★ v2.3.6：tk.Tk() 返回时窗口已被 Windows 映射，先隐藏；
        #   由 ToolBoxApp._reveal() 在界面搭完后一次性显形，消除启动空白框。
        root.withdraw()
        ToolBoxApp(root)
        root.mainloop()'''

EDITS = [
    ('版本头 docstring', DOC_TAG_OLD, DOC_TAG_NEW),
    ('工具清单 label', DOC_LIST_OLD, DOC_LIST_NEW),
    ('docstring 新增 v2.3.6 说明', DOC_ANCHOR_OLD, DOC_ANCHOR_NEW),
    ('APP_VERSION', APP_VER_OLD, APP_VER_NEW),
    ('APP_ID', APP_ID_OLD, APP_ID_NEW),
    ('TOOLS cost file', COST_FILE_OLD, COST_FILE_NEW),
    ('__init__ withdraw + _reveal', INIT_OLD, INIT_NEW),
    ('新增 _reveal 方法', REVEAL_OLD, REVEAL_NEW),
    ('main 入口 withdraw', MAIN_OLD, MAIN_NEW),
]

bad = []
for label, old, _new in EDITS:
    n = t.count(old)
    if n != 1:
        bad.append((label, n))
if bad:
    print('[FAIL] 以下锚点命中数不为 1，未写任何文件：')
    for label, n in bad:
        print('   count=%d  %s' % (n, label))
    sys.exit(1)

for _label, old, new in EDITS:
    t = t.replace(old, new, 1)

# ------------------------------------------------------------------ 4. 写回（CRLF）
t = t.replace('\r\n', '\n').replace('\n', '\r\n')
if os.path.exists(TOOLBOX_IN) and not os.path.exists(TOOLBOX_IN + '.bak'):
    shutil.copy2(TOOLBOX_IN, TOOLBOX_IN + '.bak')
with io.open(TOOLBOX_OUT, 'wb') as f:
    f.write(t.encode('utf-8'))
print('已写出 %s' % TOOLBOX_OUT)

# ------------------------------------------------------------------ 5. 自检
# ★ 比对口径提醒（踩过的坑）：
#   磁盘上的 account_v2.9.1.py 是 CRLF（源码交付约定），而工具箱内嵌源码一律 LF
#   （内嵌契约）。所以「内嵌 vs 磁盘」必须先把两侧 CRLF->LF 归一再比；直接拿裸字节
#   对比会得到 4672 个 '\r' 造成的假 False（差 222006-217334=4672 字节）。
#   本脚本里的 code = read_lf(NEW_TOOL) 已经是 LF 视图，故此处比对为 True 是正确的。
#   需要独立复验时跑同目录的 verify_v236.py（含归一化断言 + 内嵌 LF 契约断言）。
try:
    tree2 = ast.parse(t)
except SyntaxError as e:
    sys.exit('✗ 语法错误：%s' % e)

# 断言 _EMBED_SRC 里的 cost 解压后与源文件逐字节一致
embed2 = None
for node in tree2.body:
    if isinstance(node, ast.Assign):
        for tgt in node.targets:
            if isinstance(tgt, ast.Name) and tgt.id == '_EMBED_SRC':
                embed2 = ast.literal_eval(node.value)
assert embed2 is not None, '重写后找不到 _EMBED_SRC'
same = zlib.decompress(base64.b64decode(embed2['cost'][1])).decode('utf-8') == code
print('  cost 内嵌源码与 %s 解压后一致：%s' % (NEW_NAME, same))
print('  _EMBED_SRC key：%s' % list(embed2.keys()))
print('  APP_VERSION = %s' % ('v2.3.6' if "APP_VERSION = 'v2.3.6'" in t else '??'))
print('  _reveal 定义数 = %d' % t.count('def _reveal(self)'))
print('  root.withdraw() 调用数 = %d' % t.count('root.withdraw()'))
print('  行数 %d / 字节 %d / 语法 OK'
      % (t.count('\r\n') + 1, len(t.encode('utf-8'))))
sys.exit(0 if same else 1)
