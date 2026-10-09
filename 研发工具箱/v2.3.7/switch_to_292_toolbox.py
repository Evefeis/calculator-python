# -*- coding: utf-8 -*-
"""生成 研发工具箱v2.3.7.py —— 内嵌成本核算换成 account_v2.9.2。

基座：v2.3.6（它已经是「启动观感修复 + 内嵌 v2.9.1」的版本），所以本脚本
只做「换内嵌源码 + 抬版本号 + 补说明」，不再重复启动修复那几处改动。

做四件事：
  1. _EMBED_SRC['cost'] -> 本地 account_v2.9.2.py（zlib+base64 内联，LF 视图）
  2. 版本号 v2.3.6 -> v2.3.7（文件头 docstring / 工具清单 label / APP_VERSION / APP_ID / TOOLS.file）
  3. 补 v2.3.7 更新说明
  4. 自检：cost 解压后与源文件（LF 归一后）逐字节一致

用法：<venv-python> switch_to_292_toolbox.py
"""
import ast
import base64
import hashlib
import io
import os
import sys
import zlib

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLBOX_IN = r'D:\calculator_python\研发工具箱\v2.3.6\研发工具箱v2.3.6.py'
TOOLBOX_OUT = os.path.join(HERE, '研发工具箱v2.3.7.py')
NEW_TOOL = r'D:\calculator_python\pythonProject1\account_v2.9.2.py'
NEW_NAME = 'account_v2.9.2.py'

for p in (TOOLBOX_IN, NEW_TOOL):
    if not os.path.exists(p):
        sys.exit('✗ 找不到 %s' % p)
os.makedirs(HERE, exist_ok=True)

print('工具箱模板：%s' % TOOLBOX_IN)
print('新工具源码：%s' % NEW_TOOL)


def read_lf(path):
    with io.open(path, 'r', encoding='utf-8', newline='') as f:
        return f.read().replace('\r\n', '\n')


# ------------------------------------------------------------------ 1. 压缩新源码
code = read_lf(NEW_TOOL)
print('新 cost：%d 行 / %d 字节（LF 视图）'
      % (code.count('\n') + 1, len(code.encode('utf-8'))))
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
DOC_TAG_OLD = '派能科技 · 研发工具箱（单文件整合版） v2.3.6'
DOC_TAG_NEW = '派能科技 · 研发工具箱（单文件整合版） v2.3.7'

DOC_LIST_OLD = '    ② BOM 成本核算      ->  account_v2.9.1.py'
DOC_LIST_NEW = '    ② BOM 成本核算      ->  account_v2.9.2.py'

DOC_ANCHOR_OLD = '【v2.3.6 更新（同步成本核算 v2.9.1 + 修启动观感）】'
DOC_ANCHOR_NEW = '''【v2.3.7 更新（同步成本核算 v2.9.2 + USD 折算）】
    · ★ 内嵌的 BOM 成本核算换成 account_v2.9.2
      = v2.9.1 的全部能力（标准 BOM 分析报表 + 手工 BOM 自动展平，13 项全齐）
      + v1.1.8 的「USD 行 ×1.3 折算」。
    · ★ USD 折算：数据表「币种」列写 USD 的行，含税单价与价税合计都自动 ×1.3 ——
      ERP 里 USD 结算的金额是不含税的，乘完才是含税口径。折算发生在取价之前，
      所以「按最低价核算」比的是折算后的含税单价，USD 行不会因数字偏小而假性胜出；
      也发生在备份原始单价之前，勾选「保留所有含税单价」时折算结果不会被还原冲掉。
      表里没有「币种」列时整段跳过。系数 1.3 写死在代码里（无界面开关）。
    · 只影响系统 BOM（标准 BOM）路径；手工 BOM 路径与 v2.9.1 逐字节一致。

【v2.3.6 更新（同步成本核算 v2.9.1 + 修启动观感）】'''

APP_VER_OLD = "APP_VERSION = 'v2.3.6'"
APP_VER_NEW = "APP_VERSION = 'v2.3.7'"

APP_ID_OLD = "APP_ID = 'pylontech.rd.toolbox.v236'"
APP_ID_NEW = "APP_ID = 'pylontech.rd.toolbox.v237'"

COST_FILE_OLD = "        'file': 'account_v2.9.1.py',"
COST_FILE_NEW = "        'file': 'account_v2.9.2.py',"

EDITS = [
    ('版本头 docstring', DOC_TAG_OLD, DOC_TAG_NEW),
    ('工具清单 label', DOC_LIST_OLD, DOC_LIST_NEW),
    ('docstring 新增 v2.3.7 说明', DOC_ANCHOR_OLD, DOC_ANCHOR_NEW),
    ('APP_VERSION', APP_VER_OLD, APP_VER_NEW),
    ('APP_ID', APP_ID_OLD, APP_ID_NEW),
    ('TOOLS cost file', COST_FILE_OLD, COST_FILE_NEW),
]

# 先在**换过 _EMBED_SRC 的**文本上校验锚点唯一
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
with io.open(TOOLBOX_OUT, 'w', encoding='utf-8', newline='') as f:
    f.write(t)
print('已写出 %s' % TOOLBOX_OUT)

# ------------------------------------------------------------------ 5. 自检
# ★ 比对口径提醒（踩过的坑）：
#   磁盘上的 account_v2.9.2.py 是 CRLF（源码交付约定），而工具箱内嵌源码一律 LF
#   （内嵌契约）。所以「内嵌 vs 磁盘」必须先把两侧 CRLF->LF 归一再比；直接拿裸字节
#   对比会得到「行数个 \r」造成的假 False（差值恰好等于行数）。
try:
    tree2 = ast.parse(t)
except SyntaxError as e:
    sys.exit('✗ 语法错误：%s' % e)

embed2 = None
for node in tree2.body:
    if isinstance(node, ast.Assign):
        for tgt in node.targets:
            if isinstance(tgt, ast.Name) and tgt.id == '_EMBED_SRC':
                embed2 = ast.literal_eval(node.value)
assert embed2 is not None, '重写后找不到 _EMBED_SRC'

emb_cost = zlib.decompress(base64.b64decode(embed2['cost'][1]))
same_lf = emb_cost.decode('utf-8') == code
disk_raw = open(NEW_TOOL, 'rb').read()
same_lf2 = emb_cost.replace(b'\r\n', b'\n') == disk_raw.replace(b'\r\n', b'\n')
n_crlf = emb_cost.count(b'\r\n')

print()
print('  ── 自检 ──')
print('  cost 内嵌源码与 %s（LF 视图）逐字符一致 : %s' % (NEW_NAME, same_lf))
print('  cost 内嵌源码与磁盘文件归一化后一致     : %s' % same_lf2)
print('  内嵌 cost CRLF 计数（内嵌契约应为 0）   : %d' % n_crlf)
print('  _EMBED_SRC key                          : %s' % list(embed2.keys()))
print('  cost 标签                                : %s' % embed2['cost'][0])
print('  APP_VERSION                              : %s'
      % ('v2.3.7' if "APP_VERSION = 'v2.3.7'" in t else '??'))
print('  APP_ID                                   : %s'
      % ('pylontech.rd.toolbox.v237' if "v237" in t else '??'))
print('  旧版本号 v2.3.6 残留                     : %d 处（docstring 历史段落里属正常）'
      % t.count('v2.3.6'))
print('  cost 标签仍指向 v2.9.1 的残留            : %d 处'
      % t.count('account_v2.9.1.py'))
print('  行数 %d / 字节 %d / CRLF %d / 语法 OK'
      % (t.count('\r\n') + 1, len(t.encode('utf-8')), t.count('\r\n')))

ok = same_lf and same_lf2 and n_crlf == 0
sys.exit(0 if ok else 1)
