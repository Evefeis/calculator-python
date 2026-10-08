# -*- coding: utf-8 -*-
"""把 研发工具箱.py 里内嵌的 account_v2.8.1 换成 account_v2.8.2。

用法：
  1. 本脚本、研发工具箱.py、account_v2.8.2.py 放同一目录
  2. python switch_to_282.py
  3. 研发工具箱.py 会被更新（旧文件备份为 .bak）
"""
import ast
import base64
import os
import re
import shutil
import sys
import zlib

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLBOX = None
NEW_SRC = None

# 找工具箱主文件（容忍各种命名）
for name in ('研发工具箱.py', '研发工具箱v2.3.1.py', '研发工具箱v2.3.py'):
    p = os.path.join(HERE, name)
    if os.path.exists(p):
        TOOLBOX = p
        break
if TOOLBOX is None:
    sys.exit('✗ 没找到 研发工具箱*.py')

# 找新版工具源码
for name in ('account_v2.8.2.py', 'account_v2.8.2 (1).py'):
    p = os.path.join(HERE, name)
    if os.path.exists(p):
        NEW_SRC = p
        break
if NEW_SRC is None:
    sys.exit('✗ 没找到 account_v2.8.2.py')

print('工具箱：%s' % os.path.basename(TOOLBOX))
print('新工具：%s' % os.path.basename(NEW_SRC))

# ============ 1. 压缩新源码 ============
with open(NEW_SRC, 'r', encoding='utf-8') as f:
    code = f.read()
b64 = base64.b64encode(zlib.compress(code.encode('utf-8'))).decode('ascii')
print('新 base64 长度：%d 字符（%.1f KB）' % (len(b64), len(b64) / 1024.0))

# ============ 2. 定位工具箱里的 _EMBED_SRC ============
with open(TOOLBOX, 'r', encoding='utf-8') as f:
    src_all = f.read()
lines = src_all.splitlines(keepends=True)

tree = ast.parse(src_all)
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

start = embed_node.lineno - 1            # 0-indexed
end = embed_node.end_lineno - 1          # 0-indexed，指向 }

embed = ast.literal_eval(embed_node.value)
print('原有 key：%s' % list(embed.keys()))

# ============ 3. 更新 cost 项 ============
if 'cost' not in embed:
    sys.exit('✗ _EMBED_SRC 里没有 cost 项')
old_fname = embed['cost'][0]
embed['cost'] = ('account_v2.8.2.py', b64)
print('cost：%s  →  account_v2.8.2.py' % old_fname)

# ============ 4. 重新生成 _EMBED_SRC 段的源码 ============
def fmt_b64(s, indent='      '):
    """base64 每 72 字符一行，相邻字符串自动拼接（Python 隐式拼接语法）。"""
    if not s:
        return "''"
    chunks = [s[i:i + 72] for i in range(0, len(s), 72)]
    return '\n'.join("%s'%s'" % (indent, ch) for ch in chunks)

new_block = ['_EMBED_SRC = {\n']
for k in embed.keys():                    # 保留原顺序（dict 有序）
    fname, data = embed[k]
    new_block.append("    '%s': ('%s',\n" % (k, fname))
    new_block.append(fmt_b64(data) + '),\n')
new_block.append('}\n')

# ============ 5. 拼接并替换 ============
new_src = ''.join(lines[:start]) + ''.join(new_block) + ''.join(lines[end + 1:])

# 顺带把 TOOLS 里 cost 的文件名和版本号一起改
new_src = new_src.replace("'account_v2.8.1.py'", "'account_v2.8.2.py'")
new_src = new_src.replace("APP_VERSION = 'v2.3.1'", "APP_VERSION = 'v2.3.2'")
new_src = new_src.replace(
    "APP_ID = 'pylontech.rd.toolbox.v231'",
    "APP_ID = 'pylontech.rd.toolbox.v232'")
new_src = new_src.replace("（单文件整合版） v2.3.1", "（单文件整合版） v2.3.2")

# ============ 6. 备份 + 写回 ============
bak = TOOLBOX + '.bak'
shutil.copy2(TOOLBOX, bak)
with open(TOOLBOX, 'w', encoding='utf-8') as f:
    f.write(new_src)

print('✓ 已替换：%s' % TOOLBOX)
print('  原文件已备份为：%s' % bak)

# ============ 7. 语法自检 ============
try:
    with open(TOOLBOX, 'r', encoding='utf-8') as f:
        ast.parse(f.read())
    print('✓ 语法检查通过')
except SyntaxError as e:
    print('✗ 语法错误：%s' % e)
    print('  请用 %s 覆盖回原文件' % bak)
    sys.exit(1)

print()
print('下一步：直接跑 python 研发工具箱.py 验证。')
input('按回车关闭...')