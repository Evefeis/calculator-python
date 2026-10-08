# -*- coding: utf-8 -*-
"""把 研发工具箱.py 里内嵌的 BOM 成本核算工具换成 account_v2.8.3。

用法：
  1. 本脚本、研发工具箱.py、account_v2.8.3.py 放同一目录
  2. python switch_to_283.py
  3. 研发工具箱.py 会被更新（旧文件备份为 .bak）
"""
import ast
import base64
import os
import shutil
import sys
import zlib

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLBOX = None
NEW_SRC = None

# ---------- 1. 找工具箱主文件 ----------
for name in ('研发工具箱.py', '研发工具箱v2.3.2.py', '研发工具箱v2.3.1.py',
             '研发工具箱v2.3.py'):
    p = os.path.join(HERE, name)
    if os.path.exists(p):
        TOOLBOX = p
        break
if TOOLBOX is None:
    sys.exit('✗ 没找到 研发工具箱*.py')

# ---------- 2. 找新版工具源码 ----------
for name in ('account_v2.8.3.py', 'account_v2.8.3 (1).py',
             'account_v2.8.3(1).py'):
    p = os.path.join(HERE, name)
    if os.path.exists(p):
        NEW_SRC = p
        break
if NEW_SRC is None:
    sys.exit('✗ 没找到 account_v2.8.3.py')

print('工具箱：%s' % os.path.basename(TOOLBOX))
print('新工具：%s' % os.path.basename(NEW_SRC))

# ---------- 3. 压缩新源码 ----------
with open(NEW_SRC, 'r', encoding='utf-8') as f:
    code = f.read()
b64 = base64.b64encode(zlib.compress(code.encode('utf-8'))).decode('ascii')
print('新 base64 长度：%d 字符（%.1f KB）' % (len(b64), len(b64) / 1024.0))

# ---------- 4. 定位 _EMBED_SRC ----------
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

start = embed_node.lineno - 1
end = embed_node.end_lineno - 1

embed = ast.literal_eval(embed_node.value)
print('原有 key：%s' % list(embed.keys()))

# ---------- 5. 更新 cost 项 ----------
if 'cost' not in embed:
    sys.exit('✗ _EMBED_SRC 里没有 cost 项')
old_fname = embed['cost'][0]
embed['cost'] = ('account_v2.8.3.py', b64)
print('cost：%s  →  account_v2.8.3.py' % old_fname)


# ---------- 6. 重新生成 _EMBED_SRC 段 ----------
def fmt_b64(s, indent='      '):
    """base64 每 72 字符一行，用 Python 隐式字符串拼接。"""
    if not s:
        return "''"
    chunks = [s[i:i + 72] for i in range(0, len(s), 72)]
    return '\n'.join("%s'%s'" % (indent, ch) for ch in chunks)


new_block = ['_EMBED_SRC = {\n']
for k in embed.keys():
    fname, data = embed[k]
    new_block.append("    '%s': ('%s',\n" % (k, fname))
    new_block.append(fmt_b64(data) + '),\n')
new_block.append('}\n')

# ---------- 7. 拼接并替换 ----------
new_src = ''.join(lines[:start]) + ''.join(new_block) + ''.join(lines[end + 1:])

# 文件名引用（兼容 v2.8.1 直接跳到 v2.8.3 的情况）
new_src = new_src.replace("'account_v2.8.2.py'", "'account_v2.8.3.py'")
new_src = new_src.replace("'account_v2.8.1.py'", "'account_v2.8.3.py'")

# 版本号 v2.3.2 → v2.3.3（如果已经是 v2.3.3 则跳过）
new_src = new_src.replace("APP_VERSION = 'v2.3.2'", "APP_VERSION = 'v2.3.3'")
new_src = new_src.replace("APP_VERSION = 'v2.3.1'", "APP_VERSION = 'v2.3.3'")
new_src = new_src.replace(
    "APP_ID = 'pylontech.rd.toolbox.v232'",
    "APP_ID = 'pylontech.rd.toolbox.v233'")
new_src = new_src.replace(
    "APP_ID = 'pylontech.rd.toolbox.v231'",
    "APP_ID = 'pylontech.rd.toolbox.v233'")
new_src = new_src.replace("（单文件整合版） v2.3.2", "（单文件整合版） v2.3.3")
new_src = new_src.replace("（单文件整合版） v2.3.1", "（单文件整合版） v2.3.3")

# ---------- 8. 备份 + 写回 ----------
bak = TOOLBOX + '.bak'
shutil.copy2(TOOLBOX, bak)
with open(TOOLBOX, 'w', encoding='utf-8') as f:
    f.write(new_src)
print('✓ 已替换：%s' % TOOLBOX)
print('  原文件已备份为：%s' % bak)

# ---------- 9. 语法自检 ----------
try:
    with open(TOOLBOX, 'r', encoding='utf-8') as f:
        ast.parse(f.read())
    print('✓ 语法检查通过')
except SyntaxError as e:
    print('✗ 语法错误：%s' % e)
    print('  请用 %s 覆盖回原文件' % bak)
    sys.exit(1)

print()
print('下一步：python 研发工具箱.py 验证。')
try:
    input('按回车关闭...')
except EOFError:
    pass