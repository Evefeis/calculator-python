# -*- coding: utf-8 -*-
"""把导出表的黑框色从 6 位 "000000" 改成 8 位 "FF000000"（v2.3.7）。

为什么：
  openpyxl 的 Side(color=...) 只接受 8 位 ARGB；给 6 位它会在**前面补 "00"**：
      '000000' -> '00000000'   ← alpha=00（全透明），第三方渲染器可能当没边框
      'D1D5DB' -> '00D1D5DB'
  实测（见下），要「不透明黑」必须显式写 'FF000000'。
  上一版 patch_rd_export_v237.py 写的是 6 位，产出的 xlsx 里回读是 00000000，
  这里补正 to 'FF000000'（两条导出路径 + 重新内嵌 po）。

实测记录：
  入参 000000   -> color.rgb=00000000
  入参 FF000000 -> color.rgb=FF000000
  入参 D1D5DB   -> color.rgb=00D1D5DB

用法：<venv-python> fix_border_argb_v237.py
"""
import ast
import base64
import hashlib
import io
import os
import sys
import zlib

HERE = os.path.dirname(os.path.abspath(__file__))
PO_SRC = os.path.join(HERE, '工具源码', 'everyweek_RD_PO.py')
TOOLBOX = os.path.join(HERE, '研发工具箱v2.3.7.py')


def read_raw(path):
    with open(path, 'rb') as f:
        return f.read()


def to_lf(b):
    return b.replace(b'\r\n', b'\n')


def read_lf(path):
    with io.open(path, 'r', encoding='utf-8', newline='') as f:
        return f.read().replace('\r\n', '\n')


def write_crlf(path, text):
    with io.open(path, 'w', encoding='utf-8', newline='') as f:
        f.write(text.replace('\r\n', '\n').replace('\n', '\r\n'))


# ─────────────────────────────────────────────── 1. po 源码：黑框色补 alpha
po_before = read_lf(PO_SRC)
PO_OLD = '    border_color = "000000"'
PO_NEW = ('    #   ★ 必须写 8 位 ARGB：openpyxl 对 6 位色值会在前面补 "00"，\n'
          '    #   "000000" 会变成 "00000000"（alpha=00），部分渲染器当没边框。\n'
          '    border_color = "FF000000"')
if po_before.count(PO_OLD) != 1:
    sys.exit('✗ po 源码里没找到唯一的 border_color 锚点（count=%d）'
             % po_before.count(PO_OLD))

po_after = po_before.replace(PO_OLD, PO_NEW, 1)
ast.parse(po_after)
with io.open(PO_SRC, 'w', encoding='utf-8', newline='') as f:
    f.write(po_after.replace('\r\n', '\n').replace('\n', '\r\n'))
print('已改写 %s（border_color -> FF000000）' % PO_SRC)

# ─────────────────────────────────────────────── 2. 重新内嵌 po
po_lf = read_lf(PO_SRC)
po_b64 = base64.b64encode(zlib.compress(po_lf.encode('utf-8'))).decode('ascii')

t = read_lf(TOOLBOX)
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
    sys.exit('✗ 没找到 _EMBED_SRC')

embed = ast.literal_eval(embed_node.value)
embed['po'] = (embed['po'][0], po_b64)


def fmt_b64(s, indent='      '):
    return '\n'.join("%s'%s'" % (indent, s[i:i + 72])
                     for i in range(0, len(s), 72))


lines = t.splitlines(keepends=True)
start, end = embed_node.lineno - 1, embed_node.end_lineno - 1
block = ['_EMBED_SRC = {\n']
for k in embed.keys():
    fname, data = embed[k]
    block.append("    '%s': ('%s',\n" % (k, fname))
    block.append(fmt_b64(data) + '),\n')
block.append('}\n')
t = ''.join(lines[:start]) + ''.join(block) + ''.join(lines[end + 1:])

# ─────────────────────────────────────────────── 3. 外壳：拆分导出黑框色补 alpha
TB_OLD = "    thin = Side(style='thin', color='000000')"
TB_NEW = ("    #   ★ 8 位 ARGB：6 位会被 openpyxl 补成 \"00xxxxxx\"（alpha=00）。\n"
          "    thin = Side(style='thin', color='FF000000')")
if t.count(TB_OLD) != 1:
    sys.exit('✗ 外壳里没找到唯一的 export_by_supplier 边框锚点（count=%d）'
             % t.count(TB_OLD))
t = t.replace(TB_OLD, TB_NEW, 1)
ast.parse(t)
write_crlf(TOOLBOX, t)
print('已改写 %s（export_by_supplier -> FF000000）' % TOOLBOX)

# ─────────────────────────────────────────────── 4. 自检
tb_raw = read_raw(TOOLBOX)
t2 = read_lf(TOOLBOX)
tree2 = ast.parse(t2)
embed2 = None
for node in tree2.body:
    if isinstance(node, ast.Assign):
        for tgt in node.targets:
            if isinstance(tgt, ast.Name) and tgt.id == '_EMBED_SRC':
                embed2 = ast.literal_eval(node.value)
emb_po = zlib.decompress(base64.b64decode(embed2['po'][1]))
po_disk = read_raw(PO_SRC)
po_txt = emb_po.decode('utf-8')

checks = [
    ('内嵌 po 与磁盘（LF 视图）逐字符一致',
     emb_po.decode('utf-8') == po_lf),
    ('内嵌 po 与磁盘归一化后一致', to_lf(emb_po) == to_lf(po_disk)),
    ('内嵌 po 全 LF', emb_po.count(b'\r\n') == 0),
    ('po 源码 border_color = "FF000000" 且唯一',
     po_lf.count('border_color = "FF000000"') == 1
     and 'border_color = "000000"' not in po_lf),
    ('外壳 thin 用 FF000000 且唯一',
     t2.count("color='FF000000'") == 1 and "color='000000'" not in t2),
    ('全仓库不再出现 6 位黑边写法（000000" / 000000\'）',
     'color="000000"' not in po_lf and 'color=\'000000\'' not in t2),
    ('po 仍含「交期」列', 'df["交期"] = ""' in po_txt),
]
print()
print('  ── 自检 ──')
n_bad = 0
for lab, ok in checks:
    print('  [%s] %s' % ('PASS' if ok else 'FAIL', lab))
    n_bad += (not ok)

print()
print('  po 源码：%d 行(CRLF计) / %d B / CRLF=%d / md5=%s'
      % (po_disk.count(b'\n'), len(po_disk), po_disk.count(b'\r\n'),
         hashlib.md5(po_disk).hexdigest()))
print('  工具箱 ：%d 行(CRLF计) / %d B / CRLF=%d / md5=%s'
      % (tb_raw.count(b'\n'), len(tb_raw), tb_raw.count(b'\r\n'),
         hashlib.md5(tb_raw).hexdigest()))
print()
print('结论：%s' % ('★ 全部通过' if not n_bad else '有 %d 项失败' % n_bad))
sys.exit(0 if not n_bad else 1)
