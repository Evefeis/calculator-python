# -*- coding: utf-8 -*-
"""研发订单导出改版（外壳版本号仍是 v2.3.7）。

用户诉求（2026-10-12，看导出的 Excel 表提的）：
  ① 「同时加黑框」  —— 导出表原来是浅灰边框 #D1D5DB，打印/截图偏淡 → 改**黑色**细线。
  ② 「最后加一列『交期』」—— 表尾补一列空白「交期」，导出后人工填。
  ③ 顺手回退上一版给「供应商多选下拉」加的黑色边框（用户澄清：黑框是指导出的
     Excel 表，不是界面上的下拉框）。

为什么要动这么多地方：
  · 表头/列 来自内嵌的 everyweek_RD_PO.py → clean_table()（两条导出都吃它）
  · 合并总表的边框来自 everyweek_RD_PO.format_worksheet()
  · 按供应商拆分文件的边框是**外壳自己的** export_by_supplier()（不吃 format_worksheet）
  · 工具箱默认 preload/内联运行，改「工具源码」目录里的 .py **不生效**，
    必须重新内嵌到 _EMBED_SRC['po'] 里。

用法：<venv-python> patch_rd_export_v237.py

⚠ 一次性脚本：所有锚点都做「命中数必须为 1」的前置断言，改过之后再跑会在断言处
   安全退出（提示 count=0，不写任何文件），不会把文件改坏。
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

for p in (PO_SRC, TOOLBOX):
    if not os.path.exists(p):
        sys.exit('✗ 找不到 %s' % p)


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


# ════════════════════════════════════════════════════════════ 1. 改 po 工具源码
po_before = read_lf(PO_SRC)

PO_EDITS = [
    ('po 边框色 D1D5DB -> 黑',
     '''    thin_border = Border(
        left=Side(style="thin", color="D1D5DB"),
        right=Side(style="thin", color="D1D5DB"),
        top=Side(style="thin", color="D1D5DB"),
        bottom=Side(style="thin", color="D1D5DB"),
    )''',
     '''    # 【v2.3.7 追加】表格边框改成**黑色**（原来是跟表头底色配套的浅灰 #D1D5DB，
    #   打印 / 截图都偏淡）。要调深浅只改这一个常量。
    border_color = "000000"
    thin_border = Border(
        left=Side(style="thin", color=border_color),
        right=Side(style="thin", color=border_color),
        top=Side(style="thin", color=border_color),
        bottom=Side(style="thin", color=border_color),
    )'''),

    ('po 表尾补空白「交期」列',
     '''    elif table_type in ["合肥", "合肥委外"]:
        df = move_column_between(df, "实体扩展字段.公共段9(备注)", "需求人", "要求交货日期")

    return df''',
     '''    elif table_type in ["合肥", "合肥委外"]:
        df = move_column_between(df, "实体扩展字段.公共段9(备注)", "需求人", "要求交货日期")

    # 【v2.3.7 追加】表尾补一列**空白**「交期」，导出后人工填。
    #   为什么留空：表里的「要求交货日期 / 需求时间」是我们自己提的要求日期，
    #   不等于供应商给的实际交期，自动带过去会被误读成已确认的交期。
    #   为什么放最后一步：format_all_dates 已跑完 —— 它按列名含「日/时间/期」判断
    #   要不要格式化成日期，「交期」带个「期」字，早放进去只会白跑一遍。
    if "交期" not in df.columns:
        df = df.copy()
        df["交期"] = ""
    return df'''),
]

bad = [(lab, po_before.count(old)) for lab, old, _ in PO_EDITS
       if po_before.count(old) != 1]
if bad:
    print('[FAIL] po 源码锚点命中数不为 1，未写任何文件：')
    for lab, n in bad:
        print('   count=%d  %s' % (n, lab))
    sys.exit(1)

po_after = po_before
for _lab, old, new in PO_EDITS:
    po_after = po_after.replace(old, new, 1)

try:
    ast.parse(po_after)
except SyntaxError as e:
    sys.exit('✗ po 源码改后语法错误：%s' % e)

with io.open(PO_SRC, 'w', encoding='utf-8', newline='') as f:
    f.write(po_after.replace('\r\n', '\n').replace('\n', '\r\n'))

po_raw = read_raw(PO_SRC)
print('已写出 %s' % PO_SRC)
print('   po 源码：%d B / %d 行(CRLF计) / CRLF=%d'
      % (len(po_raw), po_raw.count(b'\n'), po_raw.count(b'\r\n')))

# ════════════════════════════════════════════════════════════ 2. 重新内嵌 po
po_lf = read_lf(PO_SRC)
po_b64 = base64.b64encode(zlib.compress(po_lf.encode('utf-8'))).decode('ascii')
print('\npo 内嵌 base64：%d 字符（%.1f KB）' % (len(po_b64), len(po_b64) / 1024.0))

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
    sys.exit('✗ 没找到 _EMBED_SRC 定义')

embed = ast.literal_eval(embed_node.value)
print('原有 key：%s' % list(embed.keys()))
if 'po' not in embed:
    sys.exit('✗ _EMBED_SRC 里没有 po 项')
print('po：%s（只换内容，标签不变）' % embed['po'][0])
embed['po'] = (embed['po'][0], po_b64)


def fmt_b64(s, indent='      '):
    if not s:
        return "''"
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
print('已重建 _EMBED_SRC（%d 行 -> %d 行）' % (end - start + 1, len(block)))

# ════════════════════════════════════════════════════════════ 3. 改外壳文本
TB_EDITS = [
    ('文档头：工具源码与内嵌的关系',
     '    三个原始 .py 文件本身一个字都没改，仍然留在「工具源码」目录里做备份对照。',
     '    「工具源码」目录里的三个 .py 就是内嵌源码的**来源**，除换行风格外与之逐字一致\n'
     '    （磁盘 CRLF / 内嵌 LF），可互相核对；改了来源必须重新内嵌（见 patch_*.py）。'),

    ('v2.3.7 修正段末尾那句「一个字节都没动」',
     '    · 外壳版本号不变（仍 v2.3.7），内嵌的三个工具源码一个字节都没动。',
     '    · 外壳版本号不变（仍 v2.3.7）；本次只动外壳自身，内嵌工具源码一个字节都没改。'),

    ('新增 v2.3.7 追加说明段',
     '【打包（PyInstaller）—— 在装有 openpyxl / pandas / pillow 的环境里执行】',
     '''【v2.3.7 追加（研发订单导出表：黑色边框 + 表尾「交期」列）】
    · 导出表边框原来是浅灰 #D1D5DB（跟表头底色配套），打印和截图都偏淡 → 改**黑色**细线。
      两条导出路径都改：合并总表的 format_worksheet()（在 po 源码里）、
      按供应商拆分的 export_by_supplier()（在外壳里，不吃 format_worksheet）。
    · 表尾补一列**空白**的「交期」：列由 everyweek_RD_PO.clean_table() 追加，所以
      合并总表与按供应商拆分文件都会自动带上（拆分导出的列直接取清洗结果）。
      留空是因为「要求交货日期 / 需求时间」是内部要求日期，不等于供应商给的实际交期。
    · 改动落在内嵌的 po 源码里（工具源码/everyweek_RD_PO.py 同步改了并重新内嵌）。
    · 同时回退上一版给「供应商多选下拉」加的黑色边框（黑框是指导出表，不是下拉）。

【打包（PyInstaller）—— 在装有 openpyxl / pandas / pillow 的环境里执行】'''),

    ('回退下拉黑框常量',
     '''# 供应商下拉的边框色：按用户要求用**黑色**（比全局 C_BORDER 的浅灰醒目得多，
# 展开后一眼能看出「这一块是下拉区」）。想换颜色/粗细改这里即可。
C_DDBORDER = '#000000'

''',
     '\n'),

    ('拆分导出边框改黑（外壳侧）',
     "    thin = Side(style='thin', color='D1D5DB')",
     '''    # 【v2.3.7 追加】导出表边框改**黑色**（原来是 #D1D5DB 浅灰，打印偏淡）；
    #   与 everyweek_RD_PO.format_worksheet() 保持一致。
    thin = Side(style='thin', color='000000')'''),
]

bad = [(lab, t.count(old)) for lab, old, _ in TB_EDITS if t.count(old) != 1]
if bad:
    print('\n[FAIL] 工具箱锚点命中数不为 1，未写任何文件：')
    for lab, n in bad:
        print('   count=%d  %s' % (n, lab))
    sys.exit(1)

for _lab, old, new in TB_EDITS:
    t = t.replace(old, new, 1)

n = t.count('highlightbackground=C_DDBORDER')
if n != 2:
    sys.exit('✗ C_DDBORDER 使用处应 2，实际 %d' % n)
t = t.replace('highlightbackground=C_DDBORDER', 'highlightbackground=C_BORDER')

try:
    ast.parse(t)
except SyntaxError as e:
    sys.exit('✗ 工具箱改后语法错误：%s' % e)

write_crlf(TOOLBOX, t)
print('\n已写出 %s' % TOOLBOX)

# ════════════════════════════════════════════════════════════ 4. 自检
tb_raw = read_raw(TOOLBOX)
t2 = read_lf(TOOLBOX)
tree2 = ast.parse(t2)

embed2 = None
for node in tree2.body:
    if isinstance(node, ast.Assign):
        for tgt in node.targets:
            if isinstance(tgt, ast.Name) and tgt.id == '_EMBED_SRC':
                embed2 = ast.literal_eval(node.value)
assert embed2 is not None, '重写后找不到 _EMBED_SRC'

emb_po = zlib.decompress(base64.b64decode(embed2['po'][1]))
po_disk = read_raw(PO_SRC)
same_lf = emb_po.decode('utf-8') == po_lf
same_norm = to_lf(emb_po) == to_lf(po_disk)

checks = [
    ('内嵌 po 与磁盘（LF 视图）逐字符一致', same_lf),
    ('内嵌 po 与磁盘归一化后一致', same_norm),
    ('内嵌 po 全 LF（内嵌契约，CRLF 应为 0）', emb_po.count(b'\r\n') == 0),
    ('po 源码：border_color = "000000" 出现 1 次',
     po_lf.count('border_color = "000000"') == 1),
    ('po 源码：边框代码里不再用 D1D5DB',
     po_lf.count('color="D1D5DB"') == 0),
    ('po 源码：df["交期"] = "" 出现 1 次',
     po_lf.count('df["交期"] = ""') == 1),
    ('内嵌 po 里也含「交期」列追加', 'df["交期"] = ""' in emb_po.decode('utf-8')),
    ('外壳：C_DDBORDER 已清除', 'C_DDBORDER' not in t2),
    ('外壳：下拉边框回到 C_BORDER（5 -> 7 处）',
     t2.count('highlightbackground=C_BORDER') == 7,
     ),
    ('外壳：拆分导出边框改黑',
     "thin = Side(style='thin', color='000000')" in t2),
    ('外壳：文件头仍写 v2.3.7', '研发工具箱（单文件整合版） v2.3.7' in t2),
    ('外壳：APP_VERSION 仍 v2.3.7', "APP_VERSION = 'v2.3.7'" in t2),
    ('外壳：新增说明段已写入', '【v2.3.7 追加（研发订单导出表' in t2),
    ('_EMBED_SRC key 仍是 bom/cost/po', sorted(embed2.keys()) == ['bom', 'cost', 'po']),
]

print()
print('  ── 自检 ──')
n_bad = 0
for lab, ok in checks:
    print('  [%s] %s' % ('PASS' if ok else 'FAIL', lab))
    n_bad += (not ok)

print()
print('  po 源码     ：%d 行(CRLF计) / %d B / CRLF=%d'
      % (po_disk.count(b'\n'), len(po_disk), po_disk.count(b'\r\n')))
print('  工具箱      ：%d 行(CRLF计) / %d B / CRLF=%d / 语法 OK'
      % (tb_raw.count(b'\n'), len(tb_raw), tb_raw.count(b'\r\n')))
print('  po 源码 md5 ：%s' % hashlib.md5(po_disk).hexdigest())
print('  工具箱 md5  ：%s' % hashlib.md5(tb_raw).hexdigest())
print()
print('结论：%s' % ('★ 全部通过' if not n_bad else '有 %d 项失败' % n_bad))
sys.exit(0 if not n_bad else 1)
