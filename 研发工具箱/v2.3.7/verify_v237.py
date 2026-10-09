# -*- coding: utf-8 -*-
"""研发工具箱v2.3.7.py 静态验收（归一化口径）。

为什么单独写这一份：
  磁盘上的 account_v2.9.2.py 是 CRLF（源码交付约定），而工具箱内嵌源码一律 LF
  （内嵌契约）。拿裸字节去比，「行数个 \r」会被算成差异，得到假 False。
  本脚本统一「先 CRLF->LF 归一，再逐字符比」，并把内嵌换行风格作为契约一起断言。

用法：<venv-python> verify_v237.py [工具箱路径]
"""
import ast
import base64
import io
import os
import sys
import zlib

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TOOLBOX = os.path.join(HERE, '研发工具箱v2.3.7.py')
DISK_292 = r'D:\calculator_python\pythonProject1\account_v2.9.2.py'

EXPECT_VER = 'v2.3.7'
EXPECT_ID = 'pylontech.rd.toolbox.v237'
EXPECT_COST_LABEL = 'account_v2.9.2.py'
EXPECT_DOC_ANCHOR = '【v2.3.7 更新（同步成本核算 v2.9.2 + USD 折算）】'

toolbox = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_TOOLBOX


def read_bytes(p):
    with open(p, 'rb') as f:
        return f.read()


def to_lf(b):
    return b.replace(b'\r\n', b'\n')


results = []


def check(label, ok, detail=''):
    results.append((label, bool(ok), detail))
    print('  [%s] %s%s' % ('PASS' if ok else 'FAIL', label,
                           ('   %s' % detail) if detail else ''))


print('=' * 78)
print('研发工具箱v2.3.7.py 静态验收')
print('=' * 78)
print('待验文件：%s' % toolbox)
print('参考源码：%s' % DISK_292)
print('')

raw_tb = read_bytes(toolbox)
tb_text = raw_tb.decode('utf-8', errors='replace')
# ★ 文本类断言一律在 LF 视图上做：源码文件是 CRLF，字面量里写的是 '\n'，
#   不归一就会出现「内容明明在、断言却匹配不到」的假失败（踩过）。
tb_lf = tb_text.replace('\r\n', '\n')

# ---- 1. 语法
print('── 1. 语法与基本结构 ──')
try:
    tree = ast.parse(tb_text)
    check('工具箱源码语法', True)
except SyntaxError as e:
    check('工具箱源码语法', False, str(e))
    sys.exit(1)

# ---- 2. _EMBED_SRC
print('\n── 2. 内嵌源码表 _EMBED_SRC ──')
embed = None
for node in ast.walk(tree):
    if isinstance(node, ast.Assign):
        for t in node.targets:
            if isinstance(t, ast.Name) and t.id == '_EMBED_SRC':
                embed = ast.literal_eval(node.value)
check('_EMBED_SRC 可解析', embed is not None)
keys = sorted(embed.keys())
check('key 集合', keys == ['bom', 'cost', 'po'], 'keys=%s' % keys)

# ---- 3. cost 内嵌 vs 磁盘（归一化）
print('\n── 3. cost 内嵌源码 与 磁盘 v2.9.2 一致性（★ 归一化口径）──')
label_cost, b64_cost = embed['cost']
embed_cost = zlib.decompress(base64.b64decode(b64_cost))
disk_raw = read_bytes(DISK_292)

print('     cost 标签          : %s' % label_cost)
print('     内嵌 字节/CRLF/LF  : %d / %d / %d'
      % (len(embed_cost), embed_cost.count(b'\r\n'),
         embed_cost.count(b'\n') - embed_cost.count(b'\r\n')))
print('     磁盘 字节/CRLF/LF  : %d / %d / %d'
      % (len(disk_raw), disk_raw.count(b'\r\n'),
         disk_raw.count(b'\n') - disk_raw.count(b'\r\n')))

check('cost 标签指向 v2.9.2', label_cost == EXPECT_COST_LABEL, label_cost)
check('内嵌源码为全 LF（内嵌契约）', embed_cost.count(b'\r\n') == 0,
      'CRLF=%d（应为 0）' % embed_cost.count(b'\r\n'))

same_raw = (embed_cost == disk_raw)
same_lf = (to_lf(embed_cost) == to_lf(disk_raw))
print('     裸字节比对        : %s（已知：磁盘 CRLF / 内嵌 LF，差 %d 个 \'\\r\' 字节）'
      % ('一致' if same_raw else '不一致', abs(len(embed_cost) - len(disk_raw))))
check('★ 归一化为 LF 后逐字符一致', same_lf, '' if same_lf else '有差异')

if not same_lf:
    a, b = to_lf(embed_cost), to_lf(disk_raw)
    n = min(len(a), len(b))
    off = next((i for i in range(n) if a[i] != b[i]), n)
    print('     首个差异 @ offset %d（第 %d 行）' % (off, a.count(b'\n', 0, off) + 1))
    print('       embed: %r' % a[max(0, a.rfind(b'\n', 0, off) + 1):off + 120])
    print('       disk : %r' % b[max(0, b.rfind(b'\n', 0, off) + 1):off + 120])

# bom / po 也顺手确认是 LF
print('\n     内嵌换行风格一览：')
style_ok = True
for k in keys:
    fname, b64 = embed[k]
    d = zlib.decompress(base64.b64decode(b64))
    lf = d.count(b'\n') - d.count(b'\r\n')
    print('       %-5s %-26s CRLF=%-5d LF=%d' % (k, fname, d.count(b'\r\n'), lf))
    if d.count(b'\r\n') != 0:
        style_ok = False
check('内嵌 bom/po/cost 全部 LF', style_ok)

# ---- 3b. 内嵌的 cost 里必须真的含 USD 折算
print('\n── 3b. 内嵌 cost 的 USD 折算（本次并入的能力）──')
cost_lf = embed_cost.decode('utf-8', 'replace')
check('内嵌源码含 USD_TAX_FACTOR = 1.3', 'USD_TAX_FACTOR = 1.3' in cost_lf)
check('内嵌源码含 USD_CURRENCY_ALIASES', 'USD_CURRENCY_ALIASES = (' in cost_lf)
check('内嵌源码含折算循环注释「7.5」', '# 7.5 【v2.9.2 并入自 v1.1.8】' in cost_lf)
check('内嵌源码含参考库折算（×汇率 ×USD_TAX_FACTOR）',
      'round(num * usd_rate * USD_TAX_FACTOR, 4)' in cost_lf)
check('内嵌源码参考库折算注释在 parse_price... 内',
      '参考库里的 USD 价：先 ×汇率换成人民币' in cost_lf)
check('内嵌源码仍含 BOM 表只补税口径（不误加汇率）',
      '_p * USD_TAX_FACTOR, price_cell.value' in cost_lf)
check('内嵌源码版本头为 v2.9.2', '"""BOM 成本核算工作台 v2.9.2' in cost_lf)
check('内嵌源码仍保留 v2.9.1 的分析报表', '【总览 sheet】' in cost_lf and 'PCBA' in cost_lf)

# ---- 4. 版本号
print('\n── 4. 版本号 ──')
check('APP_VERSION', ("APP_VERSION = '%s'" % EXPECT_VER) in tb_lf, EXPECT_VER)
check('APP_ID', ("APP_ID = '%s'" % EXPECT_ID) in tb_lf, EXPECT_ID)
check('版本头 docstring', ('研发工具箱（单文件整合版） %s' % EXPECT_VER) in tb_lf)
check('v2.3.7 更新说明段', EXPECT_DOC_ANCHOR in tb_lf)
check('TOOLS 里 cost file 标签', ("'file': '%s'" % EXPECT_COST_LABEL) in tb_lf)
check('旧版本号 v2.3.6 已无残留', "APP_VERSION = 'v2.3.6'" not in tb_lf)
check('旧 cost 标签 v2.9.1 已无残留', 'account_v2.9.1.py' not in tb_lf)

# ---- 5. 启动空白框修复（v2.3.6 引入，v2.3.7 必须原样保留）
print('\n── 5. 启动观感修复（沿用 v2.3.6）──')
check('_reveal 方法定义数 = 1', tb_lf.count('def _reveal(self)') == 1,
      'count=%d' % tb_lf.count('def _reveal(self)'))
check('_reveal() 被调用 = 1', tb_lf.count('self._reveal()') == 1,
      'count=%d' % tb_lf.count('self._reveal()'))
n_wd = tb_lf.count('root.withdraw()')
check('root.withdraw() 入口兜底 = 2（入口 + __init__）', n_wd == 2, 'count=%d' % n_wd)
check('main 入口 withdraw 早于 ToolBoxApp(root)',
      tb_lf.find('root.withdraw()\n        ToolBoxApp(root)') > 0)
check('__init__ 里 _reveal 排在 _build_all 之后',
      0 < tb_lf.find("self._build_all('home')") < tb_lf.find('self._reveal()'))

# ---- 6. 汇总
print('\n' + '=' * 78)
n_pass = sum(1 for _, ok, _ in results if ok)
n_fail = len(results) - n_pass
print('总计 %d 项 / 通过 %d / 失败 %d' % (len(results), n_pass, n_fail))
if n_fail:
    print('失败项：')
    for lab, ok, det in results:
        if not ok:
            print('   - %s  %s' % (lab, det))
print('=' * 78)
print('')
print('结论：%s' % ('★ 通过 —— 内嵌 cost 已换成 v2.9.2（USD 折算在内），'
                     '与磁盘源码在归一化口径下逐字符一致。'
                     if not n_fail else '存在失败项，见上。'))
sys.exit(0 if not n_fail else 1)
