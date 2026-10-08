# -*- coding: utf-8 -*-
"""把「研发工具箱」线归档到 D:\\calculator_python\\研发工具箱\\

来源：C:\\Users\\LENOVO\\WorkBuddy\\2026-09-11-15-51-32\\versions\\
      + D:\\calculator_python\\pythonProject1\\研发工具箱v1_5.py（与 v1.5 同源副本）
      + D:\\calculator_python\\BOM成本核算\\v2.9.1\\ 里的工具箱自检报告与截图

规则：
  · 文件夹名 = 工具箱外壳版本号（与 BOM成本核算 归档同约定）
  · 排除 build\\ / __pycache__\\ / .idea\\（PyInstaller 中间件与 IDE 缓存，可重生成）
  · exe 全部保留（用户明确要求）
  · 纯复制，不改动任何源文件
"""
import hashlib
import io
import os
import shutil
import sys

SRC = r'C:\Users\LENOVO\WorkBuddy\2026-09-11-15-51-32\versions'
DST = r'D:\calculator_python\研发工具箱'
PPJ = r'D:\calculator_python\pythonProject1'
BOM = r'D:\calculator_python\BOM成本核算'

EXCLUDE_DIRS = {'build', '__pycache__', '.idea', '__pycache__'}

# ---------------------------------------------------------------- 映射表
# (目标相对目录, [源目录 ...])  —— 目录整体复制
DIR_MAP = [
    ('v1.4',            [SRC + r'\v1.4']),
    ('v1.5',            [SRC + r'\v1.5']),
    ('v1.6',            [SRC + r'\v1.6']),
    ('v1.7',            [SRC + r'\v1.7']),
    ('v1.8',            [SRC + r'\v1.8']),
    ('v1.9',            [SRC + r'\v1.9']),
    ('v2.0',            [SRC + r'\v2.0']),
    ('v2.1',            [SRC + r'\v2.1']),
    ('v2.3',            [SRC + r'\deepseekv1']),
    ('v3.0',            [SRC + r'\deepseekv2废弃']),
    ('_原型_gemini版v1',  [SRC + r'\gemini版v1']),
]

# v2.3.5 工作目录（deepseekv2）里属于 v2.3.5 时代的顶层条目
D2 = SRC + r'\deepseekv2'
V235_FILES = [
    '研发工具箱.py', '研发工具箱.py.bak', '研发工具箱.txt',
    '研发工具箱.spec', '研发工具箱.ico',
    'build.py', 'switch_to_282.py', 'switch_to_283.py', 'switch_to_285.py',
    'toolbox_config.json', 'toolbox_error.log',
    'account_v2.8.2.py', 'account_v2.8.3.py', 'account_v2.8.5.py',
]
V235_DIRS = ['工具源码', 'dist', 'v2.8.2', 'v2.8.3', 'v2.8.5']

# v2.3.6 相关文件
V236_FILES = [
    '研发工具箱v2.3.6.py', 'switch_to_291_toolbox.py',
    'verify_v236.py', 'diff_embed_vs_disk.py', 'probe_startup_ab.py',
]

# 单文件 → 目标（含重命名）
FILE_MAP = [
    (SRC + r'\deepseekv2\selftest_report.txt',
     'v2.3.5/自检报告_v2.3.5_源码模式.txt'),
    (BOM + r'\v2.9.1\selftest_report.txt',
     'v2.3.6/自检报告_v2.3.6_源码模式.txt'),
    (PPJ + r'\研发工具箱v1_5.py',
     '_副本_与v1.5同源的pythonProject1副本/研发工具箱v1_5.py'),
]

# 截图目录
SHOT_MAP = [
    (BOM + r'\v2.9.1\selftest_v235', 'v2.3.5/自检截图'),
    (BOM + r'\v2.9.1\selftest_v236', 'v2.3.6/自检截图'),
]

# ---------------------------------------------------------------- 工具
manifest = []   # (target_rel, src_abs, size, md5)
_errors = []


def md5_of(p):
    h = hashlib.md5()
    with open(p, 'rb') as f:
        for chunk in iter(lambda: f.read(1 << 20), b''):
            h.update(chunk)
    return h.hexdigest()


def copy_file(src, tgt_rel):
    tgt = os.path.join(DST, tgt_rel.replace('/', os.sep))
    os.makedirs(os.path.dirname(tgt), exist_ok=True)
    if os.path.exists(tgt):
        _errors.append('目标已存在，跳过：%s' % tgt_rel)
        return
    shutil.copy2(src, tgt)
    manifest.append((tgt_rel.replace('\\', '/'), src,
                     os.path.getsize(tgt), md5_of(tgt)))


def copy_tree(src_root, tgt_prefix):
    if not os.path.isdir(src_root):
        _errors.append('源目录不存在：%s' % src_root)
        return
    for r, ds, fs in os.walk(src_root):
        ds[:] = [d for d in ds if d not in EXCLUDE_DIRS]
        for f in fs:
            sp = os.path.join(r, f)
            rel = os.path.relpath(sp, src_root).replace(os.sep, '/')
            copy_file(sp, '%s/%s' % (tgt_prefix, rel))


# ---------------------------------------------------------------- 执行
print('=' * 84)
print('研发工具箱线归档  →  %s' % DST)
print('=' * 84)
os.makedirs(DST, exist_ok=True)

for tgt, srcs in DIR_MAP:
    for s in srcs:
        copy_tree(s, tgt)
    print('  [目录] %-20s ← %s' % (tgt, ' + '.join(os.path.basename(x) for x in srcs)))

for f in V235_FILES:
    p = os.path.join(D2, f)
    if os.path.isfile(p):
        copy_file(p, 'v2.3.5/%s' % f)
for d in V235_DIRS:
    copy_tree(os.path.join(D2, d), 'v2.3.5/%s' % d)
print('  [目录] %-20s ← deepseekv2（v2.3.5 时代条目）' % 'v2.3.5')

for f in V236_FILES:
    p = os.path.join(D2, f)
    if os.path.isfile(p):
        copy_file(p, 'v2.3.6/%s' % f)
print('  [目录] %-20s ← deepseekv2（9/28 新增 v2.3.6 条目）' % 'v2.3.6')

for src, rel in FILE_MAP:
    if os.path.isfile(src):
        copy_file(src, rel)
    else:
        _errors.append('找不到：%s' % src)

for src, rel in SHOT_MAP:
    if os.path.isdir(src):
        copy_tree(src, rel)
    else:
        _errors.append('找不到：%s' % src)

print('\n  已复制 %d 个文件' % len(manifest))
if _errors:
    print('  警告 %d 条：' % len(_errors))
    for e in _errors[:20]:
        print('    -', e)

# ---------------------------------------------------------------- 清单
man_path = os.path.join(DST, '_MANIFEST.csv')
with io.open(man_path, 'w', encoding='utf-8-sig', newline='') as f:
    f.write('目标相对路径,源路径,字节,MD5\n')
    for rel, src, sz, md in sorted(manifest):
        f.write('%s,%s,%d,%s\n' % (rel, src, sz, md))
print('  已写 %s' % man_path)

# ---------------------------------------------------------------- 统计
per = {}
for rel, src, sz, md in manifest:
    top = rel.split('/')[0]
    a = per.setdefault(top, [0, 0])
    a[0] += 1
    a[1] += sz

print('\n' + '-' * 84)
print('%-24s %8s %12s' % ('目标文件夹', '文件数', '体积'))
print('-' * 84)
tot_n = tot_b = 0
for k in sorted(per):
    n, b = per[k]
    tot_n += n
    tot_b += b
    print('%-24s %8d %10.1f MB' % (k, n, b / 1048576.0))
print('-' * 84)
print('%-24s %8d %10.1f MB' % ('合计', tot_n, tot_b / 1048576.0))
print('=' * 84)

# 导出统计给后续生成索引用
import json
with io.open(os.path.join(DST, '_stats.tmp.json'), 'w', encoding='utf-8') as f:
    json.dump({'per': per, 'total_n': tot_n, 'total_b':
               tot_b, 'manifest': manifest}, f, ensure_ascii=False)
