# -*- coding: utf-8 -*-
"""一键回归：依次跑「边界用例 + 真实数据(默认留空) + 独立校验 + 真实数据(带价格) + 校验 + 界面冒烟」，
只打印结论行。（本机 Git Bash 缺 grep/tail，所以用 Python 过滤，不写 shell 管道）
用法：python run_all_v1.0.py
"""
import hashlib
import os
import subprocess
import sys


def sha256(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(1 << 20), b''):
            h.update(chunk)
    return h.hexdigest()

HERE = os.path.dirname(os.path.abspath(__file__))
PY = r'D:\calculator_python\pythonProject1\.venv\Scripts\python.exe'
SRC = r'D:\工作\成本核算\NE3S-B-I核算\260904-NE3S-I&NE3S-B\NE3S-I V1整机PCBA-BOM\BOM导出-2PCBA01-20267 (4).xlsx'
# ⚠️ 两个口径的输出都落在本脚本的测试目录里，**不要写进源文件所在的工作目录**：
#    CLI 模式下程序会直接覆盖同名结果文件（去重只对同一批次内生效），
#    跑一次回归就把用户工作目录里的结果文件改掉了。
DST = os.path.join(HERE, 'out_blank', 'BOM导出-2PCBA01-20267 (4)-展开.xlsx')
DST_P = os.path.join(HERE, 'out_price_mode', 'BOM导出-2PCBA01-20267 (4)-展开.xlsx')
PROG = r'D:\calculator_python\pythonProject1\bom_flatten_v1.0.py'

for _p in (DST, DST_P):
    os.makedirs(os.path.dirname(_p), exist_ok=True)
    if os.path.isfile(_p):
        os.remove(_p)

# 「源文件一个字节都没动」这个保证，靠跑前跑后的 SHA256 比对来证明
# （校验脚本里没法断言，它只能看跑完之后的状态）
_src_hash_before = sha256(SRC)
_src_mtime_before = os.path.getmtime(SRC)

STEPS = [
    ("① 边界用例（模拟 BOM，3 种口径）", [PY, os.path.join(HERE, 'test_edge_cases.py')]),
    ("② 真实数据转换（默认：价格两列留空）",
     [PY, PROG, SRC, '-o', os.path.dirname(DST)]),
    ("③ 独立校验（重读两文件逐格比对 · 留空口径）",
     [PY, os.path.join(HERE, 'verify_flatten.py'), SRC, DST, 'blank']),
    ("④ 真实数据转换（--price：搬运原表价格）", [PY, PROG, SRC, '-o', os.path.dirname(DST_P), '--price']),
    ("⑤ 独立校验（搬运价格口径）",
     [PY, os.path.join(HERE, 'verify_flatten.py'), SRC, DST_P, 'price']),
    ("⑥ 界面冒烟（多选批量 + 真跑 mainloop + 截图）", [PY, os.path.join(HERE, 'gui_smoke.py')]),
]

KEY = ('通过', '不符', '完成', '已保存', '裁切', '状态栏', '弹窗序列', '输出文件', '失败', '错误',
       '合计', '源清单', '结果表', '含税单价', 'Traceback', 'Error')

results = []
for name, cmd in STEPS:
    print("=" * 78)
    print(name)
    print("=" * 78)
    r = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
    for line in (r.stdout or '').splitlines():
        if any(k in line for k in KEY):
            print("   " + line.strip())
    if r.returncode != 0:
        for line in (r.stderr or '').splitlines()[-6:]:
            print("   [stderr] " + line.strip())
    results.append((name, r.returncode))
    print()

print("=" * 78)
print("源文件保护（SHA256 跑前 vs 跑后）")
print("=" * 78)
_h_after = sha256(SRC)
_same = _h_after == _src_hash_before
print("  %s" % SRC)
print("  跑前 %s" % _src_hash_before[:32])
print("  跑后 %s" % _h_after[:32])
print("  修改时间未变: %s" % (os.path.getmtime(SRC) == _src_mtime_before))
print("  源文件未被改动: %s" % ("是 ✔" if _same else "否 ✘ ！！"))

print()
print("=" * 78)
print("汇总")
print("=" * 78)
bad = 0
for name, code in results:
    print("  %-40s %s" % (name, "OK(0)" if code == 0 else "失败(%d)" % code))
    bad += 1 if code else 0
if not _same:
    print("  %-40s %s" % ("源文件保护（SHA256 跑前后一致）", "失败(1)"))
    bad += 1
print("\n全部通过" if not bad else "\n有 %d 步失败" % bad)
sys.exit(1 if bad else 0)
