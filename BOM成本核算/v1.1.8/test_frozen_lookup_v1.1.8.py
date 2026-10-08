# -*- coding: utf-8 -*-
"""验证「打包成 exe、换台电脑」时品类字典能不能找到。

冻结后 BASE_DIR / RESOURCE_DIR 是**导入期**算出来的常量，所以必须在导入模块之前
就把 sys.frozen / sys._MEIPASS / sys.executable 摆好 —— 本脚本用子进程做这件事。

为了真实模拟「另一台电脑」，子进程里会把本机特有的字典位置屏蔽掉
（D:\\工作\\...\\_品类映射 与 桌面那两份真实存在的），否则本机永远能命中它们，
测不出「换电脑」的情形。

优先级（外部可维护的在前，包内只做最后兜底）：
    config 指定 > 程序同目录 > D:\\工作\\...\\_品类映射 > 桌面 > 程序同目录\\_品类映射 > 包内 _MEIPASS

断言：
  1. BASE_DIR/_MEIPASS 拆分正确
  2. 干净电脑上，只靠包内副本也能命中（换电脑零配置）
  3. exe 旁边放一份时优先用外面那份（换字典不用重新打包）
  4. 包内副本只做兜底，不抢外部维护的那份
  5. 全都没有时判定「找不到」并给出可读清单
  6. config 指定优先级最高
  7. 实际使用的字典路径会被记下来，并写进总览口径说明②
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile

SRC = r"D:\calculator_python\pythonProject1\account_v1.1.8.py"
REAL_DICT = r"D:\工作\成本核算-脚本版\_品类映射\品类映射-成本口径.xlsx"
DICT_NAME = "品类映射-成本口径.xlsx"

RUNNER = r'''
# -*- coding: utf-8 -*-
import sys, os, json, importlib.util
exe_dir, meipass, block_json = sys.argv[1], sys.argv[2], sys.argv[3]
sys.frozen = True
sys._MEIPASS = meipass
sys.executable = os.path.join(exe_dir, "成本核算v1.1.8.exe")

spec = importlib.util.spec_from_file_location("acct117", r"%s")
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)

# 屏蔽本机特有的字典位置，模拟「另一台电脑」
block = {os.path.normcase(os.path.normpath(b)) for b in json.loads(block_json)}
_real = os.path.exists
def fake_exists(p):
    try:
        if os.path.normcase(os.path.normpath(str(p))) in block:
            return False
    except Exception:
        pass
    return _real(p)
os.path.exists = fake_exists

d = m.load_category_dict(use_cache=False)
print(json.dumps({
    "BASE_DIR": m.BASE_DIR,
    "RESOURCE_DIR": m.RESOURCE_DIR,
    "candidates": m.category_dict_candidates(),
    "hit": m.find_category_dict(),
    "n_codes": len(d),
    "used_path": m._CATEGORY_DICT_USED_PATH,
}, ensure_ascii=False))
''' % SRC

passed, fail = [0], []


def check(cond, msg):
    if cond:
        passed[0] += 1
        print(f"    [OK] {msg}")
    else:
        fail.append(msg)
        print(f"    [XX] {msg}")


def rm(p):
    if os.path.exists(p):
        os.remove(p)


def run(exe_dir, meipass, block):
    r = subprocess.run([sys.executable, "-c", RUNNER, exe_dir, meipass, json.dumps(block)],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0:
        print(r.stdout[-3000:], r.stderr[-3000:])
        raise SystemExit(f"子进程失败 rc={r.returncode}")
    return json.loads(r.stdout.strip().splitlines()[-1])


# 找出本机残留的、需要在「另一台电脑」场景里屏蔽的字典路径
_probe = subprocess.run([sys.executable, "-c",
                         "import importlib.util,json,sys;"
                         "s=importlib.util.spec_from_file_location('m', r'%s');"
                         "m=importlib.util.module_from_spec(s);s.loader.exec_module(m);"
                         "print(json.dumps([p for p in m.category_dict_candidates() if __import__('os').path.exists(p)],ensure_ascii=False))"
                         % SRC],
                        capture_output=True, text=True, encoding="utf-8")
LOCAL_EXISTING = json.loads(_probe.stdout.strip())

# 包内副本就是 REAL_DICT 的一份拷贝，条目数应当与它一致。
# **不要写死数字** —— 字典是随成本口径演进的业务数据（v1.1.8 从 106 条校准到 136 条），
# 写死一次就过期一次。这里直接用产品自己的加载器问一遍。
_n = subprocess.run([sys.executable, "-c",
                     "import importlib.util;"
                     "s=importlib.util.spec_from_file_location('m', r'%s');"
                     "m=importlib.util.module_from_spec(s);s.loader.exec_module(m);"
                     "print(len(m.load_category_dict(use_cache=False)))" % SRC],
                    capture_output=True, text=True, encoding="utf-8")
N_DICT = int(_n.stdout.strip())
print(f"    本机字典条目数（即包内副本应有的条数）= {N_DICT}")

tmp = tempfile.mkdtemp(prefix="frozen_sim_")
exe_dir = os.path.join(tmp, "另一台电脑", "成本核算")
meipass = os.path.join(tmp, "_MEI解压目录")
os.makedirs(exe_dir)
os.makedirs(meipass)

print("=" * 96)
print("模拟「另一台电脑」：屏蔽本机特有的字典位置")
for p in LOCAL_EXISTING:
    print(f"    屏蔽 {p}")
print("=" * 96)

print()
print("=" * 96)
print("场景 1：字典只在包内（--add-data 打进去）——  干净电脑零配置可用")
print("=" * 96)
shutil.copyfile(REAL_DICT, os.path.join(meipass, DICT_NAME))
res = run(exe_dir, meipass, LOCAL_EXISTING)
print(f"    BASE_DIR     = {res['BASE_DIR']}")
print(f"    RESOURCE_DIR = {res['RESOURCE_DIR']}")
for i, c in enumerate(res["candidates"], 1):
    print(f"      {i}. {'✔' if os.path.exists(c) else ' '} {c}")
check(res["BASE_DIR"] == exe_dir, "BASE_DIR 落在 exe 目录（不是 _MEIPASS）")
check(res["RESOURCE_DIR"] == meipass, "RESOURCE_DIR = sys._MEIPASS")
check(res["hit"] == os.path.join(meipass, DICT_NAME), "只靠包内副本就命中了 ✅ 换电脑可用")
check(res["n_codes"] == N_DICT, f"读到 {N_DICT} 条品类映射（实得 {res['n_codes']}）")
check(res["used_path"] == os.path.join(meipass, DICT_NAME), "实际使用路径已记录")

print()
print("=" * 96)
print("场景 2：exe 旁边也放一份 —— 优先用外面这份（换字典免打包）")
print("=" * 96)
shutil.copyfile(REAL_DICT, os.path.join(exe_dir, DICT_NAME))
res = run(exe_dir, meipass, LOCAL_EXISTING)
print(f"    命中 = {res['hit']}")
check(res["hit"] == os.path.join(exe_dir, DICT_NAME), "优先命中 exe 同目录那份")
check(res["candidates"].index(os.path.join(exe_dir, DICT_NAME))
      < res["candidates"].index(os.path.join(meipass, DICT_NAME)),
      "候选顺序：程序同目录 排在 包内资源 之前")

print()
print("=" * 96)
print("场景 3：模拟用户长期维护的位置（D:\\工作\\...）也有字典 —— 不能被包内副本抢走")
print("=" * 96)
maintained = r"D:\工作\成本核算-脚本版\_品类映射\%s" % DICT_NAME
if os.path.exists(maintained):
    rm(os.path.join(exe_dir, DICT_NAME))          # 先撤掉 exe 同目录那份，单独比「外部 vs 包内」
    res_keep = run(exe_dir, meipass, [])          # 不屏蔽，还原本机真实情况
    print(f"    命中 = {res_keep['hit']}")
    check(res_keep["hit"] == maintained,
          "本机（外部字典存在）时用外部那份，包内副本没抢")
    check(res_keep["candidates"].index(maintained)
          < res_keep["candidates"].index(os.path.join(meipass, DICT_NAME)),
          "候选顺序：D:\\工作\\... 排在 包内资源 之前")
else:
    print("    （本机没有 D:\\工作\\... 那份，跳过）")

print()
print("=" * 96)
print("场景 4：全都没有 —— 判定找不到，并列出查过的地方")
print("=" * 96)
rm(os.path.join(exe_dir, DICT_NAME))
rm(os.path.join(meipass, DICT_NAME))
res = run(exe_dir, meipass, LOCAL_EXISTING)
check(res["hit"] is None, "正确判定为「找不到」")
check(len(res["candidates"]) >= 5, f"候选清单 {len(res['candidates'])} 条（>=5）")
check(res["n_codes"] == 0, "字典缺失时返回空映射，不抛异常")
check(res["used_path"] is None, "字典缺失时不记录使用路径")

print()
print("=" * 96)
print("场景 5：config 里指定 category_dict_path —— 优先级最高")
print("=" * 96)
custom = os.path.join(tmp, "自定义目录", DICT_NAME)
os.makedirs(os.path.dirname(custom))
shutil.copyfile(REAL_DICT, custom)
shutil.copyfile(REAL_DICT, os.path.join(exe_dir, DICT_NAME))     # 同目录也放一份，看谁赢
cfg = os.path.join(exe_dir, "cleaner_config.json")
with open(cfg, "w", encoding="utf-8") as f:
    f.write('{"category_dict_path": "%s"}' % custom.replace("\\", "\\\\"))
res = run(exe_dir, meipass, LOCAL_EXISTING)
print(f"    命中 = {res['hit']}")
check(res["hit"] == custom, "config 指定路径优先级最高，压过 exe 同目录")
os.remove(cfg)

shutil.rmtree(tmp, ignore_errors=True)

print()
print("=" * 96)
print(f"通过 {passed[0]} 项，失败 {len(fail)} 项")
for f_ in fail:
    print("   [XX]", f_)
print("结果: " + ("全部通过" if not fail else "存在失败"))
sys.exit(0 if not fail else 1)
