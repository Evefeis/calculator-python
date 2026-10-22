# -*- coding: utf-8 -*-
"""单点试跑：源码直调 process_excel_auto，用来隔离「某组处理选项是否卡住」。

用法：
    python try_lowest.py                       # 默认口径
    python try_lowest.py --keep-all
    python try_lowest.py --keep-lowest          # ← 怀疑这条会卡
    python try_lowest.py --summary
"""

import argparse
import json
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(ROOT, "engine"))

CFG = r"D:/calculator_python/pythonProject1/cleaner_config.json"
SRC = r"D:\工作\成本核算-脚本版\原始数据\260901-2PCBA01-20243.xlsx"

ap = argparse.ArgumentParser()
ap.add_argument("--keep-all", action="store_true")
ap.add_argument("--keep-lowest", action="store_true")
ap.add_argument("--summary", action="store_true")
ap.add_argument("--file", default=SRC)
ap.add_argument("--sheet", default="默认文档")
args = ap.parse_args()

cfg = json.load(open(CFG, encoding="utf-8"))
out = os.path.join(HERE, "out", "diag", "try.xlsx")
os.makedirs(os.path.dirname(out), exist_ok=True)

from loader import load_module

t0 = time.time()
m = load_module("wb_cost_try", "account_v2.9.3.py")
print(f"[{time.time() - t0:.1f}s] 模块加载完成", flush=True)

t0 = time.time()
multi = m.load_multi_price_dicts(cfg["price_db_list"], usd_rate=7.2)
print(f"[{time.time() - t0:.1f}s] 参考库 {len(multi)} 份", flush=True)

m._LOG_CALLBACK["fn"] = lambda msg: print("   " + str(msg), flush=True)
t0 = time.time()
m.process_excel_auto(args.file, out, [args.sheet], multi, {},
                     args.keep_all, args.keep_lowest, args.summary)
print(f"[{time.time() - t0:.1f}s] 完成 → {out}", flush=True)
