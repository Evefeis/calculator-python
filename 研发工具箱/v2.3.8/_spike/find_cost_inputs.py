# -*- coding: utf-8 -*-
"""找成本核算可用的真实输入：BOM 源表 + 价格参考库。"""
import json
import os

CFG = r"D:/calculator_python/pythonProject1/cleaner_config.json"
d = json.load(open(CFG, encoding="utf-8"))
for k, v in d.items():
    if isinstance(v, list):
        print(f"{k} → {len(v)} 项")
        for it in v:
            pp = it.get("path") if isinstance(it, dict) else it
            mark = "存在" if pp and os.path.exists(pp) else "✗不存在"
            extra = ""
            if isinstance(it, dict):
                extra = f"  code_col={it.get('code_col')} price_col={it.get('price_col')}"
            print(f"    {mark}  {pp}{extra}")
    else:
        ok = ""
        if isinstance(v, str) and (":\\" in v or ":/" in v):
            ok = "  存在" if os.path.exists(v) else "  ✗不存在"
        print(f"{k} = {v}{ok}")

print("\n=== 目录探测 ===")
for p in [
    r"D:\工作\成本核算-脚本版\原始数据",
    r"D:\工作\成本核算-脚本版\核算后数据",
    r"D:\工作\成本核算-脚本版\_品类映射",
    r"D:\工作\采购请购单",
]:
    if os.path.exists(p):
        try:
            items = sorted(os.listdir(p))[:8]
        except Exception as e:
            items = [f"<{e}>"]
        print(f"存在  {p}  ({len(os.listdir(p))} 项)")
        for it in items:
            print(f"      {it}")
    else:
        print(f"✗不存在  {p}")
