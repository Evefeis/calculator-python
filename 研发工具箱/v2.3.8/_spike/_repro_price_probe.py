# -*- coding: utf-8 -*-
"""复现成本页「价格参考库探表」失败：为什么 d.sheet / code_col / price_col 全是空。

用法：python _repro_price_probe.py
"""
import os
import sys
import time
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(ROOT, "engine"))

import handlers_cost  # noqa: E402


class Ctx:
    def log(self, msg, level="info"):
        print(f"    [{level}] {msg}")


# 截图里的三个参考库（真实路径）
CASES = [
    (r"D:\工作\采购请购单\PurchaseOrder20261012仪征.xlsx", None),
    (r"D:\工作\采购请购单\PurchaseOrder20261012上海.xlsx", None),
    (r"D:\工作\采购请购单\U8订单价格.xlsx", None),
]

fail = 0
for path, sheet in CASES:
    name = os.path.basename(path)
    print("=" * 70)
    print(f"【{name}】")
    if not os.path.exists(path):
        print("  !! 文件不存在")
        fail += 1
        continue
    t0 = time.time()
    try:
        r = handlers_cost.handle_cost_prices({"path": path, "sheet": sheet}, Ctx())
    except Exception:
        print("  !! 抛异常：")
        traceback.print_exc()
        fail += 1
        continue
    dt = time.time() - t0
    print(f"  耗时 {dt:.2f}s")
    print(f"  sheet        = {r.get('sheet')!r}")
    print(f"  active       = {r.get('active')!r}")
    print(f"  sheets       = {r.get('sheets')}")
    print(f"  auto_code    = {r.get('auto_code')!r}")
    print(f"  auto_price   = {r.get('auto_price')!r}")
    cols = r.get("cols") or []
    print(f"  cols({len(cols)})     = {[(c.get('let'), c.get('label')) for c in cols][:12]}")
    rows = r.get("rows") or []
    print(f"  rows  行数    = {len(rows)}")
    for i, row in enumerate(rows[:6]):
        print(f"      r{i}: {[str(v)[:14] if v is not None else '' for v in row][:9]}")

print("=" * 70)
print(f"汇总：{len(CASES) - fail} 成功 / {fail} 失败")
