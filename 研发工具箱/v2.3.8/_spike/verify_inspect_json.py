# -*- coding: utf-8 -*-
"""回归：探表回包必须能过 JSON 序列化（含日期列的系统 BOM）。

对应**真实故障**（2026-10-16）：
    成本核算页添加系统 BOM → 探表，前端报
        ! 探表失败 xxx.xlsx：Object of type datetime is not JSON serializable
    调用栈落在 `protocol.py` 的 `json.dumps` 上。

根因：
    `_sheet_payload` / `handle_cost_prices` 把 `raw_rows`（openpyxl 的**原始**单元格值）
    直接回传。系统 BOM 里带「日期」列的，值是 `datetime.datetime` —— 不是 JSON 原生类型，
    序列化时当场抛 TypeError，**整份回包丢掉**。用户只看到一句「探表失败」，
    完全不知道只是一个日期格没转。
    （二供 `handlers_second` 和 RD 预览都各自做了转换，成本页这两处出口漏了。）

本脚本锁住三件事：
    ① 合成样本 —— 造一份「第 38 行有子项类型 + 前 25 行有日期」的系统 BOM，
       不依赖任何本机路径，任何机器上都能跑
    ② **反向断言** —— 用修复前的写法（`json.dumps` 不带 default）跑同一份数据，
       必须抛 TypeError。否则说明样本没覆盖到 bug，这个用例是假绿
    ③ 正向断言 —— 走真实协议层 `Emitter` 能写出去，且日期渲染成 `YYYY-MM-DD`

用法：
    python verify_inspect_json.py            # 合成样本 + 本机真实样本（有就跑）
    python verify_inspect_json.py -v         # 额外打印日期格的渲染值
"""

import argparse
import io
import json
import os
import re
import sys
import tempfile
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
ENGINE = os.path.join(ROOT, "engine")
sys.path.insert(0, ENGINE)

import protocol                     # noqa: E402
import handlers_cost                # noqa: E402

# 本机真实样本 —— 用户实际报错的那批表。
#
# ★ 按目录扫描 + 正则匹配，**不硬编码文件名**：这批文件名里「BOM OF」之间的
#   分隔符不都是普通空格（有的是 U+00A0 不间断空格），硬编码字符串会静默匹配不到，
#   而 `ls` / `grep` 看上去"明明有"。`\s` 在 Unicode 模式下能一并覆盖。
REAL_DIR = r"D:\工作\成本核算"
REAL_RE = re.compile(r"BOM\s+OF", re.I)

PASS, FAIL = [], []


def ok(msg):
    PASS.append(msg)
    print(f"  ✓ {msg}")


def bad(msg):
    FAIL.append(msg)
    print(f"  ✗ {msg}")


class Ctx:
    """最小 ctx：探表只用 log / progress / check_cancel。"""

    def __init__(self):
        self.logs = []

    def log(self, message, level="info"):
        self.logs.append(message)

    def progress(self, pct, message=""):
        pass

    def check_cancel(self, note=""):
        pass


def make_sample(dirpath):
    """造一份「含日期列的系统 BOM」—— 复刻用户实际遇到的表型。

    两个关键点缺一不可：
      · 第 38 行有「子项类型」、第 1 行没有 → 被判成 system BOM（对齐 BOM_CHECK_ROW）
      · 前 25 行里有 datetime 单元格 → 探表回包里带上 datetime（bug 触发点）
    """
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BOM明细"
    ws["A1"] = "下单日期"
    ws["B1"] = "物料编码"
    ws["C1"] = "规格型号"
    for r in range(2, 41):
        ws.cell(row=r, column=1, value=datetime(2024, 5, 29))   # ← 日期格（bug 源头）
        ws.cell(row=r, column=2, value=f"103-0000{r:02d}")
        ws.cell(row=r, column=3, value=f"电容 100uF/{r}")
    ws.cell(row=38, column=4, value="子项类型")                  # ← 系统 BOM 的判据
    path = os.path.join(dirpath, "260825-BOM OF SAMPLE_2PCBA01-00001_20240529.xlsx")
    wb.save(path)
    wb.close()
    return path


def has_raw_nonjson(data):
    """回包里是否还残留非 JSON 原生类型（用于证明样本真的覆盖到了 bug）。"""
    def walk(o):
        if o is None or isinstance(o, (str, bool, int, float)):
            return False
        if isinstance(o, dict):
            return any(walk(v) for v in o.values())
        if isinstance(o, (list, tuple)):
            return any(walk(v) for v in o)
        return True            # datetime / Decimal / 其它对象

    return walk(data)


def raw_payloads(path):
    """拿**未经 jsonable** 的原始探表行 —— 用来复现「修复前」的炸法。

    ★ 这一步是整个用例的关键：修复后 `handle_cost_inspect` 的出口已经转换干净，
    直接对它做裸 json.dumps 必然成功，断言就变成了假绿。只有绕过业务出口、
    取 `_inspect_sheets` 的原始 raw_rows，才代表修复前那条路径。
    """
    m = handlers_cost._mod()
    insp = handlers_cost._inspect_sheets(
        m, path, max_rows=25, bom_check_row=handlers_cost.BOM_CHECK_ROW)
    out = []
    for sn in insp.get("sheet_order") or []:
        info = (insp.get("sheets") or {}).get(sn) or {}
        out.append({"sheet": sn, "rows": info.get("raw_rows") or []})
    return out


def probe(path, verbose=False, expect_bug=False):
    """探一份表并做断言。

    expect_bug=True（只有合成样本）：**强制**要求「修复前那条路径会炸」，
    否则说明样本没覆盖到 bug，用例是假绿 —— 这属于失败。
    expect_bug=False（真实样本）：文件里有没有 datetime 不由我们决定（有的表
    日期列本来就是文本），所以只在**确实发现**非 JSON 值时加一条通过，
    没有就提示一句，**不计成败**。
    """
    name = os.path.basename(path)
    print(f"\n--- {name} ---")
    ctx = Ctx()
    data = handlers_cost.handle_cost_inspect({"path": path}, ctx)

    sheets = data.get("sheets") or []
    if not sheets:
        bad(f"{name}：探表没返回任何 sheet")
        return

    types = set()
    dates = []
    for sh in sheets:
        for row in sh.get("rows") or []:
            for v in row:
                types.add(type(v).__name__)
                if isinstance(v, str) and len(v) == 10 and v[4] == "-" and v[7] == "-":
                    dates.append(v)

    print(f"  返回 {len(sheets)} 个 sheet；回包单元格值类型：{sorted(types)}")

    # ① 反向断言：**修复前**那条路径（原始 raw_rows 直接回传）必须炸
    raws = raw_payloads(path)
    dirty = [r["sheet"] for r in raws if has_raw_nonjson(r["rows"])]
    if dirty:
        try:
            json.dumps(raws, ensure_ascii=False)
            bad(f"{name}：原始行含非 JSON 值，裸 json.dumps 竟然成功了 —— 异常")
        except TypeError as e:
            ok(f"{name}：{len(dirty)} 个 sheet 的原始行含非 JSON 值（{dirty}），"
               f"裸 json.dumps 如期抛错 → 该表确实会被这个 bug 打中")
    elif expect_bug:
        bad(f"{name}：原始行里没有非 JSON 值 —— 样本没覆盖到 bug，用例无效")
    else:
        print(f"  · {name}：该表没有 datetime 格（日期是文本），不触发这个 bug —— 不计成败")

    # ② 正向断言：真实协议层能写出去（不论有没有 datetime，都必须能写）
    buf = io.StringIO()
    emit = protocol.Emitter(stream=buf)
    try:
        emit.done("t1", data)
    except Exception as e:
        bad(f"{name}：协议层写出失败：{e}")
        return
    line = buf.getvalue().strip()
    if not line:
        bad(f"{name}：协议层什么都没写出来")
        return
    ok(f"{name}：协议层写出成功（{len(line)} 字节），前端可解析")

    # ③ 回包里的值必须都是 JSON 原生类型（业务出口已转换，不靠协议层兜底）
    if has_raw_nonjson(data):
        bad(f"{name}：回包里仍有非 JSON 原生类型 —— 业务出口没转干净（只靠兜底）")
    else:
        ok(f"{name}：回包内全部是 JSON 原生类型（业务出口已转换，不依赖兜底）")

    # ④ 日期渲染口径
    if dates:
        sample = sorted(set(dates))[:3]
        ok(f"{name}：日期渲染为 {sample}（不带 00:00:00）")
    else:
        print(f"  · {name}：回包里没有日期值（不影响断言）")

    if verbose:
        for sh in sheets:
            print(f"    [{sh['name']}] bom_type={sh['bom_type']} 列数={len(sh['cols'])}")


def find_real_samples():
    """扫本机真实的「BOM OF ...」表（用户实际报错的那类）。"""
    if not os.path.isdir(REAL_DIR):
        return []
    out = []
    for fn in sorted(os.listdir(REAL_DIR)):
        if REAL_RE.search(fn) and fn.lower().endswith((".xlsx", ".xlsm")) and not fn.startswith("~$"):
            out.append(os.path.join(REAL_DIR, fn))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("-v", "--verbose", action="store_true")
    ap.add_argument("--path", action="append", default=[],
                    help="额外指定样本文件（可重复）")
    args = ap.parse_args()

    print("=" * 68)
    print("探表 JSON 序列化回归（datetime 不能再让整份回包丢掉）")
    print("=" * 68)

    print("\n【合成样本】不依赖本机路径（强制覆盖 bug）")
    tmp = tempfile.mkdtemp(prefix="wb_inspect_")
    try:
        probe(make_sample(tmp), args.verbose, expect_bug=True)
    finally:
        import shutil
        shutil.rmtree(tmp, ignore_errors=True)

    real = list(args.path) if args.path else find_real_samples()
    real = [p for p in real if os.path.exists(p)]
    print(f"\n【本机真实样本】{REAL_DIR}")
    if real:
        for p in real:
            probe(p, args.verbose)
    else:
        print("  · 没有可用的真实样本（跳过，不计入成败）")

    print("\n" + "=" * 68)
    print(f"汇总：{len(PASS)} 通过 / {len(FAIL)} 未通过")
    print("=" * 68)
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
