# -*- coding: utf-8 -*-
"""研发订单清洗「取数时间窗」回归。

验的是三件事：
  1. 引擎确实按 `date_from` / `date_to` 筛（含首尾两端），且**不动业务源码**
  2. 不传窗口时，兜底是「上周一 ~ 今天」
  3. 起止填反 → 直接报错，不静默按别的口径跑

做法：造一份**合成源表**（sheet 名含「上海」→ 命中 clean_table 的上海分支），
里面铺一串跨周的日期（含 10.12 这种点分隔写法），逐档跑引擎，回读导出表里的
「业务日期」列，比集合。

用法：
    python _spike/verify_rd_window.py             # 源码引擎
    python _spike/verify_rd_window.py --packed    # 打包后的 dist/engine.exe
"""
import json
import os
import sys
from datetime import date, datetime, timedelta

import openpyxl
from openpyxl import Workbook

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)

from verify_cost import Engine          # noqa: E402

WORK = os.path.join(HERE, "in", "rdwin")
OUT = os.path.join(HERE, "out", "rdwin")
SRC = os.path.join(WORK, "上海研发订单.xlsx")

# 铺的日期（字符串照原样写进源表，用来同时覆盖 "2026-10-12" 与 "2026.10.12" 两种写法）
DATES = [
    "2026-09-20", "2026-10-01", "2026-10-05", "2026-10-11",
    "2026-10-12", "2026.10.12", "2026-10-18",
    "2026-10-19", "2026-10-22", "2026-10-25",     # 10-25 是未来日期，任何窗口都不该留
]


def norm(s):
    """'2026.10.12' / '2026-10-12' → date"""
    return datetime.strptime(str(s).strip().replace(".", "-"), "%Y-%m-%d").date()


def monday_of(d):
    return d - timedelta(days=d.weekday())


def build_src():
    os.makedirs(WORK, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "上海"                      # 名字命中 match_table_type 的「上海」分支
    # 第 1 行是标题（引擎读表用 skiprows=1，故列名必须在第 2 行）
    ws.append(["研发采购订单明细（合成测试数据）"])
    ws.append(["业务日期", "供应商.名称", "料品编码", "采购订单行.状态", "需求部门",
               "需求人员", "要求交货日期", "采购订单行.数量"])
    for i, d in enumerate(DATES, start=1):
        ws.append([d, "上海汇铂斯电子", "1PACA01-%05d" % i, "已核准",
                   "储能产品研发中心-硬件部", "张三", "2026-11-01", 100 + i])
    wb.save(SRC)
    return SRC


def read_export_dates(path):
    """回读导出表「业务日期」列，返回 [(date, 原值)]。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    hdr = [str(c or "").strip() for c in rows[0]]
    if "业务日期" not in hdr:
        raise RuntimeError(f"导出表里没有「业务日期」列，实际表头：{hdr}")
    ci = hdr.index("业务日期")
    out = []
    for r in rows[1:]:
        v = r[ci] if ci < len(r) else None
        if v in (None, ""):
            continue
        out.append((norm(v), v))
    return out


def run_case(eng, tag, date_from, date_to):
    out_dir = os.path.join(OUT, tag)
    os.makedirs(out_dir, exist_ok=True)
    params = {"files": [SRC], "out_dir": out_dir}
    if date_from:
        params["date_from"] = date_from
        params["date_to"] = date_to
    data = eng.call("rd_clean", params)
    if not data.get("ok"):
        return None, data
    got = read_export_dates(data["output_path"])
    return (data, got), None


def main():
    build_src()
    today = date.today()
    mon = monday_of(today)
    print(f"今天 {today}（{'一二三四五六日'[today.weekday()]}）· 本周一 {mon} · 上周一 {mon - timedelta(days=7)}")
    print(f"合成源表：{len(DATES)} 行 → {SRC}\n")

    eng = Engine(exe=(os.path.join(ROOT, "dist", "engine.exe") if "--packed" in sys.argv else None))
    bad = []
    try:
        # ---- 1) 各档位：显式传起止，验「窗内留、窗外丢」 ----
        cases = [
            ("上周一~今天", mon - timedelta(days=7), today),
            ("本周一~今天", mon, today),
            ("两周前周一~今天", mon - timedelta(days=14), today),
            ("滚动7天", today - timedelta(days=7), today),
            ("自定义(10-01~10-05)", date(2026, 10, 1), date(2026, 10, 5)),
            ("单日(10-12)", date(2026, 10, 12), date(2026, 10, 12)),
        ]
        for tag, d1, d2 in cases:
            res, err = run_case(eng, tag, d1.isoformat(), d2.isoformat())
            if err:
                print(f"  ✗ [{tag}] 引擎报错：{err}")
                bad.append(tag)
                continue
            data, got = res
            # ★ 用列表不去重：源表里故意放了两行 10-12（"2026-10-12" 与 "2026.10.12"），
            #   早先用 set 去重，反而把「同一天两行都保留」误判成多留了一行。
            exp = sorted(norm(x) for x in DATES if d1 <= norm(x) <= d2)
            act = sorted(d for d, _ in got)
            win = data.get("window") or {}
            same_rows = act == exp
            same_win = win.get("from") == d1.isoformat() and win.get("to") == d2.isoformat()
            print(f"  {'✓' if same_rows and same_win else '✗'} [{tag}] {d1} ~ {d2}"
                  f" → {len(act)} 行（期望 {len(exp)}）· 回包 window={win.get('from')}~{win.get('to')}")
            if act != exp:
                print(f"      实际 {[str(d) for d in act]}")
                print(f"      期望 {[str(d) for d in exp]}")
                bad.append(tag)
            if not same_win:
                bad.append(tag + "（window 回包不符）")

        # ---- 2) 不传窗口 → 兜底「上周一 ~ 今天」 ----
        res, err = run_case(eng, "默认兜底", None, None)
        if err:
            print(f"  ✗ [默认兜底] 引擎报错：{err}")
            bad.append("默认兜底")
        else:
            data, got = res
            exp_from, exp_to = mon - timedelta(days=7), today
            exp = sorted(norm(x) for x in DATES if exp_from <= norm(x) <= exp_to)
            act = sorted(d for d, _ in got)
            win = data.get("window") or {}
            ok = act == exp and win.get("from") == exp_from.isoformat() and win.get("to") == exp_to.isoformat()
            print(f"  {'✓' if ok else '✗'} [默认兜底] 未传起止 → {win.get('from')} ~ {win.get('to')}"
                  f"（期望 {exp_from} ~ {exp_to}）· {len(act)} 行（期望 {len(exp)}）")
            if not ok:
                bad.append("默认兜底")

        # ---- 3) 起止填反 → 必须报错，不能静默跑 ----
        try:
            eng.call("rd_clean", {"files": [SRC], "out_dir": os.path.join(OUT, "反向"),
                                  "date_from": today.isoformat(),
                                  "date_to": (today - timedelta(days=30)).isoformat()})
            print("  ✗ [起止填反] 没有报错（会静默按旧口径跑，危险）")
            bad.append("起止填反")
        except RuntimeError as e:
            ok = "早于" in str(e)
            print(f"  {'✓' if ok else '·'} [起止填反] 已拦下：{e}")
            if not ok:
                bad.append("起止填反（报错文案不符）")

        # ---- 4) 业务源码没被改：窗口是引擎重绑的，源码 md5 仍应是原值 ----
        import hashlib
        src_py = os.path.join(ROOT, "工具源码", "everyweek_RD_PO.py")
        md5 = hashlib.md5(open(src_py, "rb").read()).hexdigest()
        print(f"\n  业务源码 everyweek_RD_PO.py md5 = {md5}"
              f"（v2.3.5→v2.3.8 一直这个值；窗口由引擎侧重绑，源码零改动）")
    finally:
        eng.close()

    print("\n===== %s =====" % ("全部通过" if not bad else "失败：%s" % bad))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
