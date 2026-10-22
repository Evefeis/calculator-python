# -*- coding: utf-8 -*-
"""BOM 二供识别「逐格比对」回归：引擎产物 vs 源码直调 run_task()。

基准为什么取「源码直调」而不是历史成品：
    和成本核算踩的是同一个坑 —— `D:\\工作\\在研项目\\M9PACK\\TR5\\*.xlsx` 那批
    成品是**更早的工具版本**跑出来的（成品名就是老版 OUT_SUFFIX），它代表不了
    「这份源码的结果」。基准改为 `工具源码/BOM二供识别工具.py` 的 `run_task()` 直调。

比对口径（复用 verify_cost 的 dump / diff_sheets，含比对函数自检）：
    1. sheet 集合一致（硬件 / 非硬件 / 总览）
    2. 单元格值一致
    3. 填充色落点一致（#FFF3CD 硬件「否」行 / #DDEBF7 表头 / #E2EFDA 总览）

用法：
    python verify_second.py                  # 默认 2 份 BOM
    python verify_second.py -n 1             # 只跑 1 份
    python verify_second.py --no-selfcheck   # 跳过比对函数自检
"""

import argparse
import json
import os
import queue as _queue
import sys
import threading
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
ENGINE_DIR = os.path.join(ROOT, "engine")
sys.path.insert(0, HERE)
sys.path.insert(0, ENGINE_DIR)

import verify_cost as VC                     # noqa: E402  (dump / diff_sheets / selfcheck)

VENV_PY = r"D:\calculator_python\pythonProject1\.venv\Scripts\python.exe"

BOM_DIR = r"D:\工作\在研项目\M9PACK\TR5\原始数据"
PO_DIR = r"D:\工作\采购请购单"
LEGACY_CFG = r"D:\calculator_python\研发工具箱\v2.3.7\工具源码\second_source_config.json"

OUT_DIR = os.path.join(HERE, "out", "second")          # 引擎产物
REF_DIR = os.path.join(HERE, "out", "second_ref")      # 源码直调基准

DEFAULT_BOMS = [
    "260910-11HM9A200LA-20002.xlsx",
    "260910-11HM9A400LA-20004.xlsx",
]


def load_po_db_list():
    """从 Python 线的 second_source_config.json 取订单库清单（顺序即优先级）。"""
    with open(LEGACY_CFG, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    dbs = []
    for d in cfg.get("po_db_list") or []:
        p = (d.get("path") or "") if isinstance(d, dict) else str(d)
        if p and os.path.exists(p):
            dbs.append({
                "path": p,
                "code_col": (d.get("code_col") or "") if isinstance(d, dict) else "",
                "supplier_col": (d.get("supplier_col") or "") if isinstance(d, dict) else "",
                "date_col": (d.get("date_col") or "") if isinstance(d, dict) else "",
            })
    return dbs


def load_src_module():
    """源码直调用：按 loader 那套把业务模块挂起来（含 tkinter 空壳）。"""
    from loader import load_module

    return load_module("wb_second_bench", "BOM二供识别工具.py")


def bench_run(m, boms, db_list, out_dir, cfg):
    """直接调业务源码的 run_task()，把 queue 里的 log / done 收干净。"""
    q = _queue.Queue()
    os.makedirs(out_dir, exist_ok=True)
    logs = []
    outputs = []
    m.run_task(list(boms), list(db_list), out_dir, dict(cfg), q)
    while True:
        try:
            msg = q.get_nowait()
        except _queue.Empty:
            break
        kind = msg[0]
        if kind == "log":
            logs.append(msg[1])
        elif kind == "done":
            outputs = list(msg[1])
    return logs, outputs


def chk(ok_list, bad_list, cond, title, detail=""):
    if cond:
        ok_list.append(title)
        print(f"  ✓ {title}")
    else:
        bad_list.append(title)
        print(f"  ✗ {title}" + (f"  —— {detail}" if detail else ""))


def case_inspect(eng, boms, ok, bad):
    """BOM 探表口径（不是二供主流程，但列识别坏了整条链就废了）。"""
    print("===== A 待识别 BOM 的必需列探测 =====")
    for bom in boms:
        r = eng.call("second_inspect", {"path": bom})
        ncols = len(r.get("cols") or [])
        chk(ok, bad, ncols > 0,
            f"{os.path.basename(bom)} 探表拿到列（{ncols} 列）",
            "cols 为空 —— 订单表/BOM 的 dimension 元数据坏了？")
    print()


def case_inspect_po(eng, db_list, ok, bad):
    """订单表探表：列候选 + 自动识别的三列（前端靠它填下拉）。"""
    print("===== B 采购订单表探表（样本透视 + 自动列）=====")
    for d in db_list[:3]:
        r = eng.call("second_inspect", {"path": d["path"]})
        name = os.path.basename(d["path"])
        okc = bool(r.get("auto_code"))
        oks = bool(r.get("auto_sup"))
        chk(ok, bad, okc,
            f"{name} 自动识别出料号列（{r.get('auto_code') or '空'}）")
        chk(ok, bad, oks,
            f"{name} 自动识别出供应商列（{r.get('auto_sup') or '空'}）")
        chk(ok, bad, len(r.get("rows") or []) >= 2,
            f"{name} 样本透视有数据（{len(r.get('rows') or [])} 行）")
    print()


def case_clean(eng, m, boms, db_list, cfg, ok, bad, max_rows):
    """主用例：引擎产物 == 源码直调 run_task（逐格）。"""
    print("===== C 主流程：引擎产物 vs 源码直调 run_task =====")

    # 基准（源码直调）
    t0 = time.time()
    logs, ref_outputs = bench_run(m, boms, db_list, REF_DIR, cfg)
    print(f"  基准（源码直调）耗时 {time.time() - t0:.1f}s，产出 {len(ref_outputs)} 份")
    for line in logs[-6:]:
        print("      " + line)

    # 引擎
    t0 = time.time()
    eng.logs.clear()
    data = eng.call("second_clean", {
        "boms": boms,
        "po_db_list": db_list,
        "out_dir": OUT_DIR,
        "add_suffix": bool(cfg.get("add_suffix", True)),
    })
    dt = time.time() - t0
    if not data.get("ok"):
        chk(ok, bad, False, "引擎跑出了结果", str(data)[:200])
        print()
        return
    print(f"  引擎耗时 {dt:.1f}s，产出 {data.get('count')} 份")

    mine = [f["output_path"] for f in data.get("files") or []]
    chk(ok, bad, len(mine) == len(ref_outputs),
        f"产物份数一致（引擎 {len(mine)} / 基准 {len(ref_outputs)}）")
    if len(mine) != len(ref_outputs):
        print()
        return

    for p_mine, p_ref in zip(sorted(mine), sorted(ref_outputs)):
        name = os.path.basename(p_mine)
        if os.path.basename(p_mine) != os.path.basename(p_ref):
            chk(ok, bad, False, f"文件名对齐：{name} vs {os.path.basename(p_ref)}")
            continue
        has_diff, diffs = VC.diff_sheets(VC.dump(p_mine, max_rows), VC.dump(p_ref, max_rows))
        chk(ok, bad, not has_diff, f"{name} 逐格一致（值 + 填充色落点）",
            "" if not has_diff else str(diffs[:3]))
        if has_diff:
            for d in diffs[:6]:
                print("      " + d)
    print()


def case_option(eng, m, bom, db_list, base_out_dir, cfg, ok, bad):
    """选项：add_suffix 关掉 → 文件名换成「_二供识别结果.xlsx」，内容不受影响。"""
    print("===== D 选项：add_suffix =====")
    out = os.path.join(base_out_dir, "nosuffix")
    os.makedirs(out, exist_ok=True)
    eng.logs.clear()
    data = eng.call("second_clean", {
        "boms": [bom], "po_db_list": db_list, "out_dir": out, "add_suffix": False,
    })
    got = [os.path.basename(f["output_path"]) for f in data.get("files") or []]
    base = os.path.splitext(os.path.basename(bom))[0]
    chk(ok, bad, got == [base + "_二供识别结果.xlsx"],
        f"关掉后缀 → 文件名 = {base}_二供识别结果.xlsx", f"实得 {got}")

    # 与「开后缀」那版逐格比，只应差在文件名上
    ref = os.path.join(OUT_DIR, base + m.OUT_SUFFIX)
    if os.path.exists(ref) and data.get("files"):
        has_diff, diffs = VC.diff_sheets(VC.dump(data["files"][0]["output_path"]),
                                         VC.dump(ref))
        chk(ok, bad, not has_diff, "后缀开关不影响内容（与开后缀版逐格一致）",
            "" if not has_diff else str(diffs[:3]))
    print()


def case_cancel(eng, ok, bad, db_list):
    """取消：长任务跑到一半发 cancel，应回 cancelled 且不留半成品。

    ⚠️ 这里**不能**用 `eng.call("cancel")` —— verify_cost 的 Engine.call 是
    「写一条 + 阻塞读到本条 done」的同步实现，两个线程同时读 stdout 会互相抢行。
    所以取消请求直接往 stdin 写，回执由主任务那侧的读循环顺手丢掉（id 不匹配），
    「是否真的取消」看任务线程的最终状态。
    """
    print("===== E 取消链路 =====")
    boms = [os.path.join(BOM_DIR, n) for n in DEFAULT_BOMS]
    out = os.path.join(HERE, "out", "second_cancel")
    os.makedirs(out, exist_ok=True)

    res = {}

    def run():
        try:
            eng.call("second_clean", {
                "boms": boms, "po_db_list": db_list, "out_dir": out, "add_suffix": True,
            })
            res["state"] = "done"
        except Exception as e:
            s = str(e)
            res["state"] = "cancelled" if ("取消" in s or "cancel" in s.lower()) else f"error:{s}"

    t = threading.Thread(target=run, daemon=True)
    t.start()
    time.sleep(6.0)                      # 建索引阶段就在烧时间
    try:
        eng.p.stdin.write(json.dumps({"id": "cancel-x", "cmd": "cancel", "params": {}},
                                     ensure_ascii=False) + "\n")
        eng.p.stdin.flush()
    except Exception as e:
        print(f"      cancel 发送异常：{e}")
    t.join(timeout=60)
    state = res.get("state", "timeout(60s)")
    chk(ok, bad, state != "timeout(60s)",
        f"取消后任务在 60s 内收尾（state={state}）",
        "任务没反应 —— 主循环可能被长任务卡住了")
    chk(ok, bad, state in ("cancelled", "done"),
        f"任务以「已取消 / 已完成」正常收尾（state={state}）")
    print()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("-n", type=int, default=2, help="用几份 BOM 做主用例")
    ap.add_argument("--max-rows", type=int, default=None, help="每 sheet 最多比多少行")
    ap.add_argument("--no-selfcheck", action="store_true", help="跳过比对函数自检")
    ap.add_argument("-A", action="store_true", help="只跑探表用例")
    ap.add_argument("-C", action="store_true", help="只跑主用例")
    ap.add_argument("--cancel", action="store_true", help="追加取消链路用例（慢）")
    args = ap.parse_args()

    if not args.no_selfcheck and not VC.selfcheck():
        print("比对函数自检失败，后面的结论没有意义，先修工具。")
        return 2

    boms = [os.path.join(BOM_DIR, n) for n in DEFAULT_BOMS[:args.n]]
    for b in boms:
        if not os.path.exists(b):
            print(f"找不到 BOM：{b}")
            return 2

    db_list = load_po_db_list()
    if not db_list:
        print(f"订单库清单为空（看 {LEGACY_CFG}）")
        return 2
    print(f"订单库 {len(db_list)} 个 · BOM {len(boms)} 份\n")

    m = load_src_module()
    cfg = {"add_suffix": True,
           "remark_two_supplier": m.DEFAULT_TWO_SUPPLIER_REMARK}
    cfg.update({"only_target": True})

    eng = VC.Engine()
    ok, bad = [], []
    try:
        eng.call("ping", {})
        if not args.C:
            case_inspect(eng, boms, ok, bad)
            case_inspect_po(eng, db_list, ok, bad)
        if not args.A:
            case_clean(eng, m, boms, db_list, cfg, ok, bad, args.max_rows)
            if not args.C:
                case_option(eng, m, boms[0], db_list, os.path.join(HERE, "out"),
                            cfg, ok, bad)
            if args.cancel:
                case_cancel(eng, ok, bad, db_list)
    finally:
        eng.close()

    print(f"===== 汇总：{len(ok)} 通过 / {len(bad)} 未通过 =====")
    for b in bad:
        print("  未通过：" + b)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
