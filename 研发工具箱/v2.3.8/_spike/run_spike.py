# -*- coding: utf-8 -*-
"""spike 驱动：按 sidecar 协议拉起引擎，跑完整「选文件 → 清洗 → 导出 → 回读校验」。

这份脚本有两个身份：
    1. 现在的验收工具 —— 不开窗口就能验证引擎链路通不通；
    2. 之后 Rust 侧的参考实现 —— commands 里要做的事这里都走了一遍
       （拉起子进程 / 写一行 JSON / 按行读事件 / 收到 done 关管道回收）。

★ 一条防「假通过」的硬断言：
    导出文件第 1 行必须是**真列名**（含「单据编号」）。曾经因为输入版式差一行，
    skiprows=1 取到的是标题行，于是 clean_table 里所有按列名判断的分支全部落空 ——
    文件照样出得来、自检三条也照样过，但清洗根本没执行。所以这里把表头单独断言。

用法：
    python run_spike.py
"""

import json
import os
import subprocess
import sys
import threading
import time

import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)                      # v2.3.8/
ENGINE = os.path.join(ROOT, "engine", "engine_main.py")
PY = sys.executable
IN_DIR = os.path.join(HERE, "in")
OUT_DIR = os.path.join(HERE, "out")

RUNS = [
    ("A 区域总表（5 sheet 合并）", [os.path.join(IN_DIR, "spike_A_区域总表.xlsx")]),
    ("B 上海原始表（列名齐全）", [os.path.join(IN_DIR, "spike_B_上海原始表.xlsx")]),
]


def send(proc, obj):
    proc.stdin.write(json.dumps(obj, ensure_ascii=False) + "\n")
    proc.stdin.flush()


def read_one(proc):
    line = proc.stdout.readline()
    if not line:
        return None
    return json.loads(line)


def run_request(proc, req_id, cmd, params=None, echo=True):
    send(proc, {"id": req_id, "cmd": cmd, "params": params or {}})
    while True:
        ev = read_one(proc)
        if ev is None:
            return None, False
        t = ev.get("type")
        if t == "progress":
            if echo:
                print(f"    [{ev['pct']:>3}%] {ev.get('message','')}")
        elif t == "log":
            if echo:
                print(f"    · {ev.get('message','')}")
        elif t == "done":
            if ev.get("ok"):
                return ev.get("data") or {}, True
            err = ev.get("error") or {}
            print(f"    !! 失败：{err.get('message')}")
            if err.get("traceback"):
                print("    ---\n" + err["traceback"])
            return None, False


def count_data_rows(path, sheet):
    """按 ERP 版式数数据行：第 1 行标题、第 2 行列名，数据从第 3 行起。"""
    df = pd.read_excel(path, sheet_name=sheet, skiprows=1)
    return len(df), [str(c) for c in df.columns]


def _drain(proc, sink):
    """把引擎 stderr 抽干（业务 print 全落这儿），只留末尾若干行备查。"""
    try:
        for line in proc.stderr:
            sink.append(line.rstrip("\n"))
            if len(sink) > 400:
                del sink[:200]
    except Exception:
        pass


def main():
    t0 = time.time()
    proc = subprocess.Popen(
        [PY, ENGINE],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        bufsize=1,
        cwd=os.path.join(ROOT, "engine"),
    )

    # ★ stderr 必须持续读：引擎把业务 print 重定向到 stderr，没人读的话写满一管
    #   （64KB）引擎就阻塞在 write 上 —— 表现为「跑着跑着卡死」。
    #   原先是收尾时 err = proc.stderr.read()，只在测试短、日志少时侥幸没炸。
    stderr_tail = []
    threading.Thread(target=_drain, args=(proc, stderr_tail), daemon=True).start()

    ok_all = True
    ready = read_one(proc)
    print(f"[ready] {ready}\n")
    if not ready or ready.get("type") != "ready":
        print("!! 引擎没有正常握手")
        return 1

    req = 0
    for label, files in RUNS:
        req += 1
        tag = chr(ord("A") + req - 1)
        out_dir = os.path.join(OUT_DIR, tag)
        print(f"===== 用例 {label} =====")

        # 先记下输入侧的数据行数（按同一版式读）
        for f in files:
            xl = pd.ExcelFile(f)
            for s in xl.sheet_names:
                n, cols = count_data_rows(f, s)
                print(f"  输入 {os.path.basename(f)} / {s}：{n} 行 / {len(cols)} 列")

        data, ok = run_request(proc, str(req), "rd_clean",
                               {"files": files, "out_dir": out_dir})
        ok_all = ok_all and ok
        if not ok:
            continue

        out_path = data.get("output_path")
        print(f"    输出：{out_path}")
        for s in data.get("sheets", []):
            print(f"      sheet {s['name']:<8} {s['rows']:>3} 行")

        # ★ 硬断言 1：自检三条
        chk = data.get("check") or {}
        print(f"    自检：{'全部通过' if chk.get('ok') else '★ 有未通过项'}")
        ng = [it for it in chk.get("items", []) if not it["ok"]]
        for it in ng:
            print(f"      NG [{it['sheet']}] {it['rule']} —— {it['detail']}")
        ok_all = ok_all and bool(chk.get("ok"))

        # ★ 硬断言 2：导出表第 1 行必须是真列名（不是标题行）
        prev, ok2 = run_request(proc, f"{req}.p", "rd_preview",
                                {"path": out_path, "limit": 2}, echo=False)
        ok_all = ok_all and ok2
        if ok2:
            header = prev["rows"][0]
            has_real = any("单据编号" in c for c in header)
            print(f"    表头断言：{'OK' if has_real else '★ NG'} -> "
                  f"{' | '.join(x[:12] for x in header[:6])}")
            ok_all = ok_all and has_real

            # 清洗是否真的动过数据（交期列应在，且总列数与输入可比）
            print(f"    导出：{prev['total_rows']} 行 / {prev['total_cols']} 列"
                  f"（sheet={prev['sheet']}）")
        print()

    print("[收尾] 关闭 stdio，验证引擎自退")
    proc.stdin.close()
    try:
        rc = proc.wait(timeout=10)
        print(f"    引擎退出码 = {rc}（0 = 正常自退，无孤儿进程）")
        ok_all = ok_all and (rc == 0)
    except subprocess.TimeoutExpired:
        print("    ★ 引擎没有自退，强杀")
        proc.kill()
        ok_all = False

    err = "\n".join(stderr_tail)
    if err.strip():
        print("\n[stderr 摘要]\n" + "\n".join(err.strip().splitlines()[:10]))

    print(f"\n=== spike {'通过' if ok_all else '未通过'} ===  用时 {time.time()-t0:.1f}s")
    return 0 if ok_all else 1


if __name__ == "__main__":
    sys.exit(main())
