# -*- coding: utf-8 -*-
"""验证「输出品类列」开关：默认关 → 产物里没有「品类」列；打开 → 有。

走**源码引擎**（engine/engine_main.py），不是打包版 —— 改的就是引擎层。
"""
import json
import os
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
PY = r"D:/calculator_python/pythonProject1/.venv/Scripts/python.exe"
ENG = os.path.join(ROOT, "engine", "engine_main.py")
SRC = r"D:\工作\成本核算-脚本版\原始数据\260901-2PCBA01-20243.xlsx"
SHEET = "默认文档"

# `--packed`：改验打包后的 dist/engine.exe（默认验源码引擎）
PACKED = "--packed" in sys.argv
ENGINE_EXE = os.path.join(ROOT, "dist", "engine.exe") if PACKED else ""
OUT = os.path.join(HERE, "out", "cat_test")


def call(cmd, params, timeout=180):
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    cmdline = [ENGINE_EXE] if ENGINE_EXE else [PY, ENG]
    p = subprocess.Popen(cmdline, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                         stderr=subprocess.PIPE, text=True, encoding="utf-8", env=env)
    req = json.dumps({"id": "1", "cmd": cmd, "params": params}, ensure_ascii=False)
    done, logs = None, []
    t0 = time.time()
    p.stdin.write(req + "\n")
    p.stdin.flush()
    try:
        while time.time() - t0 < timeout:
            line = p.stdout.readline()
            if not line:
                break
            try:
                d = json.loads(line)
            except Exception:
                continue
            if d.get("type") == "log":
                logs.append(d.get("message", ""))
            elif d.get("type") == "done":
                done = d
                break
    finally:
        try:
            p.stdin.close()
        except Exception:
            pass
        p.wait(timeout=10)
    return done, logs


def headers(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
        return [str(v).strip() for v in row if v is not None], wb.sheetnames
    finally:
        wb.close()


def run(tag, output_category):
    out_dir = os.path.join(OUT, tag)
    os.makedirs(out_dir, exist_ok=True)
    for f in os.listdir(out_dir):
        os.remove(os.path.join(out_dir, f))
    done, logs = call("cost_clean", {
        "files": [SRC], "out_dir": out_dir,
        "price_db_list": [], "usd_rate": 7.2,
        "keep_all_prices": False, "keep_lowest": False,
        "make_summary": False, "output_category": output_category,
        "sheets": {SRC: [SHEET]}, "col_map": {},
    })
    if not done or not done.get("ok"):
        print(f"[{tag}] 失败：{(done or {}).get('data')} {logs[-3:]}")
        return None
    path = os.path.join(out_dir, os.path.basename(SRC))
    hdr, sheets = headers(path)
    has_cat = "品类" in hdr
    print(f"[{tag}] output_category={output_category} → 表头 {len(hdr)} 列 / "
          f"{'有' if has_cat else '无'}「品类」 | sheets={sheets}")
    print(f"        表头：{hdr}")
    for m in logs:
        if "品类" in m:
            print(f"        日志：{m}")
    return has_cat


def main():
    os.makedirs(OUT, exist_ok=True)
    a = run("off", False)
    b = run("on", True)
    ok = (a is False and b is True)
    print("\n" + ("✓ 通过：默认不带品类列，勾选后带" if ok else "✗ 不符合预期"))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
