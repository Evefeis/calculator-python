# -*- coding: utf-8 -*-
"""研发订单清洗 · **按供应商拆分导出**专项验证。

为什么单列一条：
    这块能力（v2.3.1 起）在 Python 线**不在 `everyweek_RD_PO.py` 里**，而在工具箱
    外壳 `研发工具箱v2.3.7.py` 的 `export_by_supplier()`（L5447）。移植时最容易整块
    漏掉 —— 漏了界面上完全看不出来（清洗照样能跑、总表照样能导出），只有用户去点
    「按供应商导出」才会发现。所以必须单独锁：

      ① 清洗完的 done 报文里带 `suppliers`（原版是塞进多选下拉，默认全选）；
      ② `rd_export_supplier` 一供一表，**文件数 = 勾选数**；
      ③ 每个文件的数据行数 = 该供应商在各账套里的行数之和（不多不少）；
      ④ 文件名/ sheet 名 = `<供应商缩写>研发订单<月.日>`（发给供应商的，一个字都不能差）；
      ⑤ 多账套时账套之间空一行；表头底色 EAEEF3、边框 FF000000（黑框，v2.3.7 口径）；
      ⑥ 未清洗就导出 → 报可读错误（不能静默出空文件）。

数据：`_spike/in/rd_multi/*.xlsx`（由 verify_rd_multifile.py 造的三份单 sheet 表）。

用法：
    python verify_rd_supplier.py            # 用 dist/engine.exe（默认）
    python verify_rd_supplier.py --dev      # 用 python engine/engine_main.py（改完引擎先跑这个，快）
"""

import argparse
import json
import os
import re
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
ENGINE = os.path.join(ROOT, "dist", "engine.exe")
DEV_MAIN = os.path.join(ROOT, "engine", "engine_main.py")
VENV_PY = r"D:\calculator_python\pythonProject1\.venv\Scripts\python.exe"
CASE_DIR = os.path.join(HERE, "in", "rd_multi")
OUT_DIR = os.path.join(HERE, "out", "UI_supplier")
CREATE_NO_WINDOW = 0x08000000

_ok, _bad = [], []


def chk(name, cond, detail=""):
    (_ok if cond else _bad).append(name)
    print(f"  [{'OK' if cond else 'NG'}] {name}" + (f" —— {detail}" if detail else ""))
    return cond


class Engine:
    """长驻引擎进程：本次要发多条指令（rd_clean → rd_export_supplier），
    而且「按供应商导出」本来就用**上一次清洗的内存结果**，所以必须同一个进程。"""

    def __init__(self, dev=False):
        cmd = [VENV_PY, DEV_MAIN] if dev else [ENGINE]
        cwd = os.path.join(ROOT, "engine") if dev else ROOT
        self.p = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                  stderr=subprocess.PIPE, text=True, encoding="utf-8",
                                  errors="replace", bufsize=1, cwd=cwd,
                                  creationflags=CREATE_NO_WINDOW)
        self.n = 0
        self.logs = []

    def call(self, cmd, params=None, timeout=600):
        self.n += 1
        rid = str(self.n)
        req = {"id": rid, "cmd": cmd, "params": params or {}}
        self.p.stdin.write(json.dumps(req, ensure_ascii=False) + "\n")
        self.p.stdin.flush()
        deadline = time.time() + timeout
        while time.time() < deadline:
            line = self.p.stdout.readline()
            if not line:
                raise SystemExit(f"引擎提前退出（cmd={cmd}）")
            line = line.strip()
            if not line:
                continue
            try:
                msg = json.loads(line)
            except Exception:
                continue
            if msg.get("type") == "log":
                self.logs.append(msg.get("text") or msg.get("message") or "")
            elif msg.get("type") in ("done", "error") and str(msg.get("id")) == rid:
                return msg
        raise SystemExit(f"引擎超时（cmd={cmd}，{timeout}s）")

    def close(self):
        try:
            self.p.stdin.close()
        except Exception:
            pass
        try:
            self.p.wait(timeout=20)
        except Exception:
            self.p.kill()


def data_of(resp):
    return resp.get("data") or {}


def find_supplier_col(df):
    """与引擎 handlers_rd._find_supplier_col **同一套规则**。

    ★ 别只列三个精确列名：上海账套清洗后留下的列是「订货供应商.供应商名称」，
      委外账套是「供应商」—— 只按精确名找，期望值就会少算一整个账套
      （第一版就是这么假绿的）。
    """
    for name in ("供应商.名称", "供应商名称", "供应商",
                 "供方", "厂商", "厂商名称", "供货商"):
        if name in df.columns:
            return name
    for c in df.columns:
        if re.search(r"供应商|供方|厂商|供货商|vendor|supplier", str(c), re.IGNORECASE):
            return c
    return None


def is_error(resp):
    """引擎的失败回包：type 可能是 error / fail，或者 done + data.ok=false。"""
    if str(resp.get("type") or "").lower() in ("error", "fail"):
        return True
    if resp.get("ok") is False:
        return True
    d = data_of(resp)
    return d.get("ok") is False


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dev", action="store_true", help="用 python 引擎（改完源码先跑这个）")
    args = ap.parse_args()

    files = sorted(
        os.path.join(CASE_DIR, f) for f in os.listdir(CASE_DIR)
        if f.lower().endswith(".xlsx") and not f.startswith("~$")
    ) if os.path.isdir(CASE_DIR) else []
    if len(files) < 2:
        raise SystemExit(f"用例不足：{CASE_DIR}（先跑 verify_rd_multifile.py 造数据）")

    print(f"引擎：{'dev (python)' if args.dev else ENGINE}")
    print(f"用例：{len(files)} 份")
    for f in files:
        print(f"  · {os.path.basename(f)}")
    # 每次跑都从干净目录开始：原版遇到同名文件会加 (2)(3) 后缀，不清理的话
    # 上轮产物会让「文件数 = 勾选数」这类断言变得没法读
    if os.path.isdir(OUT_DIR):
        for n in os.listdir(OUT_DIR):
            if n.lower().endswith((".xlsx", ".xls")):
                try:
                    os.remove(os.path.join(OUT_DIR, n))
                except Exception:
                    pass
    os.makedirs(OUT_DIR, exist_ok=True)
    print()

    e = Engine(dev=args.dev)
    try:
        # ---------- 1) 清洗 ----------
        print("== 1) rd_clean ==")
        r1 = e.call("rd_clean", {"files": files, "out_dir": OUT_DIR,
                                 "output_name": "研发订单_供应商用例.xlsx"})
        d1 = data_of(r1)
        chk("清洗成功", d1.get("ok") is True, str(d1.get("message") or "")[:60])
        sups = d1.get("suppliers") or []
        chk("回包带 suppliers 清单", bool(sups), f"{len(sups)} 个：{sups[:4]}…" if len(sups) > 4 else str(sups))
        notes = d1.get("supplier_notes") or []
        chk("回包带 supplier_notes（哪个账套几行几个供应商）", bool(notes))
        for n in notes:
            print(f"      {n.strip()}")

        # 期望值：从导出总表里按供应商列统计（列定位用与引擎相同的规则）
        import pandas as pd
        out_total = d1.get("output_path")
        per_sup = {}
        for sheet in pd.ExcelFile(out_total).sheet_names:
            df = pd.read_excel(out_total, sheet_name=sheet)
            col = find_supplier_col(df)
            if col is None:
                continue
            for v, g in df.groupby(df[col].astype(str).str.strip()):
                if v and v.lower() not in ("nan", "none", ""):
                    per_sup[v] = per_sup.get(v, 0) + len(g)
        chk("suppliers 与总表里的供应商一致", set(sups) == set(per_sup),
            f"回包 {len(sups)} / 总表 {len(per_sup)}"
            + ("" if set(sups) == set(per_sup)
               else f"，只在一侧：{sorted(set(sups) ^ set(per_sup))[:4]}"))
        print(f"      供应商共 {len(per_sup)} 个，行数分布（前 5）："
              f"{dict(list(per_sup.items())[:5])}")

        # ---------- 2) 未清洗就导出应报错 ----------
        #     （这条得用另一个干净的引擎进程验：当前进程已经有 bucket 了）
        print("\n== 2) 没清洗过就导出 → 必须是可读错误 ==")
        e2 = Engine(dev=args.dev)
        try:
            r0 = e2.call("rd_export_supplier", {"suppliers": ["某公司"], "out_dir": OUT_DIR})
            msg = str(r0.get("message") or r0.get("error") or "")
            chk("未清洗时导出被拒", is_error(r0), msg[:70] or json.dumps(r0, ensure_ascii=False)[:70])
            chk("错误信息是人话（不是 traceback 原文）",
                "请先点" in msg or "清洗" in msg, msg[:50])
        finally:
            e2.close()

        # ---------- 3) 按供应商导出 ----------
        print("\n== 3) rd_export_supplier（全选） ==")
        before = set(os.listdir(OUT_DIR)) if os.path.isdir(OUT_DIR) else set()
        r2 = e.call("rd_export_supplier", {"suppliers": sups, "out_dir": OUT_DIR})
        d2 = data_of(r2)
        chk("导出成功", d2.get("ok") is True, str(d2.get("message") or "")[:70])
        got = d2.get("files") or []
        chk("文件数 = 勾选数（一供一表）", len(got) == len(sups),
            f"{len(got)} vs {len(sups)}")

        # ---------- 4) 文件名 / sheet 名 / 行数 / 空行 / 黑框 ----------
        print("\n== 4) 逐文件核对 ==")
        from openpyxl import load_workbook
        from datetime import datetime as _dt
        tag = "%d.%d" % (_dt.now().month, _dt.now().day)
        name_ok = rows_ok = border_ok = fill_ok = sheet_ok = one_sup_ok = True
        blank_bad = []
        for fp in got:
            base = os.path.splitext(os.path.basename(fp))[0]
            # 文件名主体必须是「…研发订单<月.日>」（同名已存在时原版加 (N) 后缀）
            if not re.fullmatch(r".+研发订单" + re.escape(tag) + r"(\(\d+\))?(_\d+)?", base):
                name_ok = False
                print(f"      ★ 文件名不合规：{os.path.basename(fp)}")

            # ★ 行数期望值直接由「这个文件里是谁」决定，别拿文件名反推供应商
            #   （缩写是截断过的，反推会串台 —— 第一版就是这么判错的）
            df = pd.read_excel(fp)
            # ★ 多账套文件里**每个账套的表头行是重复出现的**，必须先把它们摘掉：
            #   第二段的表头（列名「供应商」等）会被 pandas 当成数据行，看着就像
            #   「文件里混进了别的供应商」—— 其实那是表头文字，不是数据。
            body = df[df.iloc[:, 0].notna()
                      & (df.iloc[:, 0].astype(str).str.strip() != "")
                      & (df.iloc[:, 0].astype(str) != str(df.columns[0]))]
            col = find_supplier_col(df)
            sups_in = set()
            if col is not None:
                for v in body[col].dropna().astype(str).str.strip().unique():
                    if v and v.lower() not in ("nan", "none", ""):
                        sups_in.add(v)
            if len(sups_in) != 1:
                one_sup_ok = False
                print(f"      ★ {base}：文件里出现了 {len(sups_in)} 个供应商 {sorted(sups_in)[:3]}")
                continue
            sup = sups_in.pop()
            data_rows = int(len(body))
            want = per_sup.get(sup)
            if want is not None and data_rows != want:
                rows_ok = False
                print(f"      ★ {base}（{sup}）：{data_rows} 行，期望 {want} 行")

            wb = load_workbook(fp)
            ws = wb[wb.sheetnames[0]]
            if wb.sheetnames[0] != base:
                sheet_ok = False
            c = ws.cell(row=1, column=1)
            try:
                rgb = c.border.left.color.rgb if c.border.left.color else None
            except Exception:
                rgb = None
            if rgb != "FF000000":
                border_ok = False
                print(f"      ★ {base}：表头左边框 = {rgb}（应为 FF000000）")
            fg = getattr(c.fill.fgColor, "rgb", None)
            if str(fg)[-6:].upper() != "EAEEF3":
                fill_ok = False
                print(f"      ★ {base}：表头底色 = {fg}（应为 EAEEF3）")

            # 账套之间的空行数：该供应商在几个账套里有单，就应有 段数-1 个全空行
            segs = 0
            for sheet_path in files:
                sdf = pd.read_excel(sheet_path, skiprows=1)
                scol = find_supplier_col(sdf)
                if scol is not None and (sdf[scol].astype(str).str.strip() == sup).any():
                    segs += 1
            if segs > 1:
                blanks = sum(
                    1 for r in range(1, ws.max_row + 1)
                    if all(ws.cell(row=r, column=cc).value in (None, "")
                           for cc in range(1, min(ws.max_column, 8) + 1))
                )
                if blanks != segs - 1:
                    blank_bad.append(f"{base}: 空行 {blanks}，期望 {segs - 1}")
                print(f"      · {base} ← {sup}：{data_rows} 行 / {segs} 个账套 / 空行 {blanks}")
            else:
                print(f"      · {base} ← {sup}：{data_rows} 行 / {segs} 个账套")
            wb.close()

        chk(f"文件名都是 <缩写>研发订单{tag}.xlsx", name_ok)
        chk("sheet 名 = 文件名主体", sheet_ok)
        chk("每个文件里只有一个供应商（没有串台）", one_sup_ok)
        chk("每个文件的数据行数 = 该供应商的行数", rows_ok)
        chk("表头边框仍是黑框 FF000000", border_ok)
        chk("表头底色仍是 EAEEF3", fill_ok)
        chk("账套之间的空行数 = 账套数-1", not blank_bad, "；".join(blank_bad))

        # ---------- 5) 只选一个供应商 ----------
        print("\n== 5) 只选一个供应商 ==")
        one = sups[0]
        r3 = e.call("rd_export_supplier", {"suppliers": [one], "out_dir": OUT_DIR})
        d3 = data_of(r3)
        chk("单供应商导出成功", d3.get("ok") is True)
        chk("只生成 1 个文件", len(d3.get("files") or []) == 1,
            str([os.path.basename(x) for x in d3.get("files") or []]))
        chk("空选择被拒（不生成任何文件）",
            data_of(e.call("rd_export_supplier", {"suppliers": [], "out_dir": OUT_DIR}))
            .get("ok") is not True)
    finally:
        e.close()

    print(f"\n通过 {len(_ok)} / 未通过 {len(_bad)}")
    for b in _bad:
        print(f"  · 未通过：{b}")
    return 1 if _bad else 0


if __name__ == "__main__":
    sys.exit(main())
