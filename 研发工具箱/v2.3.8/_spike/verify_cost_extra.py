# -*- coding: utf-8 -*-
"""成本核算：历史成品**比不到**的四条路径的专项验证。

verify_cost.py 拿 Python 线真跑出来的历史成品做逐格比对，但它只覆盖到
「系统 BOM + 手工 BOM，keep_all_prices=False / keep_lowest=False / make_summary=False」
这一条口径（历史 cleaner_config.json 里 make_summary 就是 False）。下面四件事
在历史成品里根本没有样本，必须另造证据：

    A 多文件     一次丢一个目录（3 份 BOM）→ 逐文件独立核算、产物份数与命名，
                且每份产物与「单独跑这一份」逐格一致（证明文件间不串状态）
    B 核算总览   make_summary=True 才多出的「总览」sheet：结构断言
                + 与**源码直调**（process_excel_auto 直接调用）逐格一致
                （这条同时检验引擎 handler 有没有正确透传 make_summary）
    C 列映射手改 col_map 到底吃不吃 —— 显式填「与自动识别相同」应等价，
                互换料号/价格列应产生不同结果（否则说明 col_map 被忽略）
    D 处理选项   keep_all_prices / keep_lowest 的方向性断言

用法：
    python verify_cost_extra.py            # 全跑
    python verify_cost_extra.py -A -B      # 只跑其中几项
"""

import argparse
import json
import os
import shutil
import subprocess
import threading
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
ENGINE_DIR = os.path.join(ROOT, "engine")
sys.path.insert(0, HERE)
sys.path.insert(0, ENGINE_DIR)

VENV_PY = r"D:\calculator_python\pythonProject1\.venv\Scripts\python.exe"
CFG = r"D:/calculator_python/pythonProject1/cleaner_config.json"

SRC_DIR = r"D:\工作\成本核算-脚本版\原始数据"
REF_DIR = r"D:\工作\成本核算-脚本版\核算后数据"
OUT = os.path.join(HERE, "out", "extra")

SYS_BOM = "260901-2PCBA01-20243.xlsx"      # 已知的系统 BOM（verify_cost.py 的样本之一）


# ------------------------------------------------------------------ 引擎

class Engine:
    def __init__(self, debug=False):
        env = dict(os.environ)
        env["PYTHONIOENCODING"] = "utf-8"
        env["PYTHONUTF8"] = "1"
        env["PYTHONUNBUFFERED"] = "1"
        if debug:
            env["RD_ENGINE_DEBUG"] = "1"
        self.logs = []
        self._id = 0
        self.p = subprocess.Popen(
            [VENV_PY, os.path.join(ENGINE_DIR, "engine_main.py")],
            cwd=ENGINE_DIR, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
            stderr=subprocess.PIPE, env=env, text=True, encoding="utf-8", bufsize=1,
        )
        # ★ stderr 必须持续读：引擎把业务 print 重定向到 stderr，没人读的话
        #   写满一管（64KB）引擎就阻塞在 write 上 —— 表现为「跑着跑着卡死」。
        #   踩过：keep_lowest 那组日志更多，正好越过 64KB。
        #   Rust 侧同样是独立线程读 stderr 落 engine.log（engine.rs 顶部注释有写）。
        self.stderr_tail = []
        threading.Thread(target=self._drain_stderr, daemon=True).start()

    def _drain_stderr(self):
        try:
            for line in self.p.stderr:
                self.stderr_tail.append(line.rstrip("\n"))
                if len(self.stderr_tail) > 400:
                    del self.stderr_tail[:200]
        except Exception:
            pass

    def stderr_text(self):
        return "\n".join(self.stderr_tail)

    def call(self, cmd, params=None):
        self._id += 1
        rid = str(self._id)
        self.p.stdin.write(json.dumps({"id": rid, "cmd": cmd, "params": params or {}},
                                      ensure_ascii=False) + "\n")
        self.p.stdin.flush()
        for line in self.p.stdout:
            line = line.strip()
            if not line:
                continue
            try:
                ev = json.loads(line)
            except Exception:
                continue
            if ev.get("type") == "log":
                self.logs.append(ev.get("message", ""))
            if ev.get("type") == "done" and str(ev.get("id")) == rid:
                if ev.get("ok"):
                    return ev.get("data")
                raise RuntimeError(ev.get("error", {}).get("message"))
        raise RuntimeError("引擎提前退出")

    def logs_text(self):
        return "\n".join(self.logs)

    def close(self):
        try:
            self.p.stdin.close()
            return self.p.wait(timeout=10)
        except Exception:
            self.p.kill()
            return None


# ------------------------------------------------------------------ 读表（复用 verify_cost）

def dump(path, max_rows=None):
    import verify_cost as VC
    return VC.dump(path, max_rows)


def diff(a, b):
    """返回 (has_diff, diffs) —— 注意是「是否有差异」。"""
    import verify_cost as VC
    return VC.diff_sheets(a, b)


# ------------------------------------------------------------------ 各专项

def case_A_multi(eng, cfg, ok, bad):
    print("===== A 多文件（目录一次丢 3 份）=====")
    src = os.path.join(SRC_DIR, SYS_BOM)
    if not os.path.exists(src):
        bad.append("A 源文件不存在"); print("  ✗ 源文件不存在"); return
    sheets = [s for s in _first_sheets(eng, src)]
    print(f"  源表 sheet：{sheets}")

    in_dir = os.path.join(OUT, "multi_in")
    if os.path.isdir(in_dir):
        shutil.rmtree(in_dir)
    os.makedirs(in_dir)
    names = ["A副本-260901-2PCBA01-20243.xlsx",
             "B副本-260901-2PCBA01-20243.xlsx",
             "C副本-260901-2PCBA01-20243.xlsx"]
    for n in names:
        shutil.copy2(src, os.path.join(in_dir, n))

    out_dir = os.path.join(OUT, "multi_out")
    if os.path.isdir(out_dir):
        shutil.rmtree(out_dir)
    os.makedirs(out_dir)

    smap = {os.path.join(in_dir, n): sheets for n in names}
    t0 = time.time()
    eng.logs.clear()
    data = eng.call("cost_clean", {
        "files": [in_dir],                      # ★ 传目录，顺带验证递归收集
        "out_dir": out_dir,
        "price_db_list": cfg["price_dbs"], "usd_rate": cfg["usd_rate"],
        "sheets": smap, "col_map": {},
    })
    dt = time.time() - t0
    got = [os.path.basename(x["output_path"]) for x in data.get("files") or []]
    chk(ok, bad, len(got) == 3, f"目录递归收集出 3 份并全部产出（实得 {len(got)}）", str(got))
    chk(ok, bad, all(os.path.exists(os.path.join(out_dir, n)) for n in names),
        "三份产物文件都在输出目录里")
    chk(ok, bad, data.get("errors") == [], "没有错误", str(data.get("errors")))
    print(f"  引擎耗时 {dt:.1f}s")

    # 逐文件独立核算：单独跑第一份，产物应与批量里的那一份逐格一致
    solo_dir = os.path.join(OUT, "multi_solo")
    if os.path.isdir(solo_dir):
        shutil.rmtree(solo_dir)
    os.makedirs(solo_dir)
    solo_src = os.path.join(in_dir, names[0])
    eng.logs.clear()
    eng.call("cost_clean", {
        "files": [solo_src], "out_dir": solo_dir,
        "price_db_list": cfg["price_dbs"], "usd_rate": cfg["usd_rate"],
        "sheets": {solo_src: sheets}, "col_map": {},
    })
    same, diffs = diff(dump(os.path.join(solo_dir, names[0])),
                       dump(os.path.join(out_dir, names[0])))
    chk(ok, bad, not same, "批量产物 == 单独跑该份（文件之间不串状态）",
        "" if not same else str(diffs[:3]))
    print()


def case_B_summary(eng, cfg, ok, bad):
    print("===== B 核算总览（make_summary=True）=====")
    src = os.path.join(SRC_DIR, SYS_BOM)
    sheets = _first_sheets(eng, src)

    off_dir = os.path.join(OUT, "sum_off")
    on_dir = os.path.join(OUT, "sum_on")
    for d in (off_dir, on_dir):
        if os.path.isdir(d):
            shutil.rmtree(d)
        os.makedirs(d)

    base = {"files": [src], "price_db_list": cfg["price_dbs"], "usd_rate": cfg["usd_rate"],
            "sheets": {src: sheets}, "col_map": {}}

    eng.logs.clear()
    eng.call("cost_clean", dict(base, out_dir=off_dir))
    eng.logs.clear()
    d_on = eng.call("cost_clean", dict(base, out_dir=on_dir, make_summary=True))
    print(f"  引擎日志（开总览）：{[x for x in eng.logs if '总览' in x]}")

    p_off = os.path.join(off_dir, SYS_BOM)
    p_on = os.path.join(on_dir, SYS_BOM)
    dump_off, dump_on = dump(p_off), dump(p_on)
    ov = [s for s in dump_on if str(s).startswith("总览")]

    chk(ok, bad, not any(str(s).startswith("总览") for s in dump_off),
        "不开总览时不生成「总览」sheet")
    chk(ok, bad, len(ov) == 1, f"开了之后正好多出 1 张「总览」（实得 {ov}）")
    chk(ok, bad, d_on["files"][0].get("has_summary") is True,
        "回包 has_summary=True（前端据此切页签）")
    if not ov:
        print()
        return

    # ① 除总览外，其余 sheet 逐格一致 —— 开总览不改动原有核算逻辑
    a = {k: v for k, v in dump_off.items()}
    b = {k: v for k, v in dump_on.items() if not str(k).startswith("总览")}
    same, diffs = diff(b, a)
    chk(ok, bad, not same, "除总览外逐格与「不开总览」一致（未改动原有逻辑）",
        "" if not same else str(diffs[:3]))

    # ② 总览结构断言
    sn = ov[0]
    rows = dump_on[sn]["rows"]
    flat = "\n".join(" ".join("" if v is None else str(v) for v in r) for r in rows)
    chk(ok, bad, "成本分析" in flat, "总览含标题「成本分析（按品类汇总）」")
    chk(ok, bad, "SUMIF" in flat, "主表金额写成 SUMIF 活公式（改品类即时联动）")
    chk(ok, bad, "品类" in flat, "总览含「品类」列")
    chk(ok, bad, ("WH成本" in flat) or ("wh成本" in flat.lower()),
        "总览含 WH 成本指标")
    chk(ok, bad, "容量" in flat, "总览含「容量」指标")
    chk(ok, bad, len(rows) >= 6, f"总览行数合理（{len(rows)} 行）")

    # ③ 与「源码直调」逐格一致 —— 检验 handler 有没有正确透传 make_summary
    from loader import load_module
    m = load_module("wb_cost_direct", "account_v2.9.3.py")
    direct_dir = os.path.join(OUT, "sum_direct")
    if os.path.isdir(direct_dir):
        shutil.rmtree(direct_dir)
    os.makedirs(direct_dir)
    p_direct = os.path.join(direct_dir, SYS_BOM)
    multi = m.load_multi_price_dicts(cfg["price_dbs"], usd_rate=cfg["usd_rate"]) \
        if cfg["price_dbs"] else []
    try:
        m._LOG_CALLBACK["fn"] = None
    except Exception:
        pass
    m.process_excel_auto(src, p_direct, sheets, multi, {},
                         False, False, True)     # 最后一位 = make_summary
    same2, diffs2 = diff(dump(p_direct), dump(p_on))
    chk(ok, bad, not same2, "引擎产物 == 源码直调 process_excel_auto（flag 透传正确）",
        "" if not same2 else str(diffs2[:4]))
    print()


def case_C_colmap(eng, cfg, ok, bad):
    """col_map 到底吃不吃。

    ★ 设计要点：**不能依赖「自动识别出价格列」**。手工 BOM 的价格列本来就识别不出来
      （原始数据里那批 物料清单 页只有 code_let=J，price_let 是空的）——
      这正是「手工改列映射」这个功能存在的理由。第一版按「自动列非空」挑样本，
      结果一个都不满足，用例直接跳过等于没测。

    改成两条互相独立的断言：
      C1 显式传 col_map  vs  不传 col_map  → **必须结果不同**（证明引擎读了它）
      C2 引擎产物（带 col_map） == 源码直调（带同一个 col_map） → 逐格一致（证明传对了）
    """
    print("===== C 列映射手改（col_map）=====")
    # 候选：非系统 BOM 且列数 ≥3 的 sheet。真正能不能用还要看它会不会被
    # flatten_if_indented 自动展开 —— 展开成功时源码**主动丢弃 col_cfg**
    # （列位已变），那时 col_map 本来就不生效，必须换样本而不是判失败。
    cands = []
    # ★ 首选「合成样本」：`make_manual_bom.py` 造的「非缩进 + 价格列表头不标准」
    #   手工 BOM。原始数据里两份手工 BOM 都是缩进式，会被自动展开而丢弃 col_map，
    #   测不到这条路径（下面仍会走一遍自然候选，找不到就说明只能靠合成样本）。
    synth = os.path.join(HERE, "in", "manual_bom_synth.xlsx")
    if os.path.exists(synth):
        try:
            insp = eng.call("cost_inspect", {"path": synth})
            for s in insp.get("sheets") or []:
                cands.append((synth, s))
        except Exception as e:
            print(f"  · 合成样本探表失败：{e}")
    else:
        print("  · 没有合成样本（先跑 `python make_manual_bom.py`）")

    SKIP_NAME = ("封面", "变更履历", "目录", "说明")
    for name in sorted(f for f in os.listdir(SRC_DIR)
                       if f.lower().endswith((".xlsx", ".xlsm"))):
        src = os.path.join(SRC_DIR, name)
        try:
            insp = eng.call("cost_inspect", {"path": src})
        except Exception:
            continue
        for s in insp.get("sheets") or []:
            if s.get("bom_type") == "system":
                continue
            if any(k in s["name"] for k in SKIP_NAME):
                continue
            if len(s.get("cols") or []) < 5:
                continue
            data_rows = [r for r in (s.get("rows") or [])[1:]
                         if any(v not in (None, "") for v in r)]
            if len(data_rows) < 2:
                continue
            cands.append((src, s))

    target, probe_dir = None, None
    for src, s in cands[:12]:
        sn = s["name"]
        d = os.path.join(OUT, "colmap_probe")
        if os.path.isdir(d):
            shutil.rmtree(d)
        os.makedirs(d)
        eng.logs.clear()
        eng.call("cost_clean", {
            "files": [src], "out_dir": d,
            "price_db_list": cfg["price_dbs"], "usd_rate": cfg["usd_rate"],
            "sheets": {src: [sn]}, "col_map": {},
        })
        tag = [x.strip() for x in eng.logs if "走匹配补价" in x or "展开后按" in x]
        if any("展开后按" in x for x in eng.logs):
            print(f"  · 跳过 {os.path.basename(src)}/[{sn}]：被自动展开，col_map 不适用")
            continue
        target, probe_dir = (src, s), d
        print(f"  样本：{os.path.basename(src)} / [{sn}]　判定={tag}")
        break

    if not target:
        bad.append("C 找不到可用样本")
        print("  ✗ 候选都被自动展开，找不到 col_map 真正生效的样本")
        return
    src, sheet = target
    sn = sheet["name"]
    lets = [c["let"] for c in (sheet.get("cols") or [])]
    labels = {c["let"]: (c.get("label") or "") for c in (sheet.get("cols") or [])}
    code_let = sheet.get("code_let") or lets[0]
    # 价格列：优先带「单价/价」字样的列，否则取一个与料号列不同的列
    price_let = next((L for L in lets if L != code_let and
                      any(k in labels[L] for k in ("单价", "价", "金额"))),
                     next((L for L in lets if L != code_let), ""))
    # 拿来「冒充料号列」的列：优先名称/规格类，它们绝不该被当料号用
    alt_code = next((L for L in lets if L not in (code_let, price_let) and
                     any(k in labels[L] for k in ("名称", "规格", "描述"))),
                    next((L for L in lets if L not in (code_let, price_let)), ""))
    if not (price_let and alt_code):
        bad.append("C 样本列不够")
        print("  ✗ 样本列不够，凑不出映射")
        return
    print(f"  样本：{os.path.basename(src)} / [{sn}]（{len(lets)} 列）")
    print(f"  料号列={code_let}({labels.get(code_let,'')}) "
          f"价格列={price_let}({labels.get(price_let,'')}) "
          f"冒充料号列={alt_code}({labels.get(alt_code,'')})")

    mapping = {sn: {"code_let": code_let, "price_let": price_let, "amount_let": ""}}
    swapped = {sn: {"code_let": alt_code, "price_let": price_let, "amount_let": ""}}

    def run(tag, col_map):
        d = os.path.join(OUT, "colmap_" + tag)
        if os.path.isdir(d):
            shutil.rmtree(d)
        os.makedirs(d)
        eng.logs.clear()
        data = eng.call("cost_clean", {
            "files": [src], "out_dir": d,
            "price_db_list": cfg["price_dbs"], "usd_rate": cfg["usd_rate"],
            "sheets": {src: [sn]}, "col_map": col_map,
        })
        p = os.path.join(d, os.path.basename(src))
        if not os.path.exists(p):
            raise RuntimeError(
                f"[{tag}] 引擎没写出产物 —— errors={data.get('errors')} "
                f"skipped={data.get('skipped')} 日志={eng.logs[-3:]}")
        return p

    p_none = os.path.join(probe_dir, os.path.basename(src))   # 上面探样本时已跑过
    p_map = run("mapped", mapping)
    p_alt = run("alt", swapped)

    d1 = dump(p_map)
    d2 = dump(p_alt)
    print(f"  dump 列数：mapped={len(list(d1[sn]['rows'][0]))} alt={len(list(d2[sn]['rows'][0]))}")

    has_diff, _ = diff(d1, d2)
    chk(ok, bad, has_diff,
        f"料号列 {code_let} → {alt_code}（换列）后结果确实变了（证明引擎读了 col_map）")

    has_diff2, _ = diff(d1, dump(p_none))
    chk(ok, bad, has_diff2,
        "传 col_map vs 不传 col_map 结果不同（col_map 未传时走另一条分支）")

    # C2：引擎 + col_map == 源码直调 + 同一个 col_map
    from loader import load_module
    m = load_module("wb_cost_c", "account_v2.9.3.py")
    multi = m.load_multi_price_dicts(cfg["price_dbs"], usd_rate=cfg["usd_rate"]) \
        if cfg["price_dbs"] else []
    d_dir = os.path.join(OUT, "colmap_direct")
    os.makedirs(d_dir, exist_ok=True)
    p_direct = os.path.join(d_dir, os.path.basename(src))
    m._LOG_CALLBACK["fn"] = None
    m.process_excel_auto(src, p_direct, [sn], multi, mapping, False, False, False)
    has_diff3, diffs3 = diff(dump(p_direct), d1)
    chk(ok, bad, not has_diff3,
        "引擎产物 == 源码直调（同一个 col_map）→ 逐格一致",
        "" if not has_diff3 else str(diffs3[:3]))
    print()


def case_D_options(eng, cfg, ok, bad):
    print("===== D 处理选项方向性 =====")
    src = os.path.join(SRC_DIR, SYS_BOM)
    sheets = _first_sheets(eng, src)

    def run(tag, **flags):
        d = os.path.join(OUT, "opt_" + tag)
        if os.path.isdir(d):
            shutil.rmtree(d)
        os.makedirs(d)
        eng.logs.clear()
        eng.call("cost_clean", dict({
            "files": [src], "out_dir": d,
            "price_db_list": cfg["price_dbs"], "usd_rate": cfg["usd_rate"],
            "sheets": {src: sheets}, "col_map": {},
        }, **flags))
        return os.path.join(d, SYS_BOM)

    def stat(path, sheet):
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=False)
        try:
            ws = wb[sheet]
            hdr = {}
            for c in range(1, (ws.max_column or 0) + 1):
                v = ws.cell(row=1, column=c).value
                if v is not None and str(v).strip():
                    hdr.setdefault(str(v).strip(), c)
            pc = hdr.get("含税单价")
            ac = hdr.get("价税合计")
            priced = 0
            total = 0.0
            amount_filled = 0
            for r in range(2, (ws.max_row or 0) + 1):
                if pc and ws.cell(row=r, column=pc).value not in (None, "", "/"):
                    priced += 1
                if ac:
                    v = ws.cell(row=r, column=ac).value
                    if v not in (None, "", "/"):
                        amount_filled += 1
                    if isinstance(v, (int, float)):
                        total += float(v)
            return priced, total, amount_filled
        finally:
            wb.close()

    p_base = run("base")
    p_keep = run("keepall", keep_all_prices=True)
    p_low = run("lowest", keep_lowest=True)

    n0, t0, a0 = stat(p_base, sheets[0])
    n1, t1, a1 = stat(p_keep, sheets[0])
    n2, t2, a2 = stat(p_low, sheets[0])
    print(f"  含税单价非空行数  基准={n0}  保留所有={n1}  按最低价={n2}")
    print(f"  价税合计非空行数  基准={a0}  保留所有={a1}  按最低价={a2}")
    print(f"  价税合计数值之和  基准={t0:.4f}  保留所有={t1:.4f}  按最低价={t2:.4f}"
          f"（导出时金额多为公式，数值和通常为 0，看上一行即可）")

    chk(ok, bad, n1 >= n0, f"keep_all_prices 不减少已填价的单元格（{n0} → {n1}）")
    chk(ok, bad, n1 > n0 or a1 > a0,
        f"keep_all_prices 确实多留了价（单价 {n0}→{n1} / 金额 {a0}→{a1}）")
    chk(ok, bad, t2 <= t0 + 1e-6,
        f"keep_lowest 的总金额不高于基准（{t0:.2f} → {t2:.2f}）")
    chk(ok, bad, a2 <= a0, f"keep_lowest 不增加填价行数（{a0} → {a2}）")
    print()


# ------------------------------------------------------------------ 小工具

def chk(ok, bad, cond, label, extra=""):
    (ok if cond else bad).append(label)
    print(("  ✓ " if cond else "  ✗ ") + label + (f" —— {extra}" if extra else ""))


def _first_sheets(eng, path):
    """取第一张系统 BOM sheet（没有就取第一张）—— 与 verify_cost 的口径一致。"""
    insp = eng.call("cost_inspect", {"path": path})
    sheets = insp.get("sheets") or []
    sys_boms = [s["name"] for s in sheets if s.get("bom_type") == "system"]
    return sys_boms[:1] or [sheets[0]["name"]]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("-A", action="store_true")
    ap.add_argument("-B", action="store_true")
    ap.add_argument("-C", action="store_true")
    ap.add_argument("-D", action="store_true")
    args = ap.parse_args()
    all_on = not (args.A or args.B or args.C or args.D)

    cfg_raw = json.load(open(CFG, encoding="utf-8"))
    cfg = {
        "price_dbs": cfg_raw.get("price_db_list") or [],
        "usd_rate": float(cfg_raw.get("usd_exchange_rate") or 7.20),
    }
    print(f"参考库 {len(cfg['price_dbs'])} 份 · 汇率 {cfg['usd_rate']}\n")

    os.makedirs(OUT, exist_ok=True)

    # ★ 先测「测差异的函数」本身 —— 没有这一步，比对恒返回「无差异」也看不出来
    import verify_cost as VC
    if not VC.selfcheck():
        print("比对函数自检失败，后面的结论没有意义，先修工具。")
        return 2

    ok, bad = [], []
    eng = Engine()
    try:
        if all_on or args.A:
            case_A_multi(eng, cfg, ok, bad)
        if all_on or args.B:
            case_B_summary(eng, cfg, ok, bad)
        if all_on or args.C:
            case_C_colmap(eng, cfg, ok, bad)
        if all_on or args.D:
            case_D_options(eng, cfg, ok, bad)
    finally:
        eng.close()

    print(f"===== 汇总：{len(ok)} 通过 / {len(bad)} 失败 =====")
    for b in bad:
        print("  失败：" + b)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
