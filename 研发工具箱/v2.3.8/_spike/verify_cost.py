# -*- coding: utf-8 -*-
"""成本核算「逐格比对」回归：**引擎产物 vs 源码直调产物**。

★ 基准为什么是「源码直调」而不是历史成品（踩过坑，别改回去）
    `D:\\工作\\成本核算-脚本版\\核算后数据\\` 里那批 34 份成品，一度被当成基准。
    但 `diag_cost_baseline.py` 三方对照后真相是：
        引擎产物 E  ==  源码直调 P     （引擎忠实复现 account_v2.9.3 ✓）
        源码直调 P  !=  历史成品 R     （R 的表头是「标准用量 / 生效日期」，
                                        而 v2.9.3 是「实际用量 / 采购时间 / 币种 / 品类」
                                        → R 是**更早的代码版本**跑出来的）
    也就是说 R 不是「这份源码的结果」，拿它当标准只会得出假结论。
    更早一次还因为 `diff_sheets` 的返回值被当成 same 用（判定反了），
    在「0 条差异」时反而打了「✗ 有差异」，白纸黑字的「6/6 一致」完全是假的。
    现在两处都修了：比对函数有 `selfcheck()` 自证能检出差异，基准换成 P。

比对口径（三项，与 Tauri 线的主张一一对应）：
    1. sheet 集合一致
    2. 单元格值一致（数值取 round(6)；公式按公式文本比；日期按字符串比）
    3. 填充色一致（黄 #FFFF00 / 橙 #FFA500 / 蓝 #BDD7EE 的落点必须完全一致）

覆盖矩阵：每份样本 × 4 组处理选项（默认 / 保留所有含税单价 / 按最低价 / 核算总览）。
    「勾了哪些 sheet」取源表里第一张系统 BOM（没有则第一张），
    因为 E 与 P 吃的是同一份源表 + 同一份 sheets 列表，口径天然对齐。

历史成品 R 仍然会顺带比一次，但只作为**跨版本参考**打印，不计入成败。

用法：
    python verify_cost.py                 # 自动挑 3 份样本
    python verify_cost.py -n 5            # 挑 5 份
    python verify_cost.py --file 260901-2PCBA01-20243.xlsx
    python verify_cost.py --no-selfcheck
"""

import argparse
import copy
import json
import os
import subprocess
import threading
import sys
import time

import openpyxl
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
ENGINE_DIR = os.path.join(ROOT, "engine")
sys.path.insert(0, HERE)          # 复用 verify_cost_extra / 自身函数
sys.path.insert(0, ENGINE_DIR)    # loader：直调业务源码当基准
VENV_PY = r"D:\calculator_python\pythonProject1\.venv\Scripts\python.exe"
CFG = r"D:/calculator_python/pythonProject1/cleaner_config.json"

SRC_DIR = r"D:\工作\成本核算-脚本版\原始数据"
REF_DIR = r"D:\工作\成本核算-脚本版\核算后数据"
OUT_DIR = os.path.join(HERE, "out", "cost")

SYS_BOM = "260901-2PCBA01-20243.xlsx"      # 已知的系统 BOM（自检用）

# 认哪些填充色（dump 只记这几个，其余忽略）：
#   成本核算  #FFFF00 替代料 / #FFA500 待核准 / #BDD7EE PCBA
#   二供识别  #FFF3CD 硬件「否」行 / #DDEBF7 表头 / #E2EFDA 总览
# 两个工具共用这份 dump 工具，所以取并集。
FILL_WATCH = ("FFFF00", "FFA500", "BDD7EE",
              "FFF3CD", "DDEBF7", "E2EFDA")


# ------------------------------------------------------------------ 引擎

class Engine:
    def __init__(self, debug=False, exe=None):
        env = dict(os.environ)
        env["PYTHONIOENCODING"] = "utf-8"
        env["PYTHONUTF8"] = "1"
        env["PYTHONUNBUFFERED"] = "1"
        if debug:
            env["RD_ENGINE_DEBUG"] = "1"
        self.logs = []
        self._id = 0
        # exe 给了就跑打包后的 dist/engine.exe（验「装进去的那份」），否则跑源码引擎
        cmdline = [exe] if exe else [VENV_PY, os.path.join(ENGINE_DIR, "engine_main.py")]
        self.p = subprocess.Popen(
            cmdline,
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

    def close(self):
        try:
            self.p.stdin.close()
            return self.p.wait(timeout=10)
        except Exception:
            self.p.kill()
            return None


# ------------------------------------------------------------------ 读表

def fill_rgb(cell):
    try:
        f = cell.fill
        if f is None or not f.fill_type:
            return None
        rgb = getattr(f.fgColor, "rgb", None)
        if isinstance(rgb, str) and len(rgb) >= 6:
            return rgb[-6:].upper()
    except Exception:
        pass
    return None


def dump(path, max_rows=None):
    """把工作簿读成 {sheet: {"rows":[[v]], "fills":{"r,c":RGB}}}。

    带公式的 sheet 用 data_only=False 读，保证公式文本可比（openpyxl 写的
    SUMIF 没有缓存值，用 data_only=True 会全变 None）。
    """
    wb = openpyxl.load_workbook(path, data_only=False)
    out = {}
    try:
        for sn in wb.sheetnames:
            ws = wb[sn]
            nrow = ws.max_row if max_rows is None else min(ws.max_row or 0, max_rows)
            ncol = ws.max_column or 0
            rows = []
            fills = {}
            for r in range(1, nrow + 1):
                row = []
                for c in range(1, ncol + 1):
                    cell = ws.cell(row=r, column=c)
                    row.append(cell.value)
                    rgb = fill_rgb(cell)
                    if rgb in FILL_WATCH:
                        fills[f"{r},{c}"] = rgb
                rows.append(row)
            out[sn] = {"rows": rows, "fills": fills}
    finally:
        wb.close()
    return out


def norm(v):
    """归一化：数值取 round(6)，其余转字符串去空白。"""
    if v is None:
        return ""
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return round(float(v), 6)
    if isinstance(v, str):
        s = v.strip()
        # 纯数字字符串也当数字比（Excel 里 1 与 "1" 混用很常见）
        try:
            return round(float(s), 6)
        except Exception:
            return s
    return str(v)


def diff_sheets(a, b, max_report=6):
    """比较两个 dump。

    ★ 返回 `(has_diff, diffs)` —— 第一个是**是否有差异**（True = 不一致）。
    调用处必须写 `if not has_diff: ✓`。这里特意用 has_diff 这个名字而不是 same：
    早先调用处误当成 same 用，判定整个反了（0 条差异时反而报「✗ 有差异」），
    白纸黑字的「一致」结论是假的。测差异的函数自己先要有测试 —— 见 selfcheck()。
    """
    diffs = []
    sa, sb = set(a), set(b)
    if sa != sb:
        diffs.append(f"sheet 集合不同：仅左={sorted(sa - sb)} 仅右={sorted(sb - sa)}")
    for sn in sorted(sa & sb):
        ra, rb = a[sn]["rows"], b[sn]["rows"]
        if len(ra) != len(rb):
            diffs.append(f"[{sn}] 行数不同：{len(ra)} vs {len(rb)}")
        ncell = 0
        first = []
        for i in range(min(len(ra), len(rb))):
            for j in range(max(len(ra[i]), len(rb[i]))):
                va = norm(ra[i][j] if j < len(ra[i]) else None)
                vb = norm(rb[i][j] if j < len(rb[i]) else None)
                if va != vb:
                    ncell += 1
                    if len(first) < max_report:
                        first.append(
                            f"{get_column_letter(j + 1)}{i + 1}: {va!r} → {vb!r}")
        if ncell:
            diffs.append(f"[{sn}] {ncell} 个单元格值不同；例：" + " | ".join(first))
        fa, fb = a[sn]["fills"], b[sn]["fills"]
        if fa != fb:
            only_a = {k: v for k, v in fa.items() if fb.get(k) != v}
            only_b = {k: v for k, v in fb.items() if fa.get(k) != v}
            diffs.append(
                f"[{sn}] 填充色落点不同：左独有 {len(only_a)} 处 {list(only_a.items())[:4]}；"
                f"右独有 {len(only_b)} 处 {list(only_b.items())[:4]}")
    return bool(diffs), diffs


def changed_sheets(src_dump, ref_dump):
    """源表 vs 历史成品：值有变化的 sheet = 当年真被勾选核算的 sheet。"""
    picked = []
    for sn in src_dump:
        if sn not in ref_dump:
            continue
        a, b = src_dump[sn]["rows"], ref_dump[sn]["rows"]
        same = len(a) == len(b)
        if same:
            for i in range(len(a)):
                if len(a[i]) != len(b[i]):
                    same = False
                    break
                for j in range(len(a[i])):
                    if norm(a[i][j]) != norm(b[i][j]):
                        same = False
                        break
                if not same:
                    break
        if not same:
            picked.append(sn)
    return picked


def selfcheck():
    """测「测差异的函数」本身 —— 造已知差异，确认它真的能看出来。

    没有这一步，`has_diff` 恒为 False 也会被当成「全部一致」，
    是这类逐格比对脚本最危险的失效方式（静默假通过）。
    """
    print("=== 比对函数自检 ===")
    src = os.path.join(SRC_DIR, SYS_BOM if os.path.exists(
        os.path.join(SRC_DIR, SYS_BOM)) else sorted(
        f for f in os.listdir(SRC_DIR) if f.lower().endswith(".xlsx"))[0])
    d = dump(src)
    ok = True

    has_diff, diffs = diff_sheets(d, d)
    print(f"  {'✓' if not has_diff else '✗'} 同一份 dump 互比 → 无差异")
    ok &= not has_diff

    import copy
    e = copy.deepcopy(d)
    sn = sorted(e)[0]
    e[sn]["rows"][1][0] = "★被改过的值"
    has_diff, diffs = diff_sheets(d, e)
    print(f"  {'✓' if has_diff else '✗'} 改一个单元格的值 → 能检出（{len(diffs)} 条）")
    ok &= has_diff

    e2 = copy.deepcopy(d)
    e2[sn]["fills"]["1,1"] = "FFFF00"
    if d[sn]["fills"].get("1,1") == "FFFF00":
        e2[sn]["fills"]["1,1"] = "FFA500"
    has_diff, _ = diff_sheets(d, e2)
    print(f"  {'✓' if has_diff else '✗'} 改一处的填充色 → 能检出")
    ok &= has_diff

    e3 = copy.deepcopy(d)
    e3["_凭空多出来的sheet"] = {"rows": [], "fills": {}}
    has_diff, _ = diff_sheets(d, e3)
    print(f"  {'✓' if has_diff else '✗'} sheet 集合不同 → 能检出")
    ok &= has_diff

    print("  → 自检" + ("通过\n" if ok else "**失败**（比对结果不可信）\n"))
    return ok


def _direct_output(m, src, out_dir, name, sheets, multi, combo):
    """源码直调 `process_excel_auto` —— 这就是本脚本的**基准**。"""
    os.makedirs(out_dir, exist_ok=True)
    p = os.path.join(out_dir, name)
    if os.path.exists(p):
        os.remove(p)
    m._LOG_CALLBACK["fn"] = None      # 直调时别往协议日志里灌
    m.process_excel_auto(src, p, list(sheets), multi, {}, *combo)
    return p


# 处理选项矩阵：keep_all_prices / keep_lowest / make_summary
COMBOS = [
    ("默认",         (False, False, False)),
    ("保留所有含税单价", (True,  False, False)),
    ("按最低价核算",    (False, True,  False)),
    ("核算总览",       (False, False, True)),
]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("-n", type=int, default=3, help="比对几份样本")
    ap.add_argument("--file", default=None, help="指定单个源文件名")
    ap.add_argument("--max-rows", type=int, default=None, help="每 sheet 最多比多少行")
    ap.add_argument("--no-selfcheck", action="store_true", help="跳过比对函数自检")
    args = ap.parse_args()

    if not args.no_selfcheck and not selfcheck():
        print("比对函数自检失败，后面的结论没有意义，先修工具。")
        return 2

    cfg = json.load(open(CFG, encoding="utf-8"))
    price_dbs = cfg.get("price_db_list") or []
    usd_rate = float(cfg.get("usd_exchange_rate") or 7.20)
    print(f"价格库 {len(price_dbs)} 份 · 汇率 {usd_rate}")

    if args.file:
        jobs = [args.file]
    else:
        cands = sorted(
            f for f in os.listdir(REF_DIR)
            if f.lower().endswith((".xlsx", ".xlsm"))
            and os.path.exists(os.path.join(SRC_DIR, f))
        )
        jobs = cands[: args.n]
    print(f"待比对 {len(jobs)} 份 × {len(COMBOS)} 组选项：{jobs}\n")

    from loader import load_module
    m = load_module("wb_cost_base", "account_v2.9.3.py")
    multi = m.load_multi_price_dicts(price_dbs, usd_rate=usd_rate) if price_dbs else []

    os.makedirs(OUT_DIR, exist_ok=True)
    eng = Engine()
    ok_all, bad_all, ref_note = [], [], []

    try:
        for name in jobs:
            src = os.path.join(SRC_DIR, name)
            ref = os.path.join(REF_DIR, name)
            print(f"===== {name} =====")

            insp = eng.call("cost_inspect", {"path": src})
            sh = insp.get("sheets") or []
            sys_boms = [s["name"] for s in sh if s.get("bom_type") == "system"]
            sheets = sys_boms[:1] or [sh[0]["name"]]
            print(f"  核算 sheet：{sheets}")

            for tag, combo in COMBOS:
                e_dir = os.path.join(OUT_DIR, "E")
                p_dir = os.path.join(OUT_DIR, "P")
                t0 = time.time()
                eng.logs.clear()
                data = eng.call("cost_clean", {
                    "files": [src], "out_dir": e_dir,
                    "price_db_list": price_dbs, "usd_rate": usd_rate,
                    "keep_all_prices": combo[0], "keep_lowest": combo[1],
                    "make_summary": combo[2],
                    # ★ 这里必须显式打开：本脚本的基准是「源码直调」，而源码总会写出
                    #   「品类」列。引擎侧默认 output_category=false（会把这列摘掉），
                    #   不打开就变成"拿删过列的产物比没删的基准"，满屏假差异。
                    "output_category": True,
                    "sheets": {src: sheets}, "col_map": {},
                })
                dt = time.time() - t0
                if not data.get("ok"):
                    print(f"  ✗ [{tag}] 引擎没产出：{data.get('errors')} {data.get('skipped')}")
                    bad_all.append(f"{name}/{tag} 无产出")
                    continue
                p_path = _direct_output(m, src, p_dir, name, sheets, multi, combo)

                has_diff, diffs = diff_sheets(dump(os.path.join(e_dir, name), args.max_rows),
                                              dump(p_path, args.max_rows))
                label = f"{name} / {tag}"
                if not has_diff:
                    print(f"  ✓ [{tag}] 引擎 == 源码直调（{dt:.1f}s）")
                    ok_all.append(label)
                else:
                    print(f"  ✗ [{tag}] 有差异（{len(diffs)} 条）：")
                    for d in diffs[:5]:
                        print(f"        {d}")
                    bad_all.append(label)

            # 历史成品只作跨版本参考（R 是更早的代码版本，见文件头注释）
            if os.path.exists(ref):
                has_diff, diffs = diff_sheets(dump(ref, args.max_rows),
                                              dump(os.path.join(OUT_DIR, "P", name), args.max_rows))
                ref_note.append(
                    f"{name}：{'与历史成品一致' if not has_diff else '与历史成品不同（预期，R 为更早代码版本）'}"
                    + ("" if not has_diff else " —— " + diffs[0]))
            print()
    finally:
        eng.close()

    print(f"===== 汇总：{len(ok_all)} 通过 / {len(bad_all)} 失败 =====")
    for b in bad_all:
        print("  失败：" + b)
    if ref_note:
        print("\n----- 与历史成品的对照（仅参考，不计入成败）-----")
        for r in ref_note:
            print("  " + r)
    return 1 if bad_all else 0


if __name__ == "__main__":
    sys.exit(main())
