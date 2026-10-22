# -*- coding: utf-8 -*-
"""研发订单清洗 · **多文件合并**专项验证（跑打包版 dist/engine.exe）。

为什么要单独验一条：
    原版 `everyweek_RD_PO.py` 的选文件是 `filedialog.askopenfilenames(...)`，
    标题写得很清楚：「请选择需要清洗的Excel文件（可按住Ctrl/Shift多选）」。
    也就是说**原版就是多选**，而且 main() 里的 `for file_path in file_paths` +
    `collected_data[type].append(...)` 本来就是「多份合并成一份报表」。
    Tauri 版移植时「源文件」错用了单选命令（cmd_pick_input_file），
    用户只能一份一份跑 —— 这是移植漏项，不是新需求。

    ★ 这条改动看着只是换个 picker，错一点却会**静默少数据**：
      少合并了几份、或者把各法人的表覆盖成最后一份，界面截图都看不出来。
      所以这里用**加法断言**卡死：
          一次多份的各类型行数  ==  逐份单独跑的行数之和
      外加导出文件的三条硬指标（末列「交期」/ 交期全空 / 全表黑框 FF000000）。

数据：由 `_spike/in/spike_A_区域总表.xlsx` 拆成本次用例的三份「单 sheet」表 ——
    sheet 名故意写成无意义的 Sheet1，逼引擎走**文件名**判类型（原版口径）。
    ★ 不能拿 `D:\\工作\\每周研发订单处理\\原始数据\\*` 里的真实历史表来跑：
      原版 clean_table() 最后一步是 `filter_by_date(业务日期, days=7)`，
      一个月前的表会被这个 **7 天窗口**全部滤掉（原版如此，不是 bug）——
      真要用真实数据，见 --real 那组断言（专门验这条口径没被改掉）。

用法：
    python verify_rd_multifile.py           # 合成三份，秒级
    python verify_rd_multifile.py --real    # 追加：真实历史表的 7 天窗口口径
"""

import argparse
import json
import os
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
ENGINE = os.path.join(ROOT, "dist", "engine.exe")
SRC = os.path.join(HERE, "in", "spike_A_区域总表.xlsx")
CASE_DIR = os.path.join(HERE, "in", "rd_multi")
OUT_DIR = os.path.join(HERE, "out", "UI_multi")
REAL_DIR = r"D:\工作\每周研发订单处理\原始数据"
CREATE_NO_WINDOW = 0x08000000

TYPES = ["上海", "合肥委外", "仪征委外"]

_ok, _bad = [], []


def chk(name, cond, detail=""):
    (_ok if cond else _bad).append(name)
    print(f"  [{'OK' if cond else 'NG'}] {name}" + (f" —— {detail}" if detail else ""))
    return cond


# --------------------------------------------------------------- 造用例数据

def build_cases():
    """把多 sheet 样本拆成三份「文件名判类型」的单 sheet 表。"""
    import pandas as pd

    os.makedirs(CASE_DIR, exist_ok=True)
    out = []
    xl = pd.ExcelFile(SRC)
    for t in TYPES:
        if t not in xl.sheet_names:
            raise SystemExit(f"样本里没有 sheet「{t}」：{xl.sheet_names}")
        # skiprows=1 是原版口径：第 1 行是表题、第 2 行才是表头
        df = pd.read_excel(SRC, sheet_name=t, skiprows=1)
        df["业务日期"] = [
            time.strftime("%Y.%-m.%-d") if os.name != "nt" else time.strftime("%Y.%m.%d")
        ] * len(df)      # 落在 7 天窗口内，否则会被原版口径滤空
        path = os.path.join(CASE_DIR, f"PurchaseOrder20261016{t}.xlsx")
        with pd.ExcelWriter(path, engine="openpyxl") as w:
            pd.DataFrame([[f"{t} 采购订单（测试）"]]).to_excel(
                w, sheet_name="Sheet1", index=False, header=False)
            df.to_excel(w, sheet_name="Sheet1", index=False, startrow=1)
        out.append((t, path))
        print(f"  · {os.path.basename(path)}  {len(df)} 行")
    return out


# --------------------------------------------------------------- 引擎调用

def call_rd(files, output_name, timeout=600):
    req = {"id": "1", "cmd": "rd_clean",
           "params": {"files": files, "out_dir": OUT_DIR, "output_name": output_name}}
    p = subprocess.Popen([ENGINE], stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                         stderr=subprocess.PIPE, text=True, encoding="utf-8",
                         errors="replace", bufsize=1, creationflags=CREATE_NO_WINDOW)
    p.stdin.write(json.dumps(req, ensure_ascii=False) + "\n")
    p.stdin.flush()

    result, logs = None, []
    deadline = time.time() + timeout
    while time.time() < deadline:
        line = p.stdout.readline()
        if not line:
            break
        line = line.strip()
        if not line:
            continue
        try:
            msg = json.loads(line)
        except Exception:
            continue
        if msg.get("type") == "log":
            logs.append(msg.get("text") or msg.get("message") or "")
        elif msg.get("type") in ("done", "error") and str(msg.get("id")) == "1":
            result = msg
            break
    try:
        p.stdin.close()
    except Exception:
        pass
    try:
        p.wait(timeout=30)
    except Exception:
        p.kill()
    if result is None:
        raise SystemExit(f"引擎没有回包\n  日志尾部：{logs[-6:]}")
    return result, logs


def data_of(resp):
    """协议层 ok=True 不代表业务成功 —— 业务失败时 data 里才是 {"ok": false}。
    这里必须取 data，不能取外层 ok（取外层会假绿）。"""
    return resp.get("data") or {}


def sheets_of(resp):
    return {s["name"]: s["rows"] for s in data_of(resp).get("sheets") or []}


# --------------------------------------------------------------- 主流程

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--real", action="store_true",
                    help="追加：真实历史表的 7 天窗口口径（原版行为，慢）")
    args = ap.parse_args()

    if not os.path.exists(ENGINE):
        raise SystemExit(f"找不到引擎：{ENGINE}")
    os.makedirs(OUT_DIR, exist_ok=True)

    print("== 用例数据（由 _spike/in 样本拆出）==")
    cases = build_cases()
    files = [p for _, p in cases]
    print()

    # 对照组：逐份单独跑
    print("== 对照组：逐份单独清洗 ==")
    single = {}
    for t, p in cases:
        t0 = time.time()
        resp, _ = call_rd([p], f"_single_{t}.xlsx")
        chk(f"单份「{t}」清洗成功", data_of(resp).get("ok") is True,
            str(data_of(resp).get("message") or "")[:60])
        got = sheets_of(resp)
        for k, v in got.items():
            single[k] = single.get(k, 0) + v
        print(f"      → {got}  （{time.time() - t0:.1f}s）")
    print(f"  逐份累加：{single}\n")

    # 实验组：一次多份（界面上多选后的真实请求）
    print("== 实验组：一次给 3 份（= 界面多选后的请求）==")
    t0 = time.time()
    resp, logs = call_rd(files, "研发订单_多文件合并.xlsx")
    d = data_of(resp)
    merged = sheets_of(resp)
    out_path = d.get("output_path") or ""
    print(f"  合并结果：{merged}  （{time.time() - t0:.1f}s）")
    print(f"  导出文件：{out_path}\n")

    print("== 断言 ==")
    chk("多文件清洗成功", d.get("ok") is True, str(d.get("message") or "")[:80])
    chk("导出文件存在", bool(out_path) and os.path.exists(out_path),
        f"{os.path.getsize(out_path) / 1024:.0f} KB"
        if out_path and os.path.exists(out_path) else "未生成")
    chk("类型集合一致", set(merged) == set(single),
        f"合并 {sorted(merged)} / 逐份 {sorted(single)}")
    for k in sorted(set(merged) | set(single)):
        chk(f"「{k}」行数 = 逐份之和", merged.get(k, 0) == single.get(k, 0),
            f"{merged.get(k, 0)} vs {single.get(k, 0)}")
    chk("总行数 = 逐份之和", sum(merged.values()) == sum(single.values()),
        f"{sum(merged.values())} vs {sum(single.values())}")

    # 每份都必须在日志里留下「读取 X」—— 防某份被静默跳过
    joined = "\n".join(logs)
    for t, p in cases:
        chk(f"日志里读过 {os.path.basename(p)}", os.path.basename(p) in joined)

    # 导出文件硬指标（引擎自检结果 + 这里再核一遍关键两项）
    items = (d.get("check") or {}).get("items") or []
    bad = [i for i in items if not i.get("ok")]
    chk("回读校验全部通过", bool(items) and not bad,
        f"{len(items) - len(bad)}/{len(items)}"
        + (f"，未过：{[b.get('rule') for b in bad]}" if bad else ""))
    chk("末列为「交期」", any(i.get("rule") == "末列为「交期」" and i.get("ok") for i in items))
    chk("交期列全空", any(i.get("rule") == "交期列全空" and i.get("ok") for i in items))

    # 单份仍可用（向后兼容：老的自检串就是单文件）
    print("\n== 兼容性：只给一份 ==")
    one1, _ = call_rd([files[0]], "研发订单_单文件.xlsx")
    one2, _ = call_rd([files[0]], "_single_again.xlsx")
    chk("单份请求成功", data_of(one1).get("ok") is True)
    chk("单份两次结果一致", sheets_of(one1) == sheets_of(one2),
        f"{sheets_of(one1)} vs {sheets_of(one2)}")

    # 真实历史表：7 天窗口口径（原版行为，不是 bug）
    if args.real:
        print("\n== 口径复核：真实历史表（>7 天）应被滤空 ==")
        weeks = sorted(d for d in os.listdir(REAL_DIR)
                       if os.path.isdir(os.path.join(REAL_DIR, d)) and d.isdigit())
        if not weeks:
            chk("找到真实历史数据", False, REAL_DIR)
        else:
            d0 = os.path.join(REAL_DIR, weeks[-1])
            hit = [os.path.join(d0, f) for f in sorted(os.listdir(d0))
                   if "上海" in f]
            r, _ = call_rd(hit[:1], "历史数据.xlsx")
            dd = data_of(r)
            chk("历史表返回「无有效数据」（原版 7 天窗口口径）",
                dd.get("ok") is False and dd.get("reason") == "empty",
                f"ok={dd.get('ok')} reason={dd.get('reason')}")

    print(f"\n通过 {len(_ok)} / 未通过 {len(_bad)}")
    for b in _bad:
        print(f"  · 未通过：{b}")
    return 1 if _bad else 0


if __name__ == "__main__":
    sys.exit(main())
