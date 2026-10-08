# -*- coding: utf-8 -*-
"""v1.1.8 批量验收：对「原始数据」目录里全部文件勾上「核算总览」跑一遍，
逐份报告 成功/失败、容量、总计、单 WH 成本、未分类行数。

只读输入目录，输出写到本目录 out_batch_v1.1.8/，不动用户的任何文件。

【列序提醒】v1.1.8 重做后总览主表是「品类 / 总价（含税）/ WH成本」三列：
    品类 = 第 1 列(index 0)、总价 = 第 2 列(index 1)、WH成本 = 第 3 列(index 2)。
    取「总计」必须按 index 1 —— 按 index 2 会拿到 WH成本，而无电芯产品的
    WH成本是字符串「/」，float() 一炸就被误判成「不是本模板」而跳过（踩过）。
"""
import importlib.util
import os
import shutil
import sys
import warnings

import openpyxl

warnings.filterwarnings("ignore")

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from overview_eval import read_overview as read_ov_values      # noqa: E402

SRC = os.path.join(r"D:\calculator_python\pythonProject1", "account_v1.1.8.py")
RAW = r"D:\工作\成本核算-脚本版\原始数据"
OUT = os.path.join(HERE, "out_batch_v1.1.8")

spec = importlib.util.spec_from_file_location("acct117", SRC)
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)

os.makedirs(OUT, exist_ok=True)
# 跳过 Excel 打开文件时生成的 ~$ 锁文件，否则 load_workbook 会抛 PermissionError
files = sorted(f for f in os.listdir(RAW)
               if f.lower().endswith(".xlsx") and not f.startswith("~$"))


def read_overview(path):
    """回读生成的总览 sheet：(容量Wh, 总计元, 有金额的品类数, 未分类行数)。

    clean_single_excel 只负责写文件、不返回信息，所以这里独立复核产物本身。

    ★ 必须用 overview_eval 把 SUMIF **活公式**算成值（v1.1.8 起总览主表金额是活公式）。
      用 data_only=True 只会读到 None（文件刚生成、Excel 还没打开过，没有缓存值），
      于是「总计」读成 0、「有金额的品类数」读成 0 —— 表面上一路 OK，其实什么都没验到。
    """
    grid = read_ov_values(path)

    def find_row(want):
        """整行查找标签（不能只看第 1 列，未分类清单之类的宽表也靠它找）。"""
        for r in grid:
            for v in r or []:
                if str(v or "").strip() == want:
                    return r
        return None

    # 【9/24】总览顶部的信息区已按用户要求去掉，「容量(Wh)」不再存在 ——
    #   改为读**底部指标块**的「容量」行（A 列是标签、B 列是值）。
    cap_row = find_row("容量")
    cap = cap_row[1] if cap_row and len(cap_row) > 1 else 0
    tot_row = find_row("总计")
    tot = tot_row[1] if tot_row and len(tot_row) > 1 else 0

    # 主表区：表头「品类」之后到「总计」之前，第 2 列是数值的才算有金额
    cats, started = 0, False
    for r in grid:
        if not r or not str(r[0] or "").strip():
            continue
        nm = str(r[0]).strip()
        if nm == "品类":
            started = True
            continue
        if nm == "总计":
            break
        if started and isinstance(r[1], (int, float)):
            cats += 1

    unmatched = 0
    for r in grid:
        if r and r[0] and str(r[0]).startswith("未分类清单"):
            head = str(r[0])
            if "共" in head:
                unmatched = int(head.split("共")[1].split("行")[0].strip())
    return float(cap or 0), float(tot or 0), cats, unmatched

print("=" * 100)
print(f"v1.1.8 批量验收：{len(files)} 份  ←  {RAW}")
print("=" * 100)
print(f"{'文件':<34}{'结果':<8}{'容量(kWh)':>12}{'总计(元)':>14}{'单WH元/Wh':>12}{'品类':>6}{'未分类':>7}")
print("-" * 100)

rows = []
skipped = []
locked = []
for f in files:
    src, dst = os.path.join(RAW, f), os.path.join(OUT, f)
    if os.path.exists(dst):
        # 只解锁、**不删除**：上一轮可能留下只读副本会让 save 失败；
        # 但删除会触发环境的「批量删除确认」保护，而且 save 本来就会覆盖，没必要删。
        try:
            os.chmod(dst, 0o666)
        except Exception:
            pass
    try:
        m.clean_single_excel(src, dst, False, False, True)
        cap, tot, cats, unmatched = read_overview(dst)
    except ValueError as e:
        # 表头都识别不出来 = 不是这套 ERP 导出模板（如 USB_RJ45 那种封面/物料清单/变更履历），
        # 与 v1.1.8 无关，标「跳过」而不是「失败」。
        print(f"{f[:33]:<34}{'跳过':<8}{str(e)[:60]}")
        skipped.append(f)
        continue
    except PermissionError:
        # 输出文件被别的程序占着 —— 最常见的是「上一轮结果还开在 Excel/WPS 里」。
        # 这不是脚本的问题，标「跳过」而不是「失败」（关掉那个文件再跑即可）。
        print(f"{f[:33]:<34}{'跳过':<8}输出文件被占用（Excel/WPS 还开着？）")
        locked.append(f)
        continue
    except Exception as e:
        print(f"{f[:33]:<34}{'失败':<8}{type(e).__name__}: {str(e)[:60]}")
        rows.append((f, None))
        continue
    kwh = cap / 1000.0
    unit = (tot / cap) if cap > 0 else None
    print(f"{f[:33]:<34}{'OK':<8}{round(kwh, 4):>12}{round(tot, 4):>14}"
          f"{(round(unit, 6) if unit else '-'):>12}{cats:>6}{unmatched:>7}")
    rows.append((f, dict(capacity_wh=cap, total=tot, categories=cats, unmatched=unmatched)))

ok = [r for r in rows if r[1]]
print("-" * 100)
print(f"成功 {len(ok)} / 处理 {len(rows)} / 跳过 {len(skipped) + len(locked)}（共 {len(files)} 份）")
if skipped:
    print("跳过（不是这套 ERP 导出模板，v1.1.6 同样处理不了）：")
    for f in skipped:
        print("   -", f)
if locked:
    print(f"跳过 {len(locked)} 份：输出文件正被别的程序占用（Excel/WPS 开着上一轮结果），关掉后重跑即可：")
    for f in locked:
        print("   -", f)
no_cap = [f for f, i in ok if i["capacity_wh"] <= 0]
if no_cap:
    print(f"无容量（没识别到电芯，单WH成本为「/」）：{len(no_cap)} 份")
    for f in no_cap:
        print("   -", f)
bad = [f for f, i in ok if i["unmatched"]]
print(f"有未分类行（料品编码在品类映射表里匹配不到）：{len(bad)} 份")
if bad:
    for f, i in ok:
        if i["unmatched"]:
            print(f"   - {f}：{i['unmatched']} 行")
print(f"输出目录：{OUT}")

# 防退化：总览金额是活公式，一旦求值器没接上，读出来会全 0 —— 表面上一路 OK，其实没验到。
# 所以「一个品类都没读到金额」直接算失败（正常每份至少 PCBA/包材 之类有几类有值）。
no_cat = [f for f, i in ok if i["categories"] <= 0]
if no_cat:
    print(f"⚠ 一个品类都没读到金额的份数：{len(no_cat)} —— 总览金额没求值出来（活公式没算？）")
    for f in no_cat[:10]:
        print("   -", f)
    print("   历史参考：24 份里应当 0 份，出现即代表总览金额读取退化。")

sys.exit(0 if len(ok) == len(rows) and not no_cat else 1)
