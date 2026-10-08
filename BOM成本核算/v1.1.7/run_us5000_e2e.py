# -*- coding: utf-8 -*-
"""260727 US5000 sheet 端到端：抽取 -> clean_single_excel(总览) -> 与成本分析列逐格比对"""
import os, shutil, time, openpyxl, importlib.util

SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "_run_us5000")
if os.path.isdir(OUT):
    shutil.rmtree(OUT)
os.makedirs(OUT)

# 1) 先看基准列
wb0 = openpyxl.load_workbook(SRC, data_only=True)
ref = [n for n in wb0.sheetnames if "成本分析" in n][0]
ws0 = wb0[ref]
print("=" * 100)
print("### 基准 sheet:", repr(ref))
for r in range(1, ws0.max_row + 1):
    vals = []
    for c in range(1, ws0.max_column + 1):
        v = ws0.cell(row=r, column=c).value
        vals.append("" if v is None else str(v)[:22])
    if any(vals):
        print(f"  r{r:<3}| " + " | ".join(vals))
wb0.close()

# 2) 抽 US5000 成单 sheet 文件
tmp = os.path.join(OUT, "US5000_x.xlsx")
wb = openpyxl.load_workbook(SRC)
for n in list(wb.sheetnames):
    if n != "US5000":
        del wb[n]
wb.save(tmp)
wb.close()
print("\n抽出单 sheet 文件:", os.path.getsize(tmp), "字节")

# 3) 端到端
spec = importlib.util.spec_from_file_location(
    "acc117", r"D:/calculator_python/pythonProject1/account_v1.1.7.py")
m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)
dst = os.path.join(OUT, "out.xlsx")
t0 = time.time()
m.clean_single_excel(tmp, dst, keep_all_prices=True, keep_lowest=False, make_summary=True)
print("clean_single_excel 用时 %.1fs" % (time.time() - t0))

wb2 = openpyxl.load_workbook(dst, data_only=True)
print("输出 sheet:", wb2.sheetnames)
ws = wb2["总览"]
print("\n--- 总览 ---")
for r in range(1, min(ws.max_row, 70) + 1):
    row = [ws.cell(row=r, column=c).value for c in range(1, 6)]
    if any(x is not None for x in row):
        print(f"  r{r:<3}| " + " | ".join("" if x is None else str(x)[:40] for x in row))
wb2.close()

# 4) 比对
BASE = {"PCBA": 357.31249, "包材": 31.03, "辅材": 44.49722, "结构": 176.12,
        "连接器": 96.7812, "铜铝排": 26.64, "线束": 106.12, "总计": 838.50091}
wb3 = openpyxl.load_workbook(dst, data_only=True)
ws3 = wb3["总览"]
def look(label, col=2):
    for r in range(1, ws3.max_row + 1):
        if str(ws3.cell(row=r, column=1).value or "").strip() == label:
            return ws3.cell(row=r, column=col).value
    return None
print("\n=== 与基准逐格比对 ===")
bad = 0
for k, exp in BASE.items():
    got = look(k)
    try:
        ok = abs(float(got) - exp) < 1e-6
    except (TypeError, ValueError):
        ok = False
    if not ok:
        bad += 1
    print(f"  {k:<8} 基准={exp:<12} 脚本={got!r:<16} {'OK' if ok else '❌'}")
cap = look("容量")
print(f"  容量     基准=4800         脚本={cap!r}  {'OK' if cap and abs(float(cap)-4800)<1e-6 else '❌'}")
wb3.close()
print("\n不一致项:", bad)
