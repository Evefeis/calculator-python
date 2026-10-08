# -*- coding: utf-8 -*-
"""用当前 v1.1.7 端到端跑 US5000 sheet，看现状"""
import os, shutil, openpyxl, importlib.util, traceback

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "_run_us5000")
if os.path.isdir(OUT): shutil.rmtree(OUT)
os.makedirs(OUT)

SRC = r"D:/软件/微信文件/xwechat_files/wxid_pclkqxjt42g322_33ee/msg/file/2026-07/260727-FH PLUS EU-系统BOM(1).xlsx"
tmp = os.path.join(OUT, "US5000_仅此sheet.xlsx")
wb = openpyxl.load_workbook(SRC)
for n in list(wb.sheetnames):
    if n != "US5000":
        del wb[n]
wb.save(tmp); wb.close()
print("已抽出单 sheet 文件:", os.path.getsize(tmp), "字节")

_spec = importlib.util.spec_from_file_location(
    "acc117", r"D:/calculator_python/pythonProject1/account_v1.1.7.py")
m = importlib.util.module_from_spec(_spec); _spec.loader.exec_module(m)

dst = os.path.join(OUT, "out.xlsx")
try:
    r = m.clean_single_excel(tmp, dst, keep_all_prices=True, keep_lowest=False,
                             make_summary=True)
    print("clean_single_excel 返回:", r)
except Exception as e:
    traceback.print_exc(); raise SystemExit(1)

# 回读总览
wb2 = openpyxl.load_workbook(dst, data_only=True)
print("输出 sheet:", wb2.sheetnames)
ws = wb2["总览"]
print("\n--- 总览内容 ---")
for r in range(1, min(ws.max_row, 60) + 1):
    row = [str(ws.cell(row=r, column=c).value) for c in range(1, 6)]
    if any(x != "None" for x in row):
        print(f"  r{r:<3}| " + " | ".join(x if x != "None" else "" for x in row))
wb2.close()
