# -*- coding: utf-8 -*-
"""汇总 24 份真实报表里「未分类」的料号，按 5 位前缀族聚合成一份待归类清单。

背景
    v1.1.9 的品类字典是从电池包类报表（260727 那批）校准出来的，只覆盖了
    「电池包内部」的料号。系统 BOM（22M7A / 22M1D 这类整舱/整柜）里还有一整套
    电气件与集成件，前缀是 3SY* / 3EQ* 等，字典里根本没有 —— 于是这些行全进「未分类」。

    程序刻意**不做猜测性归类**（品类归错比缺一类更难被发现），所以先把它们摊出来，
    按前缀族列出金额与样例名称，由人来拍板后再往字典里加。

输出
    D:\\calculator_python\\BOM成本核算\\v1.1.9\\待归类前缀清单.xlsx
"""
import os
import sys
import collections

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from overview_eval import read_overview                       # noqa: E402

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

HERE = os.path.dirname(os.path.abspath(__file__))
OUTDIR = os.path.join(HERE, "out_batch_v1.1.9")
DST = os.path.join(HERE, "待归类前缀清单.xlsx")

# 前缀怎么取：与主程序 lookup_category 的「5 位兜底」同一口径（1 位数字 + 4 位字母）
def prefix5(code):
    c = str(code or "").strip().upper()
    return c[:5] if len(c) >= 5 else c


agg = collections.defaultdict(lambda: {"amt": 0.0, "rows": 0, "names": collections.Counter(),
                                       "files": set()})
n_file = 0
n_scan = 0
for fn in sorted(os.listdir(OUTDIR)):
    # ~$xxx.xlsx 是 Excel/WPS 打开文件时生成的临时锁文件 —— 读它会直接 PermissionError。
    # 输出目录尤其容易中招：用户常常一边开着上一轮结果看、一边重跑脚本。
    if not fn.lower().endswith(".xlsx") or fn.startswith("~$"):
        continue
    n_scan += 1
    g = read_overview(os.path.join(OUTDIR, fn))
    started = False
    got = 0
    for r in g:
        t = str(r[0] or "").strip()
        if t.startswith("未分类清单"):
            started = True
            continue
        # got > 0 这个前置条件很关键：清单第一行下面紧跟的是表头「料品编码」，
        # 它的第 3 列是字符串「金额（含税）」，不加 got>0 会在表头处就 break，
        # 结果是「0 份有未分类行」（踩过）。
        if started and got > 0 and (t.startswith("口径说明") or t.startswith("①") or t.startswith("⚠")
                                    or not isinstance(r[2] if len(r) > 2 else None, (int, float))):
            # 清单结束。9/24 起总览去掉了「口径说明①~⑥」，所以主要靠
            # 「第 3 列必须是金额」来兜底 —— 口径说明行没有金额，天然被挡在外面。
            break
        if not started or not t or t == "料品编码":
            continue
        code, name, amt = t, str(r[1] or "").strip(), r[2]
        pf = prefix5(code)
        a = agg[pf]
        a["rows"] += 1
        a["files"].add(fn)
        if isinstance(amt, (int, float)):
            a["amt"] += amt
        if name:
            a["names"][name] += 1
        got += 1
    if got:
        n_file += 1

print(f"扫了 {n_scan} 份输出，其中 {n_file} 份有未分类行；"
      f"共 {sum(v['rows'] for v in agg.values())} 行、{len(agg)} 个 5 位前缀族")

items = sorted(agg.items(), key=lambda kv: -kv[1]["amt"])

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "待归类前缀"

F_TITLE = Font(name="微软雅黑", size=13, bold=True, color="1F3864")
F_HEAD = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
F_BODY = Font(name="微软雅黑", size=10)
AL_L = Alignment(horizontal="left", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")
FILL_HEAD = PatternFill("solid", fgColor="0066CC")
FILL_IN = PatternFill("solid", fgColor="FFF2CC")          # 黄 = 需要你填
THIN = Side(style="thin", color="BFBFBF")
BD = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

ws["A1"] = "待归类前缀清单 —— 这些料号在「品类映射-成本口径.xlsx」里匹配不到，且源表也没给品类"
ws["A1"].font = F_TITLE
ws.merge_cells("A1:F1")
ws["A2"] = ("程序刻意不做猜测性归类（归错比缺一类更难被发现）。请在 F 列填上成本口径的 11 类之一："
            "PCBA / 包材 / 电气 / 电芯 / 辅材 / 结构 / 连接器 / 铜铝排 / 线束 / 消防 / 集成母排。"
            "填好告诉我，我把它写进字典（走「5位兜底」条目），之后所有报表一次性生效。")
ws["A2"].font = Font(name="微软雅黑", size=9, color="7F7F7F")
ws.merge_cells("A2:F2")
ws["A2"].alignment = AL_L

hdr = ["5 位前缀", "出现行数", "涉及文件数", "金额合计（含税）", "样例料品名称（出现最多的）", "你要定的品类"]
for i, h in enumerate(hdr, 1):
    c = ws.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HEAD, FILL_HEAD, AL_C, BD
ws.freeze_panes = "A5"

r = 5
for pf, v in items:
    sample = " / ".join(n for n, _ in v["names"].most_common(3))
    vals = [pf, v["rows"], len(v["files"]), round(v["amt"], 4), sample, None]
    for i, val in enumerate(vals, 1):
        c = ws.cell(row=r, column=i, value=val)
        c.font, c.border = F_BODY, BD
        c.alignment = AL_C if i in (1, 2, 3, 4) else AL_L
    ws.cell(row=r, column=4).number_format = "#,##0.0000"
    ws.cell(row=r, column=6).fill = FILL_IN
    r += 1

tot = ws.cell(row=r, column=1, value="合计")
tot.font = Font(name="微软雅黑", size=10, bold=True)
ws.cell(row=r, column=2, value=sum(v["rows"] for _, v in items)).font = Font(name="微软雅黑", size=10, bold=True)
c = ws.cell(row=r, column=4, value=round(sum(v["amt"] for _, v in items), 4))
c.font, c.number_format = Font(name="微软雅黑", size=10, bold=True), "#,##0.0000"

for col, w in zip("ABCDEF", (12, 10, 12, 18, 62, 14)):
    ws.column_dimensions[col].width = w
wb.save(DST)
print("已生成", DST)
print()
print(f"{'前缀':<8}{'行数':>6}{'文件':>6}{'金额':>14}  样例")
for pf, v in items:
    print(f"{pf:<8}{v['rows']:>6}{len(v['files']):>6}{round(v['amt'], 2):>14}  "
          + " / ".join(n for n, _ in v["names"].most_common(2))[:52])
