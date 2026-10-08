# -*- coding: utf-8 -*-
"""
把「品类判定不一致」的物料逐条筛出来，生成一份可人工复核的 Excel。

两份来源：
  ① 260727 文件里的 US5000 sheet —— 它自带 ERP 填好的「分类」列（13 列模板），
     拿它当权威值，比对「本程序品类字典」判出来的结果。
  ② 同一文件里的人工维护表 PACK-EU-EVE-非加热20010-带消防(12g) —— 工程师手填的
     「品类」列（第 7 列），同样拿来比对字典。

产出：品类分歧清单.xlsx
  · 说明
  · ① US5000-分类列vs字典
  · ② 人工表-手填vs字典
  · ③ 按料号汇总
"""
import os
import importlib.util
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import OrderedDict

HERE = os.path.dirname(os.path.abspath(__file__))
MAIN_PY = r"D:\calculator_python\pythonProject1\account_v1.1.7.py"
SRC = r"D:\软件\微信文件\xwechat_files\wxid_pclkqxjt42g322_33ee\msg\file\2026-07\260727-FH PLUS EU-系统BOM(1).xlsx"
OUT = os.path.join(HERE, "品类分歧清单.xlsx")

_spec = importlib.util.spec_from_file_location("acc117", MAIN_PY)
m = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(m)
entries = m.load_category_dict()
DICT_PATH = m.find_category_dict()
KNOWN = list(m.CATEGORY_FIXED_ORDER)


def norm(v):
    """把品类名归一到统一叫法（结构件→结构、电池→电芯、铜排→铜铝排）"""
    if v is None:
        return None
    s = str(v).strip()
    if not s:
        return None
    return m.CATEGORY_NAME_ALIAS.get(s, s)


def num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").strip()
    if not s or s.startswith("#") or s == "/":
        return None
    try:
        return float(s)
    except ValueError:
        return None


wb_src = openpyxl.load_workbook(SRC, data_only=True)

# ---------- ① US5000：表内「分类」列 vs 字典 ----------
rows1 = []
ws = wb_src["US5000"]
for r in range(2, ws.max_row + 1):
    code = ws.cell(row=r, column=3).value
    if code is None:
        continue
    code = str(code).strip()
    if not code:
        continue
    sheet_cat = norm(ws.cell(row=r, column=5).value)
    dict_cat = norm(m.lookup_category(entries, code))
    if sheet_cat == dict_cat:
        continue
    rows1.append(dict(
        r=r, code=code, name=str(ws.cell(row=r, column=6).value or "").strip(),
        spec=str(ws.cell(row=r, column=7).value or "").strip(),
        typ=str(ws.cell(row=r, column=4).value or "").strip(),
        lvl=ws.cell(row=r, column=1).value,
        amt=num(ws.cell(row=r, column=13).value),
        sheet=sheet_cat, dic=dict_cat,
        kind="字典未匹配" if dict_cat is None else "品类不同",
    ))

# ---------- ② 人工表：手填「品类」列 vs 字典 ----------
rows2 = []
MANUAL_SHEET = "PACK-EU-EVE-非加热20010-带消防(12g)"
ws2 = wb_src[MANUAL_SHEET]
for r in range(3, ws2.max_row + 1):
    code = ws2.cell(row=r, column=6).value
    if code is None:
        continue
    code = str(code).strip()
    if not code:
        continue
    hand_raw = ws2.cell(row=r, column=7).value
    if hand_raw is None or not str(hand_raw).strip():
        continue
    hand = norm(hand_raw)
    if hand not in KNOWN:       # 手填值不是 11 类之一，不参与比对
        continue
    dic = norm(m.lookup_category(entries, code))
    if hand == dic:
        continue
    rows2.append(dict(
        r=r, code=code, name=str(ws2.cell(row=r, column=8).value or "").strip(),
        spec=str(ws2.cell(row=r, column=9).value or "").strip(),
        price=num(ws2.cell(row=r, column=14).value),
        amt=num(ws2.cell(row=r, column=15).value),
        sheet=hand, dic=dic,
        kind="字典未匹配" if dic is None else "品类不同",
    ))

# ② 里同一料号可能重复出现（两颗模组各一行），按料号去重展示
seen2 = OrderedDict()
for x in rows2:
    seen2.setdefault(x["code"], x)
rows2_uniq = list(seen2.values())

# ---------- ④ 同一前缀内部混用（前缀法的硬天花板） ----------
# 按「编码前 7 位」分组，看哪些前缀下面同时出现过 ≥2 个品类 ——
# 这类前缀靠前缀规则根本没法一刀切，必须逐条完整编码定。
def matched_rule(code):
    c = str(code or "").strip().upper()
    for pre, cat in entries:
        if c.startswith(pre):
            return pre
    return None


def code7(code):
    s = str(code or "").strip().upper()
    return s.split("-")[0] if "-" in s else s


pfx = OrderedDict()   # 7位前缀 -> [字典命中规则, {品类: [料号]}, {出处}]
for x in rows1 + rows2:
    p7 = code7(x["code"])
    rec = pfx.setdefault(p7, [matched_rule(x["code"]) or "(无规则)", OrderedDict(), set()])
    rec[1].setdefault(x["sheet"] or "(空)", []).append(x["code"])
    rec[2].add("US5000 分类列" if x in rows1 else "人工表手填")

mixed = OrderedDict((p, rec) for p, rec in pfx.items() if len(rec[1]) >= 2)
solo = OrderedDict((p, rec) for p, rec in pfx.items() if len(rec[1]) < 2)

# ---------- ③ 按料号汇总 ----------
agg = OrderedDict()
for x in rows1:
    key = x["code"]
    rec = agg.setdefault(key, dict(code=key, name=x["name"], spec=x["spec"],
                                   src=set(), sheet=x["sheet"], dic=x["dic"],
                                   amt=0.0, cnt=0))
    rec["src"].add("US5000 分类列")
    rec["amt"] += (x["amt"] or 0.0)
    rec["cnt"] += 1
for x in rows2:
    key = x["code"]
    rec = agg.setdefault(key, dict(code=key, name=x["name"], spec=x["spec"],
                                   src=set(), sheet=x["sheet"], dic=x["dic"],
                                   amt=0.0, cnt=0))
    rec["src"].add("人工表手填品类")
    rec["amt"] += (x["amt"] or 0.0)
    rec["cnt"] += 1

wb_src.close()

# ---------- 写报告 ----------
if os.path.exists(OUT):
    os.remove(OUT)
wb = openpyxl.Workbook()

C_HEAD = PatternFill("solid", start_color="0066CC")
C_SUB = PatternFill("solid", start_color="EAF1FB")
C_WARN = PatternFill("solid", start_color="FFF4E5")
C_BAD = PatternFill("solid", start_color="FDECEC")
C_OK = PatternFill("solid", start_color="EAF6EC")
THIN = Side(style="thin", color="BFC9D6")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
F_TITLE = Font(name="微软雅黑", size=13, bold=True, color="1E293B")
F_HEAD = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
F_BODY = Font(name="微软雅黑", size=10, color="1E293B")
F_MONO = Font(name="Consolas", size=10, color="1E293B")
F_NOTE = Font(name="微软雅黑", size=10, color="64748B")
F_BAD = Font(name="微软雅黑", size=10, bold=True, color="A32D2D")
AL_W = Alignment(horizontal="left", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")


def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = C_HEAD
        cell.font = F_HEAD
        cell.alignment = AL_C
        cell.border = BOX


def finish(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"


# ===== 说明 =====
ws0 = wb.active
ws0.title = "说明"
ws0["A1"] = "品类判定分歧清单"
ws0["A1"].font = F_TITLE
lines = [
    "",
    f"数据来源：{os.path.basename(SRC)}",
    f"本程序字典：{DICT_PATH}（共 {len(entries)} 条前缀规则）",
    "",
    "【表①】US5000 sheet 自带 ERP 填好的「分类」列，是权威值；",
    "        拿它比对字典判出来的品类。不一致的 = 字典需要修的地方。",
    f"        共筛出 {len(rows1)} 行不一致，涉及 {len({x['code'] for x in rows1})} 个料号。",
    "",
    "【表②】人工维护表里工程师手填的「品类」列，属于人工作业口径，仅供参考；",
    "        两者不一致时不一定是谁错，需要人工判断。",
    f"        共筛出 {len(rows2_uniq)} 个料号不一致（{MANUAL_SHEET}）。",
    "",
    "【表③】按料号汇总，附「涉及金额」，可用来判断优先级。",
    "",
    "关于两个来源本身的口径差异（不是本程序的问题，供参考）：",
    "  · 「结构件」与「结构」是同一类的新旧叫法；「电池」与「电芯」同理；",
    "    报告里已统一归一到新叫法（结构 / 电芯 / 铜铝排）后再比对。",
    "  · 人工表里 5STAS05 / 5STAS08 / 5STPT02 / 5STPT03 这几个前缀既有填「结构」的",
    "    也有填「辅材」的，同一个前缀下两种叫法都出现过 —— 这类没法靠前缀一刀切。",
]
for i, t in enumerate(lines, 2):
    ws0.cell(row=i, column=1, value=t).font = F_NOTE if t else F_NOTE
ws0.column_dimensions["A"].width = 110
ws0.sheet_view.showGridLines = False

# ===== ① =====
ws1 = wb.create_sheet("① US5000-分类列vs字典")
h1 = ["行号", "料品编码", "料品名称", "规格", "子项类型", "展开级别",
      "价税合计", "US5000「分类」列", "本程序字典", "差异类型"]
ws1.append(h1)
style_header(ws1, 1, len(h1))
for x in rows1:
    ws1.append([x["r"], x["code"], x["name"], x["spec"], x["typ"], x["lvl"],
                x["amt"], x["sheet"] or "(空)", x["dic"] or "(未匹配)", x["kind"]])
for r in range(2, ws1.max_row + 1):
    for c in range(1, len(h1) + 1):
        cell = ws1.cell(row=r, column=c)
        cell.font = F_MONO if c == 2 else F_BODY
        cell.border = BOX
        cell.alignment = AL_R if c == 7 else (AL_C if c in (1, 5, 6, 10) else AL_W)
    ws1.cell(row=r, column=7).number_format = "#,##0.######"
    if ws1.cell(row=r, column=10).value == "字典未匹配":
        ws1.cell(row=r, column=9).font = F_BAD
        ws1.cell(row=r, column=9).fill = C_BAD
    else:
        ws1.cell(row=r, column=9).fill = C_WARN
finish(ws1, [6, 20, 30, 34, 10, 9, 13, 16, 12, 12])

# ===== ② =====
ws2 = wb.create_sheet("② 人工表-手填vs字典")
h2 = ["行号", "物料编码", "品名", "规格", "单价", "总价",
      "手填「品类」", "本程序字典", "差异类型"]
ws2.append(h2)
style_header(ws2, 1, len(h2))
for x in rows2:
    ws2.append([x["r"], x["code"], x["name"], x["spec"], x["price"], x["amt"],
                x["sheet"], x["dic"] or "(未匹配)", x["kind"]])
for r in range(2, ws2.max_row + 1):
    for c in range(1, len(h2) + 1):
        cell = ws2.cell(row=r, column=c)
        cell.font = F_MONO if c == 2 else F_BODY
        cell.border = BOX
        cell.alignment = AL_R if c in (5, 6) else (AL_C if c in (1, 9) else AL_W)
    ws2.cell(row=r, column=5).number_format = "#,##0.####"
    ws2.cell(row=r, column=6).number_format = "#,##0.####"
    if ws2.cell(row=r, column=9).value == "字典未匹配":
        ws2.cell(row=r, column=8).font = F_BAD
        ws2.cell(row=r, column=8).fill = C_BAD
    else:
        ws2.cell(row=r, column=8).fill = C_WARN
finish(ws2, [6, 20, 30, 40, 10, 10, 14, 12, 12])

# ===== ③ =====
ws3 = wb.create_sheet("③ 按料号汇总")
h3 = ["料品编码", "料品名称", "规格", "来源", "来源口径的品类",
      "本程序字典", "出现次数", "涉及金额合计"]
ws3.append(h3)
style_header(ws3, 1, len(h3))
order = sorted(agg.values(), key=lambda x: (x["dic"] is not None, -(x["amt"] or 0)))
for rec in order:
    ws3.append([rec["code"], rec["name"], rec["spec"], "、".join(sorted(rec["src"])),
                rec["sheet"] or "(空)", rec["dic"] or "(未匹配)", rec["cnt"],
                round(rec["amt"], 6)])
for r in range(2, ws3.max_row + 1):
    for c in range(1, len(h3) + 1):
        cell = ws3.cell(row=r, column=c)
        cell.font = F_MONO if c == 1 else F_BODY
        cell.border = BOX
        cell.alignment = AL_R if c in (7, 8) else (AL_C if c == 6 else AL_W)
    ws3.cell(row=r, column=8).number_format = "#,##0.######"
    if ws3.cell(row=r, column=6).value == "(未匹配)":
        ws3.cell(row=r, column=6).font = F_BAD
        ws3.cell(row=r, column=6).fill = C_BAD
finish(ws3, [20, 30, 34, 22, 16, 12, 10, 14])

# ===== ④ =====
ws4 = wb.create_sheet("④ 同前缀内部混用")
h4 = ["编码前 7 位", "字典现在命中的规则", "该前缀下出现过的品类", "举例料号", "出处"]
ws4.append(h4)
style_header(ws4, 1, len(h4))
for p7, (rule, cats, srcs) in list(mixed.items()) + list(solo.items()):
    first = True
    for cat, codes in cats.items():
        ws4.append([p7 if first else "", rule if first else "", cat,
                    "、".join(sorted(set(codes))[:5]),
                    "、".join(sorted(srcs)) if first else ""])
        first = False
for r in range(2, ws4.max_row + 1):
    for c in range(1, len(h4) + 1):
        cell = ws4.cell(row=r, column=c)
        cell.font = F_MONO if c in (1, 2, 4) else F_BODY
        cell.border = BOX
        cell.alignment = AL_W
    ws4.cell(row=r, column=3).fill = C_WARN
    if ws4.cell(row=r, column=1).value:
        ws4.cell(row=r, column=1).fill = C_SUB
finish(ws4, [16, 22, 16, 48, 22])

wb.save(OUT)
print("生成:", OUT, os.path.getsize(OUT), "字节")
print(f"① US5000 不一致 {len(rows1)} 行 / {len({x['code'] for x in rows1})} 个料号")
print(f"② 人工表不一致 {len(rows2_uniq)} 个料号（原始 {len(rows2)} 行）")
print(f"③ 汇总 {len(agg)} 个料号")
print(f"④ 前缀：混用 {len(mixed)} 组 / 单一 {len(solo)} 组")
for p7, (rule, cats, srcs) in list(mixed.items()) + list(solo.items()):
    print(f"   {p7:<12} 字典命中={rule or '(无)':<10} 品类={' / '.join(cats.keys())}  来源={'、'.join(sorted(srcs))}")
print("\n未匹配（字典完全没规则）的料号：")
for rec in order:
    if rec["dic"] is None:
        print(f"  {rec['code']:<18} {rec['name'][:24]:<26} {rec['sheet']:<6} "
              f"金额={rec['amt']}")
