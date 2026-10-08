# -*- coding: utf-8 -*-
"""只读探针：验证「电芯只看标准路径」这条容量规则。

规则 R1：一条电芯行算数，当且仅当「它自己 + 它到根的所有祖先」的 子项类型 都不是「替代」。
对照：
  R0 = 全部电芯行都算（只连乘用量）
  R2 = 按「父件名去掉 _自动线/_手动线 后缀」去重
再看能不能对上各产品的标称容量（根节点名称/规格里写的 kWh 或 度电）。
"""
import os
import re
from openpyxl import load_workbook

OUT = r"D:\工作\成本核算-脚本版\核算后数据"

RE_AH = re.compile(r"(\d+(?:\.\d+)?)\s*Ah", re.I)
RE_V = re.compile(r"(\d+(?:\.\d+)?)\s*V(?!\w)", re.I)
RE_KWH = re.compile(r"(\d+(?:\.\d+)?)\s*kW?[Hh]", re.I)
RE_DU = re.compile(r"(\d+(?:\.\d+)?)\s*度电")
LINEPAT = re.compile(r"[_\-]?(自动线|手动线|半自动线)$")


def read_sheet(ws):
    hd = {str(ws.cell(row=1, column=c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
    if not all(k in hd for k in ("料品编码", "价税合计", "展开级别")):
        return None
    qc = hd.get("实际用量") or hd.get("标准用量")
    rows = []
    for r in range(2, ws.max_row + 1):
        cd = ws.cell(row=r, column=hd["料品编码"]).value
        if cd is None:
            continue
        cd = str(cd).strip()
        if cd == "合计":
            continue
        rows.append(dict(
            r=r,
            lv=ws.cell(row=r, column=hd["展开级别"]).value,
            code=cd,
            name=str(ws.cell(row=r, column=hd["料品名称"]).value or ""),
            spec=str(ws.cell(row=r, column=hd["规格"]).value or ""),
            ttype=str(ws.cell(row=r, column=hd["子项类型"]).value or "").strip() if "子项类型" in hd else "",
            qty=ws.cell(row=r, column=qc).value if qc else None,
            amt=ws.cell(row=r, column=hd["价税合计"]).value,
        ))
    return rows


def ancestors(rows, i):
    ch = []
    for j in range(i - 1, -1, -1):
        lj, li = rows[j]["lv"], rows[i]["lv"]
        if isinstance(lj, (int, float)) and isinstance(li, (int, float)) and lj < li:
            if not ch or ch[-1]["lv"] > lj:
                ch.append(rows[j])
    ch.reverse()
    return ch


def va_of(t, spec_map):
    """返回 (电压, Ah) 或 (None, None)。"""
    m_ah, m_v = RE_AH.findall(t["spec"]), RE_V.findall(t["spec"])
    if m_ah and m_v:
        return float(m_v[0]), float(m_ah[0])
    if t["code"] in spec_map:
        return spec_map[t["code"]]
    # 兜底：规格空 -> 从名称尾部取 Ah，电压按磷酸铁锂 3.2V
    m = re.findall(r"(\d{2,3})\s*$", t["name"].strip())
    if m:
        return 3.2, float(m[-1])
    m = re.findall(r"(\d{2,3})", t["name"])
    if m:
        return 3.2, float(m[-1])
    return None, None


# ---- 先建「电芯编码 -> V/Ah」全局字典（取规格里能解析到的）----
spec_map = {}
files = sorted(f for f in os.listdir(OUT) if f.lower().endswith(".xlsx") and not f.startswith("~$"))
for fn in files:
    wb = load_workbook(os.path.join(OUT, fn), data_only=True)
    for sn in wb.sheetnames:
        rows = read_sheet(wb[sn])
        if not rows:
            continue
        for t in rows:
            if not t["code"].startswith("4CACL"):
                continue
            v, ah = va_of(t, {})
            if v and ah and RE_AH.search(t["spec"]) and RE_V.search(t["spec"]):
                spec_map.setdefault(t["code"], (v, ah))
    wb.close()

print("=== 电芯规格字典（来自规格列）===")
for k, v in sorted(spec_map.items()):
    print(f"   {k:<20} {v[0]}V {v[1]}Ah")
print()

print("=== 逐份：电芯行 + 祖先链（看标准/替代）===")
report = []
for fn in files:
    wb = load_workbook(os.path.join(OUT, fn), data_only=True)
    for sn in wb.sheetnames:
        rows = read_sheet(wb[sn])
        if not rows:
            continue
        cells = [(i, t) for i, t in enumerate(rows) if t["code"].startswith("4CACL")]
        if not cells:
            continue
        # 标称
        nominal = None
        for t in rows[:3]:
            m = RE_KWH.findall(t["name"] + " " + t["spec"])
            if m:
                nominal = float(m[0]); break
            m2 = RE_DU.findall(t["name"])
            if m2:
                nominal = float(m2[0]) * 1000.0; break
        R0 = R1 = R2 = 0.0
        seen = set()
        detail = []
        for i, t in cells:
            ch = ancestors(rows, i)
            ok_std = (t["ttype"] != "替代") and all(a["ttype"] != "替代" for a in ch)
            mult = 1.0
            for a in ch:
                if isinstance(a["qty"], (int, float)):
                    mult *= a["qty"]
            q = t["qty"] if isinstance(t["qty"], (int, float)) else 0
            n_eff = q * mult
            v, ah = va_of(t, spec_map)
            wh = (v * ah * n_eff) if (v and ah) else 0.0
            R0 += wh
            if ok_std:
                R1 += wh
            par = ch[-1] if ch else None
            if par is not None:
                key = (par["lv"], LINEPAT.sub("", par["name"]), t["code"])
                if key in seen and LINEPAT.search(par["name"] or ""):
                    pass
                else:
                    R2 += wh
                seen.add(key)
            else:
                R2 += wh
            detail.append((t, ch, ok_std, n_eff, v, ah, wh))
        report.append((fn, sn, nominal, R0, R1, R2, detail))
    wb.close()

print(f"\n{'文件':<40}{'标称':>9}{'R0全部':>12}{'R1标准':>12}{'R2线别':>12}  电芯行")
for fn, sn, nom, R0, R1, R2, detail in report:
    print(f"{fn[:38]:<40}{str(nom):>9}{R0/1000:>12.3f}{R1/1000:>12.3f}{R2/1000:>12.3f}  {len(detail)}")
print("（单位 kWh；R1 应与标称一致）")

print("\n\n=== 差在哪：标称 vs R1 不一致的明细 ===")
for fn, sn, nom, R0, R1, R2, detail in report:
    if nom is None:
        continue
    exp = nom * 1000.0 if nom < 1000 else nom
    if abs(R1 - exp) < 1.0:
        continue
    print(f"\n### {fn} [{sn}] 标称={nom}  R0={R0:.2f} R1={R1:.2f}")
    for t, ch, ok, n_eff, v, ah, wh in detail:
        chain = " > ".join(f"{a['code']}({a['name'][:14]}|{a['ttype']}|q{a['qty']})" for a in ch)
        print(f"   行{t['r']} [{t['ttype']}] {t['code']:<18} {t['name'][:22]:<24} 用量={t['qty']} 有效颗数={n_eff} "
              f"{v}V/{ah}Ah -> {wh/1000:.3f}kWh  count={ok}")
        print(f"        链: {chain}")
