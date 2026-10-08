# -*- coding: utf-8 -*-
"""
v2.9.0 边界用例测试
======================================================================
覆盖 10 类情况：
  A 缩进式 BOM（多行块 + 单行组 + 单行组带替代）→ 正确展开
  B 表头不在第 1 行（页头 5 行，表头在第 6 行）→ 仍能展开
  C 缺「替代料物料编码」列的缩进式表 → 判定通过但展开失败 → **回退且不改动工作表**
  D 已展开过的表（有「子项类型」）→ 不重复展开
  E 普通手工 BOM（无合并、无替代列、无子项类型）→ 不动
  F 系统 BOM（37 行页头、料品编码）→ 不动，且 v2.9.0 与 v2.8.7 结果一致
  G 孤儿替代行（合并被破坏的源）→ 安全带必须报出来，行数 549
  H 「数量」与同组标准料不同 → 单独告警（与标准料相同则不刷屏）
  I 结果弹窗：每次运行只弹一个，且自带「是否立即打开结果保存文件夹？」
  J 启动观感（源码级）：不冒空窗 / 居中按工作区 / emoji 延迟补字

======================================================================
"""
import os
import sys
import shutil
import importlib.util
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

V_DIR = r"D:\calculator_python\BOM成本核算\v2.9.0"
PROJ = r"D:\calculator_python\pythonProject1"
TMP = os.path.join(V_DIR, "out_edge")
FIXED_SRC = (r"D:\工作\成本核算\NE3S-B-I核算\260904-NE3S-I&NE3S-B"
             r"\NE3S-I V1整机PCBA-BOM\BOM导出-2PCBA01-20267 (4).xlsx")
BROKEN_SRC = (r"D:\工作\成本核算\NE3S-B-I核算\260904-NE3S-I&NE3S-B"
              r"\NE3S-I V1整机PCBA-BOM\_备份_修合并前_20260921\BOM导出-2PCBA01-20267 (4).xlsx")

CASES = []


def load_mod(path, name):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


def check(name, cond, detail=""):
    CASES.append((name, bool(cond), detail))
    print("  %s %s%s" % ("✓" if cond else "✗", name, ("：" + detail) if detail and not cond else ""))


# --------------------------------------------------------------------------
# 造一份缩进式手工 BOM
# --------------------------------------------------------------------------
SRC_HEADERS = ["序号", "零件层次", "", "", "", "", "", "", "",
               "物料编码", "品名", "规格", "品牌", "MPN", "位号", "数量",
               "替代类型", "替代料物料编码", "替代料品名", "替代料规格", "品牌", "MPN",
               "数量\n替代料用量/主料用量",
               "图纸（有无图件：2D图做区分）", "备注", "单价", "总价"]
STD_MERGE_COLS = [3, 10, 11, 12, 13, 14, 15, 16, 24, 25]


def case_a_groups():
    return [
        dict(std=("1PACA01-20071", "贴片电容", "CAP，MLCC，220nF，25V，X7R，10%，0603",
                  "YAGEO", "CC0603KRX7R8BB224", "C19,C43,C153", 3, "×", "RADIAL"),
             alts=[("1PACA01-00039", "贴片电容", "CAP-ALT1", "YAGEO", "CC0603KRX7R8BB224", 0.0335),
                   ("1PACA01-20029", "贴片电容", "CAP-ALT2", "SAMSUNG", "CL10B224KA8NNNC", 0)]),
        dict(std=("1PACE04-00010", "板端SOCKET", "CON，Socket，BAT HOLDER", "CJTCONN",
                  "BT-SB-CR2032", "B1", 1, "×", None), alts=[]),
        dict(std=("1PACA01-20095", "贴片电容", "CAP，MLCC，4.7uF，50V", "SAMSUNG",
                  "CL31B475KBHNNNE", "C16-C17", 2, "×", None),
             alts=[("1PACA01-20035", "贴片电容", "CAP-ALT3", "TDK", "C3216X7R1H475KT000E", 0),
                   ("1PACA01-00079", "贴片电容", "CAP-ALT4", "YAGEO", "CC1206KKX7R9BB475", 0.11)]),
    ]


def build_indented_bom(path, groups, page_header_rows=0, with_alt_cols=True,
                       merge_qty=True, alt_qty_override=None):
    """alt_qty_override: 给第 1 组的第 2 条替代写一个与标准料不同的数量"""
    wb = Workbook()
    ws = wb.active
    ws.title = "物料清单"
    for i in range(page_header_rows):
        ws.cell(row=1 + i, column=1, value="页头 %d" % (i + 1))
    hr = page_header_rows + 1
    for c, t in enumerate(SRC_HEADERS, 1):
        if not with_alt_cols and 17 <= c <= 23:
            continue
        ws.cell(row=hr, column=c, value=t)
    ws.merge_cells(start_row=hr, start_column=2, end_row=hr, end_column=9)

    r = hr + 1
    for gi, g in enumerate(groups):
        code, name, spec, brand, mpn, ref, qty, drawing, remark = g["std"]
        std_price = 0.0335 if gi == 0 else 0.5
        alts = g.get("alts", [])
        n_rows = max(1, len(alts))
        a, b = r, r + n_rows - 1

        ws.cell(row=a, column=1, value=r - hr)
        ws.cell(row=a, column=3, value="L0" if gi == 0 else "L1")
        for c, v in ((10, code), (11, name), (12, spec), (13, brand),
                     (14, mpn), (15, ref), (16, qty), (24, drawing), (25, remark)):
            ws.cell(row=a, column=c, value=v)
        ws.cell(row=a, column=26, value=std_price)
        ws.cell(row=a, column=27, value="=Z%d*P%d" % (a, a))

        if with_alt_cols:
            for i in range(min(len(alts), n_rows)):
                ac, an, asp, abr, ampn, apr = alts[i]
                rr = a + i
                ws.cell(row=rr, column=17, value="全局")
                ws.cell(row=rr, column=18, value=ac)
                ws.cell(row=rr, column=19, value=an)
                ws.cell(row=rr, column=20, value=asp)
                ws.cell(row=rr, column=21, value=abr)
                ws.cell(row=rr, column=22, value=ampn)
                # 「数量」列必须**没被合并**才能改（合并块的非锚点格是只读的 MergedCell）
                if alt_qty_override is not None and gi == 0 and i == 1:
                    ws.cell(row=rr, column=16, value=alt_qty_override)
                if apr:
                    ws.cell(row=rr, column=26, value=apr)               # 价坐在替代行

        if n_rows > 1:
            cols = STD_MERGE_COLS if merge_qty else [c for c in STD_MERGE_COLS if c != 16]
            for c in cols:
                ws.merge_cells(start_row=a, start_column=c, end_row=b, end_column=c)
        r = b + 1
    wb.save(path)
    wb.close()
    return path


def build_system_bom(path):
    """37 行页头 + 第 38 行表头的系统 BOM"""
    wb = Workbook()
    ws = wb.active
    ws.title = "BOM"
    for i in range(37):
        ws.cell(row=1 + i, column=1, value="页头 %d" % (i + 1))
    hdr = ["序号", "零件层次", "料品编码", "料品名称", "子项类型", "实际用量",
           "含税单价", "价税合计"]
    for c, t in enumerate(hdr, 1):
        ws.cell(row=38, column=c, value=t)
    rows = [("2PCBA01-20267", "PCBA", "标准", 1),
            ("1PACA01-20071", "贴片电容", "标准", 3),
            ("1PACA01-00039", "贴片电容", "替代", 3),
            ("4XXXX-999999", "无效料", "标准", 1)]
    for i, (code, name, tp, qty) in enumerate(rows):
        r = 39 + i
        ws.cell(row=r, column=1, value=i + 1)
        ws.cell(row=r, column=2, value="L1" if i else "L0")
        ws.cell(row=r, column=3, value=code)
        ws.cell(row=r, column=4, value=name)
        ws.cell(row=r, column=5, value=tp)
        ws.cell(row=r, column=6, value=qty)
        ws.cell(row=r, column=7, value=0.1)
        ws.cell(row=r, column=8, value="=F%d*G%d" % (r, r))
    wb.save(path)
    wb.close()
    return path


def snapshot(ws, nrow=12, ncol=27):
    return [[ws.cell(row=r, column=c).value for c in range(1, ncol + 1)]
            for r in range(1, nrow + 1)]


def main():
    # 只建目录、不清空：输出文件名固定，直接覆盖（不删除文件，避免误触批量删除保护）。
    os.makedirs(TMP, exist_ok=True)

    acc_new = load_mod(os.path.join(PROJ, "account_v2.9.0.py"), "acc290")
    acc_old = load_mod(os.path.join(PROJ, "account_v2.8.7.py"), "acc287")
    print("模块加载成功\n")

    # ================= A =================
    print("[A] 缩进式 BOM → 正确展开")
    p = build_indented_bom(os.path.join(TMP, "a.xlsx"), case_a_groups())
    wb = load_workbook(p)
    ws = wb["物料清单"]
    ok, why = acc_new.looks_like_indented_manual_bom(ws)
    check("A1 判定为缩进式", ok, why)
    check("A2 判定理由含跨行合并块", "跨行合并块" in why, why)
    logs = []
    rep = acc_new.flatten_worksheet_inplace(ws, log=logs.append)
    check("A3 行数 = 1+2 / 1 / 1+2 = 7", rep["rows_total"] == 7, str(rep["rows_total"]))
    check("A4 标准 3 个 / 替代 4 条", rep["rows_std"] == 3 and rep["rows_alt"] == 4,
          "std=%s alt=%s" % (rep["rows_std"], rep["rows_alt"]))
    check("A5 多行块 2 个 / 单行组 1 个", rep["blocks"] == 2 and rep["singles"] == 1,
          "blocks=%s singles=%s" % (rep["blocks"], rep["singles"]))
    check("A6 零合并", len(ws.merged_cells.ranges) == 0)
    check("A7 列数 = 21", ws.max_column == 21, str(ws.max_column))
    hdr = [ws.cell(row=1, column=c).value for c in range(1, 22)]
    check("A8 表头与约定一致", hdr == acc_new.FLAT_OUT_HEADERS)
    check("A9 第 17 列 = 子项类型", hdr[16] == "子项类型", str(hdr[16]))
    exp = [
        (2, "1PACA01-20071", "标准", 3, "C19,C43,C153"),
        (3, "1PACA01-00039", "替代", 3, None),
        (4, "1PACA01-20029", "替代", 3, None),
        (5, "1PACE04-00010", "标准", 1, "B1"),
        (6, "1PACA01-20095", "标准", 2, "C16-C17"),
        (7, "1PACA01-20035", "替代", 2, None),
        (8, "1PACA01-00079", "替代", 2, None),
    ]
    bad = []
    for r, code, mark, qty, ref in exp:
        if not (ws.cell(row=r, column=10).value == code
                and ws.cell(row=r, column=17).value == mark
                and ws.cell(row=r, column=16).value == qty
                and (ws.cell(row=r, column=15).value or None) == ref
                and ws.cell(row=r, column=1).value == r - 1):
            bad.append((r, ws.cell(row=r, column=10).value, ws.cell(row=r, column=17).value,
                        ws.cell(row=r, column=16).value, ws.cell(row=r, column=15).value,
                        ws.cell(row=r, column=1).value))
    check("A10 每行 序号/料号/标记/数量/位号 全对", not bad, str(bad))
    check("A11 序号 1..7 连续",
          [ws.cell(row=r, column=1).value for r in range(2, 9)] == list(range(1, 8)))
    check("A12 层次跟随组（第 3 列 = L0/L1）",
          ws.cell(row=2, column=3).value == "L0" and ws.cell(row=3, column=3).value == "L0"
          and ws.cell(row=5, column=3).value == "L1")
    check("A13 末两列留空",
          all(ws.cell(row=r, column=c).value in (None, "")
              for r in range(2, 9) for c in (20, 21)))
    check("A14 组级信息跟随（图纸/备注）",
          ws.cell(row=2, column=18).value == "×" and ws.cell(row=2, column=19).value == "RADIAL"
          and ws.cell(row=3, column=18).value == "×")
    check("A15 无告警（数量与标准料一致）", not any("非首行" in x for x in logs), str(logs))
    wb.close()

    # ================= B =================
    print("\n[B] 表头不在第 1 行（页头 5 行）")
    p = build_indented_bom(os.path.join(TMP, "b.xlsx"), case_a_groups(), page_header_rows=5)
    wb = load_workbook(p)
    ws = wb["BOM"] if "BOM" in wb.sheetnames else wb["物料清单"]
    ok, why = acc_new.looks_like_indented_manual_bom(ws)
    check("B1 判定为缩进式", ok, why)
    rep = acc_new.flatten_worksheet_inplace(ws, log=lambda m: None)
    check("B2 表头行 = 6", rep["header_row"] == 6, str(rep["header_row"]))
    check("B3 行数 = 7", rep["rows_total"] == 7, str(rep["rows_total"]))
    check("B4 展开后表头搬到第 1 行", ws.cell(row=1, column=10).value == "物料编码")
    check("B5 首行数据正确", ws.cell(row=2, column=10).value == "1PACA01-20071")
    check("B6 零合并", len(ws.merged_cells.ranges) == 0)
    wb.close()

    # ================= C =================
    print("\n[C] 缺「替代料物料编码」列 → 回退且不动工作表")
    p = build_indented_bom(os.path.join(TMP, "c.xlsx"), case_a_groups(), with_alt_cols=False)
    wb = load_workbook(p)
    ws = wb["物料清单"]
    before = snapshot(ws)
    n_before = (ws.max_row, ws.max_column, len(ws.merged_cells.ranges))
    ok, why = acc_new.looks_like_indented_manual_bom(ws)
    check("C1 仍被判为缩进式（因为有合并块）", ok, why)
    logs = []
    done, rep = acc_new.flatten_if_indented(ws, "物料清单")
    # 上面的 _log 走模块级，这里直接看返回值与工作表状态
    after = snapshot(ws)
    n_after = (ws.max_row, ws.max_column, len(ws.merged_cells.ranges))
    check("C2 未展开（返回 False）", done is False and rep is None)
    check("C3 工作表原样未动", before == after and n_before == n_after,
          "before=%s after=%s" % (n_before, n_after))
    wb.close()

    # ================= D =================
    print("\n[D] 已展开过的表 → 不重复展开")
    flat = os.path.join(TMP, "d_flat.xlsx")
    build_indented_bom(os.path.join(TMP, "d_src.xlsx"), case_a_groups())
    wb = load_workbook(os.path.join(TMP, "d_src.xlsx"))
    ws = wb["物料清单"]
    acc_new.flatten_worksheet_inplace(ws, log=lambda m: None)
    wb.save(flat)
    wb.close()
    wb = load_workbook(flat)
    ws = wb["物料清单"]
    ok, why = acc_new.looks_like_indented_manual_bom(ws)
    check("D1 判定为「非缩进式」", not ok, why)
    check("D2 理由 = 已有子项类型", "子项类型" in why, why)
    done, _ = acc_new.flatten_if_indented(ws, "物料清单")
    check("D3 未再展开", done is False)
    wb.close()

    # ================= E =================
    print("\n[E] 普通手工 BOM（无合并/无替代列/无子项类型）→ 不动")
    p = os.path.join(TMP, "e.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "物料清单"
    for c, t in enumerate(["序号", "物料编码", "品名", "数量", "含税单价", "价税合计"], 1):
        ws.cell(row=1, column=c, value=t)
    for i, (code, name, qty) in enumerate([("1PACA01-20071", "贴片电容", 3),
                                           ("1PACE04-00010", "板端SOCKET", 1)], 1):
        ws.cell(row=1 + i, column=1, value=i)
        ws.cell(row=1 + i, column=2, value=code)
        ws.cell(row=1 + i, column=3, value=name)
        ws.cell(row=1 + i, column=4, value=qty)
        ws.cell(row=1 + i, column=5, value=0.5)
    wb.save(p)
    wb.close()
    wb = load_workbook(p)
    ws = wb["物料清单"]
    ok, why = acc_new.looks_like_indented_manual_bom(ws)
    check("E1 判定为「非缩进式」", not ok, why)
    wb.close()

    # ================= F =================
    print("\n[F] 系统 BOM → 不动，且两版结果一致")
    sys_bom = build_system_bom(os.path.join(TMP, "f_system.xlsx"))
    wb = load_workbook(sys_bom)
    ws = wb["BOM"]
    ok, why = acc_new.looks_like_indented_manual_bom(ws)
    check("F1 系统 BOM 不被判为缩进式手工 BOM", not ok, why)
    wb.close()
    dbs = [{"name": "库", "map": {"1PACA01-20071": 0.5, "2PCBA01-20267": 60.0}}]
    o_out = os.path.join(TMP, "f_old.xlsx")
    n_out = os.path.join(TMP, "f_new.xlsx")
    acc_old.process_excel_auto(sys_bom, o_out, ["BOM"], dbs, {})
    acc_new.process_excel_auto(sys_bom, n_out, ["BOM"], dbs, {})
    wo = load_workbook(o_out, data_only=False); wn = load_workbook(n_out, data_only=False)
    so = wo[wo.sheetnames[0]]; sn = wn[wn.sheetnames[0]]
    diff = sum(1 for r in range(1, max(so.max_row, sn.max_row) + 1)
               for c in range(1, max(so.max_column, sn.max_column) + 1)
               if str(so.cell(row=r, column=c).value) != str(sn.cell(row=r, column=c).value))
    check("F2 v2.8.7 与 v2.9.0 处理系统 BOM 结果一致", diff == 0, "差异 %d 格" % diff)
    wo.close(); wn.close()

    # ================= G =================
    print("\n[G] 孤儿替代行（合并被破坏的源）→ 安全带必须响")
    wb = load_workbook(BROKEN_SRC)
    ws = wb["物料清单"]
    logs = []
    rep = acc_new.flatten_worksheet_inplace(ws, log=logs.append)
    check("G1 报出 2 行无归属替代", rep["orphans"] == [7, 8], str(rep["orphans"]))
    check("G2 日志里有「无归属」告警",
          any("无归属" in x and "有 2 行" in x for x in logs),
          [x for x in logs if "无归属" in x][:1])
    check("G3 行数 = 549（551 - 2）", rep["rows_total"] == 549, str(rep["rows_total"]))
    check("G4 标准 223 / 替代 326",
          rep["rows_std"] == 223 and rep["rows_alt"] == 326,
          "std=%s alt=%s" % (rep["rows_std"], rep["rows_alt"]))
    wb.close()

    # 对照：修好的源应当 551 行、无告警
    wb = load_workbook(FIXED_SRC)
    ws = wb["物料清单"]
    logs2 = []
    rep2 = acc_new.flatten_worksheet_inplace(ws, log=logs2.append)
    check("G5 修好的源 = 551 行、0 孤儿",
          rep2["rows_total"] == 551 and rep2["orphans"] == [],
          "rows=%s orphans=%s" % (rep2["rows_total"], rep2["orphans"]))
    check("G6 修好的源无任何告警", not any("非首行" in x or "无归属" in x for x in logs2),
          str(logs2))
    wb.close()

    # ================= H =================
    print("\n[H] 「数量」与同组标准料不同 → 单独告警")
    p = build_indented_bom(os.path.join(TMP, "h.xlsx"), case_a_groups(),
                           merge_qty=False, alt_qty_override=99)
    wb = load_workbook(p)
    ws = wb["物料清单"]
    logs = []
    rep = acc_new.flatten_worksheet_inplace(ws, log=logs.append)
    hit = [x for x in logs if "qty与标准料不同" in x]
    check("H1 报出「数量与标准料不同」", bool(hit), str(logs))
    check("H2 告警条数 = 1", bool(hit) and "有 1 处" in hit[0], str(hit[:1]))
    check("H3 展开仍按标准料数量（3）",
          ws.cell(row=4, column=16).value == 3, str(ws.cell(row=4, column=16).value))
    wb.close()

    # ================= I =================
    print("\n[I] 结果弹窗：每次运行只弹一个，且自带「是否立即打开结果保存文件夹？」")

    class _W:
        def config(self, **kw):
            pass

    class _StubApp:
        def __init__(self):
            self.selected_files = [r"C:\fake\a.xlsx"]
            self.btn_run = _W()
            self.label_status = _W()
            self.logs = []
            self.opened = 0

        def log(self, msg):
            self.logs.append(msg)

        def open_output_dir(self):
            self.opened += 1

    orig = (acc_new.messagebox.showinfo, acc_new.messagebox.showerror,
            acc_new.messagebox.askyesno, acc_new.messagebox.showwarning)
    events = []
    all_titles = []
    try:
        acc_new.messagebox.showinfo = lambda t, m, **kw: events.append(("info", t, m))
        acc_new.messagebox.showwarning = lambda t, m, **kw: events.append(("warn", t, m))
        acc_new.messagebox.showerror = lambda t, m, **kw: events.append(("error", t, m))
        # 一律选「是」：用来验证「选是后真的去打开文件夹」
        acc_new.messagebox.askyesno = lambda t, m, **kw: (events.append(("ask", t, m)), True)[1]

        def run(succ, err):
            del events[:]
            stub = _StubApp()
            acc_new.ModernCostCleanerApp._on_finish(
                stub, succ, err, r"C:\fake\out", [], {}, 7.2)
            all_titles.extend(e[1] for e in events)
            return stub, list(events)

        # --- I1~I5 全部成功：只一个「处理成功」窗 ---
        stub, ev = run(["a.xlsx"], [])
        check("I1 全部成功只弹 1 个窗", len(ev) == 1 and ev[0][0] == "ask", str(ev))
        check("I2 该窗标题 = 处理成功", bool(ev) and ev[0][1] == "处理成功", str(ev[:1]))
        check("I3 该窗正文保留原结果摘要",
              bool(ev) and "🎉 全部处理完成！" in ev[0][2]
              and "共成功核算: 1 个文件" in ev[0][2] and "采用 USD 汇率: 7.2" in ev[0][2],
              str(ev[:1]))
        check("I4 该窗自带「是否立即打开结果保存文件夹？」",
              bool(ev) and "是否立即打开结果保存文件夹？" in ev[0][2], str(ev[:1]))
        check("I5 选「是」→ 打开文件夹 1 次", stub.opened == 1, str(stub.opened))

        # --- I6~I9 部分失败：仍只一个窗（失败详情与询问合并） ---
        stub, ev = run(["a.xlsx"], ["b.xlsx：读表失败"])
        check("I6 部分失败只弹 1 个窗", len(ev) == 1 and ev[0][0] == "ask", str(ev))
        check("I7 该窗标题 = 处理结果 (存在失败)",
              bool(ev) and ev[0][1] == "处理结果 (存在失败)", str(ev[:1]))
        check("I8 失败详情与询问合并在同一窗",
              bool(ev) and "读表失败" in ev[0][2]
              and "是否立即打开结果保存文件夹？" in ev[0][2], str(ev[:1]))
        check("I9 部分失败选「是」也打开文件夹", stub.opened == 1, str(stub.opened))

        # --- I10~I11 全部失败：只报告、不问 ---
        stub, ev = run([], ["b.xlsx：读表失败"])
        check("I10 全部失败只弹 1 个窗且为错误报告",
              len(ev) == 1 and ev[0][0] == "error", str(ev))
        check("I11 全部失败不问是否打开文件夹", stub.opened == 0, str(stub.opened))

        # --- I12 三个场景合计：不再出现「核算完成」这种重复确认窗 ---
        check("I12 任何场景都不再出现「核算完成」确认窗",
              "核算完成" not in all_titles, str(all_titles))
    finally:
        (acc_new.messagebox.showinfo, acc_new.messagebox.showerror,
         acc_new.messagebox.askyesno, acc_new.messagebox.showwarning) = orig

    # ================= J：启动观感（源码级断言，不需要 GUI） =================
    # 这一组是「防回归」的：2026-09 用户反馈"先冒出一个空白窗、还不在屏幕中间、
    # 卡一下才出现完整界面"，根因是 center_window() 里的 update_idletasks() 在
    # create_layout() 之前触发了绘制。修好之后把关键约束钉在这里。
    print("\n[J] 启动观感：不冒空窗 / 居中按工作区 / emoji 延迟补字")
    _src = open(os.path.join(PROJ, "account_v2.9.0.py"), encoding="utf-8").read()

    def _code_only(src):
        """只留可执行代码行：去掉整行注释 + 三引号字符串块。
        否则文档字符串里那句「不再调用 update_idletasks()」会被误判成代码。"""
        out, in_tri = [], False
        for line in src.splitlines():
            s = line.strip()
            if in_tri:
                if s.endswith('"""') or s.endswith("'''"):
                    in_tri = False
                continue
            if s.startswith('"""') or s.startswith("'''"):
                q = s[:3]
                if not (len(s) > 3 and s.endswith(q)):
                    in_tri = True
                continue
            if s.startswith("#"):
                continue
            out.append(line.split("#")[0])
        return "\n".join(out)

    # J1 center_window 里绝不能再有 update_idletasks（那就是提前绘制空窗的元凶）
    _cw_code = _code_only(_src.split("def center_window", 1)[1].split("def reveal_window", 1)[0])
    check("J1 center_window 代码里不含 update_idletasks（不再提前绘制空窗）",
          "update_idletasks" not in _cw_code, "出现次数=%d" % _cw_code.count("update_idletasks"))

    # J2 入口必须先藏窗口，再由 reveal 统一显示
    _main = _src.split('if __name__ == "__main__"', 1)[1]
    check("J2 入口先 root.withdraw()", "root.withdraw()" in _main)
    check("J3 入口构造完 App 后直接进 mainloop（显示交给 reveal_window）",
          "ModernCostCleanerApp(root)" in _main and "mainloop()" in _main)
    check("J4 __init__ 里有 reveal_window() 调用", "self.reveal_window()" in _src)
    _rv = _code_only(_src.split("def reveal_window", 1)[1])
    check("J5 reveal_window 顺序 = 定位 → 显示 → 首帧（先定位再 deiconify）",
          _rv.index("center_window()") < _rv.index("deiconify()")
          < _rv.index("update_idletasks"))

    # J6 工作区取值合理（这里传一个假屏幕尺寸，只验算法本身）
    _l, _t, _r, _b = acc_new.get_work_area(2560, 1440)
    check("J6 get_work_area 返回合理矩形",
          0 <= _l < _r <= 2560 and 0 <= _t < _b <= 1440,
          "(%d,%d,%d,%d)" % (_l, _t, _r, _b))

    # J7 居中算法：夹紧逻辑（窗口比工作区还高时要贴顶，绝不能出现负坐标）
    class _FakeRoot:
        def __init__(self, sw, sh):
            self._sw, self._sh, self._geo = sw, sh, None

        def winfo_screenwidth(self):
            return self._sw

        def winfo_screenheight(self):
            return self._sh

        def geometry(self, spec):
            self._geo = spec

    class _Stub:
        center_window = acc_new.ModernCostCleanerApp.center_window

    _st = _Stub()
    _st.root = _FakeRoot(1024, 700)          # 小屏：980 > 700，必走夹紧分支
    _x, _y, _aw, _ah = _st.center_window()
    check("J7 小屏时 y 被夹到工作区顶部（不出现负坐标把标题栏顶出屏幕）",
          _y >= 0, "y=%d" % _y)
    check("J8 center_window 写出的 geometry 格式为 WxH+x+y",
          isinstance(_st.root._geo, str) and "x" in _st.root._geo
          and "+" in _st.root._geo, str(_st.root._geo))

    # J9 emoji 延迟补字工具函数
    _plain, _deferred = acc_new.defer_emoji_text("📋 标记图例:")
    check("J9 含 emoji 的文本被判为需要延迟", _deferred and "📋" not in _plain,
          repr(_plain))
    _plain2, _deferred2 = acc_new.defer_emoji_text("标记图例:")
    check("J10 纯中文文本不触发延迟", (not _deferred2) and _plain2 == "标记图例:")
    check("J11 _emoji_label / _apply_late_emoji 都实现",
          "def _emoji_label" in _src and "def _apply_late_emoji" in _src)
    check("J12 reveal_window 用 after 把补字排到显示之后",
          "after(1, self._apply_late_emoji)" in _src)

    # ================= 汇总 =================
    print("\n" + "=" * 66)
    n_ok = sum(1 for _, ok, _ in CASES if ok)
    print("边界用例：通过 %d / %d" % (n_ok, len(CASES)))
    for name, ok, detail in CASES:
        if not ok:
            print("  ✗ %s  %s" % (name, detail))
    print("=" * 66)
    return 0 if n_ok == len(CASES) else 1


if __name__ == "__main__":
    sys.exit(main())
