# -*- coding: utf-8 -*-
"""
渲染一张「真实输出里 PCBA 标注长什么样」的预览图（过程文件）。

取 out_real_check\\ 里已核算好的真实结果，截取一段包含 PCBA 子树的区间，
按单元格填充色画成 PNG，方便肉眼确认标注效果。

运行：D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe render_preview_v1.1.6.py
"""
import os
import sys

import openpyxl
from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(HERE, "out_real_check")
FONT_PATH = r"C:\Windows\Fonts\msyh.ttc"

# 挑一份"PCBA 不是根节点、子树规模适中"的真实结果
TARGET = "wash_260908-11FH10050ZA-00001.xlsx"
SHOW_COLS = ["展开级别", "料品编码", "料品名称", "实际用量", "采购时间", "币种", "含税单价", "价税合计"]
CONTEXT_BEFORE, CONTEXT_AFTER = 3, 16


def load_font(size):
    try:
        return ImageFont.truetype(FONT_PATH, size)
    except Exception:
        return ImageFont.load_default()


def main():
    path = os.path.join(OUT_DIR, TARGET)
    if not os.path.exists(path):
        print("找不到结果文件，请先跑 check_real_v1.1.6.py:", path)
        return 1

    ws = openpyxl.load_workbook(path).active
    header = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
    idx = {h: i + 1 for i, h in enumerate(header)}
    code_col, name_col = idx["料品编码"], idx["料品名称"]

    def is_blue(r):
        f1 = ws.cell(row=r, column=code_col).fill.start_color.rgb
        f2 = ws.cell(row=r, column=name_col).fill.start_color.rgb
        return (isinstance(f1, str) and f1[-6:].upper() == "BDD7EE"
                and isinstance(f2, str) and f2[-6:].upper() == "BDD7EE")

    # 找第一个被标蓝的 PCBA 行，且它上面有未标蓝的行（说明它确实"框出了一块区域"）
    anchor = None
    for r in range(3, ws.max_row):
        if is_blue(r) and "PCBA" in str(ws.cell(row=r, column=code_col).value or "").upper():
            anchor = r
            break
    if anchor is None:
        print("该文件里没有非根节点的 PCBA 标注行")
        return 1

    start = max(2, anchor - CONTEXT_BEFORE)
    rows = list(range(start, min(anchor + CONTEXT_AFTER + 1, ws.max_row)))
    print("文件:", TARGET, "| PCBA 标注行:", anchor, "| 截取行区间:", rows[0], "-", rows[-1])

    # 列宽（按内容长度估算）+ 行高
    f_hdr, f_cell = load_font(14), load_font(14)
    widths = []
    for c in SHOW_COLS:
        ci = idx[c]
        w = max(len(str(ws.cell(row=r, column=ci).value or "")) for r in ([1] + rows))
        # 中文按 2 个字宽
        w = max(len(str(ws.cell(row=r, column=ci).value or "")) * 1 for r in ([1] + rows))
        w += 2
        widths.append(max(8, min(w, 30)))

    pad, row_h, hdr_h = 8, 24, 28
    cw = [int(w * 7.6) for w in widths]
    title = "v1.1.6 输出预览：PCBA 及其下属物料的「料品编码 / 料品名称」标浅蓝"
    legend_w = 760
    img_w = max(pad * 2 + sum(cw), legend_w)
    img_h = pad * 2 + hdr_h + row_h * len(rows) + 52

    img = Image.new("RGB", (img_w, img_h), "white")
    d = ImageDraw.Draw(img)

    # 标题
    d.text((pad, 6), title, font=f_hdr, fill="#1E293B")
    top = pad + 30

    def draw_row(r, y, is_header=False):
        x = pad
        for c, w in zip(SHOW_COLS, cw):
            ci = idx[c]
            cell = ws.cell(row=r, column=ci)
            fill = "#FFFFFF"
            if is_header:
                fill = "#EEF2F7"
            else:
                rgb = cell.fill.start_color.rgb
                if isinstance(rgb, str) and rgb[-6:].upper() not in ("000000", "FFFFFF"):
                    fill = "#" + rgb[-6:].upper()
            d.rectangle([x, y, x + w, y + (hdr_h if is_header else row_h)], fill=fill, outline="#CBD5E1")
            val = str(cell.value) if cell.value is not None else ""
            if c == "展开级别" and val.endswith(".0"):
                val = val[:-2]
            d.text((x + 4, y + (7 if is_header else 5)), val[:14], font=f_cell, fill="#0F172A")
            x += w

    draw_row(1, top, is_header=True)
    y = top + hdr_h
    for r in rows:
        draw_row(r, y)
        # 行号标在最左边之外不方便，改为在编码列前留视觉标记：这里是标注行时描红框
        if is_blue(r):
            d.rectangle([pad, y, pad + sum(cw), y + row_h], outline="#0066CC")
        y += row_h

    # 图例
    lg_y = y + 6
    d.rectangle([pad, lg_y, pad + 16, lg_y + 14], fill="#BDD7EE", outline="#CBD5E1")
    d.text((pad + 22, lg_y), "浅蓝 = PCBA 及其下属物料", font=f_cell, fill="#334155")
    d.rectangle([pad + 230, lg_y, pad + 246, lg_y + 14], fill="#FFFF00", outline="#CBD5E1")
    d.text((pad + 252, lg_y), "黄 = 取用的替代料", font=f_cell, fill="#334155")
    d.rectangle([pad + 430, lg_y, pad + 446, lg_y + 14], fill="#FFA500", outline="#CBD5E1")
    d.text((pad + 452, lg_y), "橙 = 整组无值", font=f_cell, fill="#334155")
    d.rectangle([pad + 600, lg_y, pad + 616, lg_y + 14], fill="#FFFFFF", outline="#0066CC")
    d.text((pad + 622, lg_y), "蓝框 = PCBA 标注行", font=f_cell, fill="#334155")

    out = os.path.join(HERE, "v1.1.6_PCBA标注预览.png")
    img.save(out)
    print("已生成:", out, img.size)
    return 0


if __name__ == "__main__":
    sys.exit(main())
