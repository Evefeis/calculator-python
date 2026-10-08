# -*- coding: utf-8 -*-
"""
生成「手工BOM预处理」专用图标
============================================================
配色沿用同族「成本核算」图标（石板蓝 + 橙色），但换个语义：
  卡片 = 一张 BOM 清单
  第一行整条白 = 标准料
  第二、三行白条 + 右侧橙色小块 = 替代料（橙色块就是「标准/替代」标记列）

输出：
  bom_flatten.ico  —— 真 ICO，14 档齐全（16/20/24/28/32/36/40/48/56/64/80/96/128/256）
                     补档是为了 125%(20)、150%(24/48)、250%(40/80) 等缩放能取到原生档，
                     否则系统会硬缩一次 → 标题栏/任务栏图标发虚
  bom_flatten.png  —— 512x512，运行时加载用
  _icon_preview.png—— 各档并排放大，肉眼验收
============================================================
"""
import os
import struct

from PIL import Image, ImageDraw

HERE = os.path.dirname(os.path.abspath(__file__))
ICO = os.path.join(HERE, "bom_flatten.ico")
PNG = os.path.join(HERE, "bom_flatten.png")
PREVIEW = os.path.join(HERE, "_icon_preview.png")

# 与 calculator_hd.png 同族的颜色（取样自该图）
SLATE = (131, 153, 165)      # 卡片主体
SLATE_EDGE = (104, 130, 146)  # 卡片描边
WHITE = (236, 238, 239)      # 清单行
ORANGE = (244, 97, 45)       # 替代标记
ORANGE_EDGE = (214, 78, 32)

ALL_SIZES = [16, 20, 24, 28, 32, 36, 40, 48, 56, 64, 80, 96, 128, 256]


def render(size):
    """按目标尺寸单独绘制（8 倍超采样后降采样），保证每档都锐利、不发虚

    小尺寸（<32px）简化成 2 行：三行挤在 16px 里会糊成一团，两行才看得出来。
    """
    S = size * 8
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    # 卡片
    d.rounded_rectangle([0, 0, S - 1, S - 1], radius=int(S * 0.225),
                        fill=SLATE, outline=SLATE_EDGE, width=max(1, int(S * 0.013)))

    pad = S * 0.175
    left, right = pad, S - pad
    inner_w = right - left

    rows = 2 if size < 32 else 3
    bh = inner_w * (0.255 if rows == 2 else 0.200)   # 行高
    gap = inner_w * (0.170 if rows == 2 else 0.128)  # 行距
    total = rows * bh + (rows - 1) * gap
    top = (S - total) / 2.0
    radius = bh * 0.36

    tag_w = bh                              # 标记块 = 正方形
    tag_gap = inner_w * 0.085
    bar_w = inner_w - tag_w - tag_gap
    tag_r = tag_w * 0.30

    for i in range(rows):
        y = top + i * (bh + gap)
        if i == 0:
            # 标准料：整条
            d.rounded_rectangle([left, y, right, y + bh], radius=radius, fill=WHITE)
        else:
            # 替代料：白条 + 橙色标记块
            d.rounded_rectangle([left, y, left + bar_w, y + bh], radius=radius, fill=WHITE)
            d.rounded_rectangle([right - tag_w, y, right, y + bh], radius=tag_r,
                                fill=ORANGE, outline=ORANGE_EDGE, width=max(1, int(S * 0.006)))

    return img.resize((size, size), Image.LANCZOS)


def main():
    frames = {s: render(s) for s in ALL_SIZES}

    # 256 存成 PNG 供运行时代码/预览使用
    frames[256].save(PNG)
    print("PNG  ->", PNG)

    # 真 ICO：多档写入。sizes 决定 ICO 目录里出现哪些档，
    # append_images 里尺寸完全一致的那帧会被原样使用、不再重采样。
    base = frames[256]
    extras = [frames[s] for s in ALL_SIZES if s != 256]
    base.save(ICO, format="ICO", sizes=[(s, s) for s in ALL_SIZES],
              append_images=extras, bitmap_format="bmp")
    print("ICO  ->", ICO, os.path.getsize(ICO), "字节")

    # ---- 自检 1：文件头必须是真 ICO ----
    head = open(ICO, "rb").read(4)
    assert head == b"\x00\x00\x01\x00", "ICO 文件头异常: %r" % head
    print("自检 文件头 = 00000100  ✔")

    # ---- 自检 2：目录里档位是否齐全 ----
    b = open(ICO, "rb").read()
    cnt = struct.unpack("<H", b[4:6])[0]
    got = []
    for i in range(cnt):
        o = 6 + i * 16
        w, h = struct.unpack("<BB", b[o:o + 2])
        got.append(w or 256)
    got = sorted(got)
    missing = [s for s in ALL_SIZES if s not in got]
    print("自检 档位 %d 个: %s" % (len(got), got))
    assert not missing, "缺档: %s" % missing
    print("自检 14 档齐全  ✔")

    # ---- 预览图：每档放大到 128 并排，透明处垫浅灰 ----
    show = [16, 20, 24, 32, 48, 64, 128, 256]
    plate = Image.new("RGB", (len(show) * 136 + 8, 152), (248, 250, 252))
    for i, s in enumerate(show):
        big = frames[s].resize((128, 128), Image.NEAREST)
        bg = Image.new("RGB", (128, 128), (248, 250, 252))
        bg.paste(big, (0, 0), big)
        plate.paste(bg, (8 + i * 136, 8))
        d = ImageDraw.Draw(plate)
        d.text((8 + i * 136 + 4, 138), "%dpx" % s, fill=(15, 23, 42))
    plate.save(PREVIEW)
    print("预览 ->", PREVIEW)


if __name__ == "__main__":
    main()
