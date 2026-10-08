# -*- coding: utf-8 -*-
"""量一量自检截图里，三个工具底部的主按钮到底多大、有没有圆角。

第一版按 bbox 取，结果把蓝色的「0%」文字也算进去了（它在按钮左边、同为主色）。
改成先找**行内最长的连续主色带** —— 主按钮是画面里最宽的那条实心色带，
文字笔画又细又断，天然被排除。
"""
import os
from PIL import Image

PRIMARY = (0x25, 0x63, 0xEB)      # C_PRIMARY #2563EB（浅色主题）
TOL = 8


def is_primary(p):
    return (abs(p[0] - PRIMARY[0]) <= TOL and abs(p[1] - PRIMARY[1]) <= TOL
            and abs(p[2] - PRIMARY[2]) <= TOL)


def corner_bg_ratio(px, minx, miny, maxx, maxy, r=4):
    """四个角各取 r×r，统计「不是主色」的占比：圆角→角被背景吃掉→占比高。"""
    hits = tot = 0
    for cx, cy in ((minx, miny), (maxx - r + 1, miny),
                   (minx, maxy - r + 1), (maxx - r + 1, maxy - r + 1)):
        for y in range(cy, cy + r):
            for x in range(cx, cx + r):
                tot += 1
                if not is_primary(px[x, y]):
                    hits += 1
    return hits / float(tot) * 100 if tot else 0.0


def probe(path):
    name = os.path.basename(path)
    im = Image.open(path).convert('RGB')
    W, H = im.size
    px = im.load()
    y0 = int(H * 0.85)
    best = (0, 0, 0)                      # 宽度, y, 起点x
    for y in range(y0, H):
        run = start = 0
        for x in range(W):
            if is_primary(px[x, y]):
                if run == 0:
                    start = x
                run += 1
                if run > best[0]:
                    best = (run, y, start)
            else:
                run = 0
    if best[0] == 0:
        return '%-24s 未找到主色按钮' % name
    w, ymid, xs = best
    xe = xs + w - 1
    # 高度用「靠右但避开圆角」的一列来扫：中列会撞上按钮文字（白字，非主色）
    xc = max(xe - 12, xs + 2)
    yt = yb = ymid
    while yt > 0 and is_primary(px[xc, yt - 1]):
        yt -= 1
    while yb < H - 1 and is_primary(px[xc, yb + 1]):
        yb += 1
    h = yb - yt + 1
    return ('%-22s 图=%dx%d  按钮=%dx%d 物理像素  角部非主色=%.0f%%'
            % (name, W, H, w, h, corner_bg_ratio(px, xs, yt, xe, yb)))


if __name__ == '__main__':
    import sys
    d = sys.argv[1] if len(sys.argv) > 1 else 'v15_shots'
    print('--- %s ---' % d)
    for n in ('selftest_02_bom.png', 'selftest_03_cost.png', 'selftest_04_po.png'):
        p = os.path.join(d, n)
        print(probe(p) if os.path.exists(p) else ('%-22s 缺文件' % n))
