# -*- coding: utf-8 -*-
"""量窗口的真实外框 / 客户区 / DPI —— 用来看清 Tauri 的 width/height 到底落成多少。

被 GetWindowRect 的 DWM 不可见边框坑过一次（外框比客户区大 ±11px），
所以这里三种口径都打出来：
    外框 GetWindowRect      含 DWM 阴影边框
    客户区 GetClientRect    真正的绘制区 —— 与 CSS 像素直接对应
    DPI  GetDpiForWindow    用来把物理 px 折成逻辑 px

用法：
    python probe_window.py                 # 量一次
    python probe_window.py --wait 20       # 等窗口起来
"""

import ctypes
import os
import subprocess
import sys
import time
from ctypes import wintypes

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
EXE = os.path.join(ROOT, "src-tauri", "target", "release", "rd-toolbox.exe")
TITLE = "派能科技 · 研发工具箱 v2.3.8"

user32 = ctypes.windll.user32


def measure(hwnd, tag):
    r = wintypes.RECT()
    user32.GetWindowRect(hwnd, ctypes.byref(r))
    ow, oh = r.right - r.left, r.bottom - r.top
    cr = wintypes.RECT()
    user32.GetClientRect(hwnd, ctypes.byref(cr))
    cw, ch = cr.right, cr.bottom
    try:
        dpi = user32.GetDpiForWindow(hwnd)
    except Exception:
        dpi = 96
    scale = dpi / 96.0
    print(f"[{tag}] 外框 {ow}x{oh}  客户区 {cw}x{ch}  DPI={dpi}({scale:.2f}x)")
    print(f"       外框 → 逻辑 {ow / scale:.1f}x{oh / scale:.1f}")
    print(f"       客户区 → 逻辑 {cw / scale:.1f}x{ch / scale:.1f}  ← CSS px 就是这个")
    return cw, ch, scale


def main():
    user32.SetProcessDPIAware()
    wait = 14.0
    argv = sys.argv[1:]
    for i, a in enumerate(argv):
        if a == "--wait" and i + 1 < len(argv):
            wait = float(argv[i + 1])

    subprocess.run(["taskkill", "/IM", "rd-toolbox.exe", "/F"], capture_output=True)
    p = subprocess.Popen([EXE], cwd=os.path.dirname(EXE))
    time.sleep(wait)

    hwnd = user32.FindWindowW(None, TITLE)
    if not hwnd:
        print("★ 没找到窗口")
        subprocess.run(["taskkill", "/IM", "rd-toolbox.exe", "/F"], capture_output=True)
        return 1

    measure(hwnd, "启动后")

    # 手动把窗口设成另一个尺寸，看客户区是否跟着线性变（确认口径）
    SWP_NOMOVE, SWP_NOZORDER = 0x0002, 0x0004
    user32.SetWindowPos(hwnd, 0, 0, 0, 1200, 800, SWP_NOMOVE | SWP_NOZORDER)
    time.sleep(1.5)
    measure(hwnd, "SetWindowPos 1200x800 后")

    subprocess.run(["taskkill", "/IM", "rd-toolbox.exe", "/F"], capture_output=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
