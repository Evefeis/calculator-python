# -*- coding: utf-8 -*-
"""点开「选择供应商」多选面板并截图（验证 v2.3.8 同号重发的那三处改动）。

为什么要单独一个脚本：
    shot_window.py 只负责「启动 → 等 → 截」，不会点界面。而这次要验的是
    **面板展开后的样子**（计数行 / 最小高度 / 全不选文案），必须点一下。

坐标怎么来的：
    截图是客户区物理像素（1.5x 缩放 → 1440x924），`ClientToScreen` 也吃客户区
    物理坐标，所以**直接拿截图上的像素位置就能点**，不用再换算逻辑像素。

用法：
    python shot_supplier_open.py            # 只点开面板
    python shot_supplier_open.py --search 上海   # 再在搜索框里打字并截图
"""

import argparse
import ctypes
import os
import subprocess
import sys
import time
from ctypes import wintypes

from PIL import ImageGrab

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import shot_window as sw  # noqa: E402  复用 EXE / find_window_by_pid / DPI 设置

u32 = ctypes.windll.user32

# ---- 输入结构体（SendInput 的 cbSize 必须是 40 字节，所以 union 里放 MOUSEINPUT）
class MOUSEINPUT(ctypes.Structure):
    _fields_ = [("dx", wintypes.LONG), ("dy", wintypes.LONG),
                ("mouseData", wintypes.DWORD), ("dwFlags", wintypes.DWORD),
                ("time", wintypes.DWORD),
                ("dwExtraInfo", ctypes.POINTER(ctypes.c_ulong))]


class KEYBDINPUT(ctypes.Structure):
    _fields_ = [("wVk", wintypes.WORD), ("wScan", wintypes.WORD),
                ("dwFlags", wintypes.DWORD), ("time", wintypes.DWORD),
                ("dwExtraInfo", ctypes.POINTER(ctypes.c_ulong))]


class _U(ctypes.Union):
    _fields_ = [("mi", MOUSEINPUT), ("ki", KEYBDINPUT)]


class INPUT(ctypes.Structure):
    _fields_ = [("type", wintypes.DWORD), ("u", _U)]


KEYEVENTF_KEYUP = 0x0002
KEYEVENTF_UNICODE = 0x0004


def click(hwnd, cx, cy):
    pt = wintypes.POINT(int(cx), int(cy))
    u32.ClientToScreen(hwnd, ctypes.byref(pt))
    u32.SetCursorPos(pt.x, pt.y)
    time.sleep(0.15)
    u32.mouse_event(0x0002, 0, 0, 0, 0)      # LEFTDOWN
    time.sleep(0.06)
    u32.mouse_event(0x0004, 0, 0, 0, 0)      # LEFTUP
    time.sleep(0.35)


def type_text(text):
    """逐字符发 KEYEVENTF_UNICODE —— 绕开输入法，中文直接落到焦点控件里。"""
    for ch in text:
        for flags in (KEYEVENTF_UNICODE, KEYEVENTF_UNICODE | KEYEVENTF_KEYUP):
            inp = (INPUT * 1)()
            inp[0].type = 1
            inp[0].u.ki.wVk = 0
            inp[0].u.ki.wScan = ord(ch)
            inp[0].u.ki.dwFlags = flags
            inp[0].u.ki.time = 0
            u32.SendInput(1, inp, ctypes.sizeof(INPUT))
            time.sleep(0.02)
        time.sleep(0.04)


def set_clipboard(text):
    """把文本塞进剪贴板 —— 中文走 SendInput 的 UNICODE 扫描码会被拆错字
    （实测「上海」输成「8上」），走剪贴板粘贴才稳。"""
    CF_UNICODETEXT, GMEM_MOVEABLE = 13, 0x0002
    k32 = ctypes.windll.kernel32
    k32.GlobalAlloc.restype = ctypes.c_void_p
    k32.GlobalAlloc.argtypes = [ctypes.c_uint, ctypes.c_size_t]
    k32.GlobalLock.restype = ctypes.c_void_p
    k32.GlobalLock.argtypes = [ctypes.c_void_p]
    k32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    u32.OpenClipboard.argtypes = [ctypes.c_void_p]
    u32.SetClipboardData.restype = ctypes.c_void_p
    u32.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]

    data = text.encode("utf-16-le") + b"\x00\x00"
    h = k32.GlobalAlloc(GMEM_MOVEABLE, len(data))
    p = k32.GlobalLock(h)
    ctypes.memmove(p, data, len(data))
    k32.GlobalUnlock(h)
    u32.OpenClipboard(None)
    u32.EmptyClipboard()
    u32.SetClipboardData(CF_UNICODETEXT, h)
    u32.CloseClipboard()


def paste():
    u32.keybd_event(0x11, 0, 0, 0)          # Ctrl down
    u32.keybd_event(0x56, 0, 0, 0)          # V down
    u32.keybd_event(0x56, 0, 0x0002, 0)     # V up
    u32.keybd_event(0x11, 0, 0x0002, 0)     # Ctrl up
    time.sleep(0.3)


def grab_client(hwnd, path):
    cr = wintypes.RECT()
    u32.GetClientRect(hwnd, ctypes.byref(cr))
    tl = wintypes.POINT(0, 0)
    u32.ClientToScreen(hwnd, ctypes.byref(tl))
    bbox = (tl.x, tl.y, tl.x + cr.right, tl.y + cr.bottom)
    img = ImageGrab.grab(bbox=bbox, all_screens=True)
    img.save(path)
    print(f"截图：{path}  ({img.size[0]} x {img.size[1]})")
    return img.size


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--search", default="", help="点开面板后在搜索框里输入的词")
    ap.add_argument("--tag", default="open", help="输出文件名后缀")
    args = ap.parse_args()

    u32.SetProcessDPIAware()
    shots = os.path.join(HERE, "shots")
    os.makedirs(shots, exist_ok=True)

    # 与 shot_window.py 一致：先确认旧实例真的退干净，否则会抓到旧窗口
    subprocess.run(["taskkill", "/IM", "rd-toolbox.exe", "/F"], capture_output=True)
    time.sleep(1.2)

    srcs = ";".join(os.path.join(HERE, "in", "rd_multi", n) for n in (
        "PurchaseOrder20261016上海.xlsx",
        "PurchaseOrder20261016仪征委外.xlsx",
        "PurchaseOrder20261016合肥委外.xlsx",
    ))
    out = os.path.join(HERE, "out", "UI")
    os.makedirs(out, exist_ok=True)

    env = dict(os.environ)
    env["RD_SELFTEST"] = f"{srcs}|{out}"
    env["RD_UI_SUP"] = "1"        # 清洗完成后由前端自己展开面板，不靠鼠标点
    for k in ("RD_SELFTEST_COST", "RD_SELFTEST_SECOND", "RD_UI_PAGE", "RD_UI_THEME"):
        env.pop(k, None)

    p = subprocess.Popen([sw.EXE], cwd=os.path.dirname(sw.EXE), env=env)
    time.sleep(22)

    hwnd = sw.find_window_by_pid(p.pid)
    if not hwnd:
        print("★ 没找到窗口")
        return 1

    # 与 shot_window.py 同一套提升逻辑：恢复 + 置顶 + 抢前台，缺一不可。
    # 少了 SW_RESTORE / 只 SetForegroundWindow，Windows 的前台锁定会让置顶不生效，
    # 于是鼠标点击落到**别的程序**上（实测点到微信，截图抓回来一整屏聊天记录）。
    SW_RESTORE, HWND_TOPMOST = 9, wintypes.HWND(-1)
    SWP_NOMOVE, SWP_NOSIZE = 0x0002, 0x0001

    def raise_window():
        u32.ShowWindow(hwnd, SW_RESTORE)
        u32.SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE)
        u32.SetForegroundWindow(hwnd)

    raise_window()
    time.sleep(0.7)
    for _ in range(6):
        if u32.GetForegroundWindow() == hwnd:
            break
        u32.SetForegroundWindow(hwnd)
        time.sleep(0.3)

    # 再问一次系统：这个点最顶层的是不是我们 —— 不是就别点了，点了也是点别人
    if sw.top_window_at(700, 400) not in (hwnd, 0):
        print("★ 窗口被别的程序盖住，点击会落错地方，放弃本次截图")
        subprocess.run(["taskkill", "/IM", "rd-toolbox.exe", "/F"], capture_output=True)
        return 2

    # 面板由 RD_UI_SUP=1 自动展开，这里不再点按钮 —— 鼠标点击会和"展开→聚焦→
    # 滚动"打架：mouseup 时按钮已随页面移走，click 落到外面，面板展开又立刻收起。
    BTN_Y = 384
    grab_client(hwnd, os.path.join(shots, f"v10_sup_{args.tag}.png"))

    if args.search:
        # 搜索框：面板顶（按钮下方 12px）+ 面板内边距 12px + 半高
        click(hwnd, 600, BTN_Y + 57)
        set_clipboard(args.search)
        paste()
        time.sleep(0.6)
        grab_client(hwnd, os.path.join(shots, f"v10_sup_{args.tag}_search.png"))

    subprocess.run(["taskkill", "/IM", "rd-toolbox.exe", "/F"], capture_output=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
