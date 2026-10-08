# -*- coding: utf-8 -*-
"""
exe 界面级验收：真启动打包后的 exe，确认
  1. 窗口能打开（tkinter 被正确打进包）
  2. 窗口标题正确
  3. 标题栏 / 任务栏图标**真的挂上了**（WM_GETICON 返回非 0）—— 证明 set_window_icon 在冻结环境可用
  4. 截图存证
然后自动关掉进程。

用法：python verify_exe_gui.py [exe] [输出截图]
"""
import ctypes
import os
import subprocess
import sys
import time
from ctypes import wintypes

EXE = sys.argv[1] if len(sys.argv) > 1 else r"D:\calculator_python\pythonProject1\dist\手工BOM预处理.exe"
SHOT = sys.argv[2] if len(sys.argv) > 2 else r"D:\calculator_python\BOM预处理\v1.0\exe_界面截图.png"
TITLE = "手工 BOM 预处理程序  v1.0"

# ⚠️ 本脚本自己也要 DPI 感知：否则 GetWindowRect/GetSystemMetrics 返回的是
#    被系统虚拟化过的坐标（本机 150% 缩放），裁剪框会偏、截图带上桌面边角。
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

PASS, FAIL = [], []


def chk(cond, msg):
    (PASS if cond else FAIL).append(msg)
    print("  [%s] %s" % ("OK" if cond else "!!", msg))
    return cond


u = ctypes.windll.user32
u.FindWindowW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
u.FindWindowW.restype = ctypes.c_void_p
u.GetClassNameW.argtypes = [ctypes.c_void_p, wintypes.LPWSTR, ctypes.c_int]
u.GetClassNameW.restype = ctypes.c_int
u.IsWindowVisible.argtypes = [ctypes.c_void_p]
u.IsWindowVisible.restype = wintypes.BOOL
u.GetWindowRect.argtypes = [ctypes.c_void_p, ctypes.POINTER(wintypes.RECT)]
u.GetWindowRect.restype = wintypes.BOOL
u.SendMessageW.restype = ctypes.c_ssize_t
u.SetForegroundWindow.argtypes = [ctypes.c_void_p]
u.GetSystemMetrics.restype = ctypes.c_int
WM_GETICON, ICON_SMALL, ICON_BIG = 0x7F, 0, 1

print("=" * 70)
print("启动：%s" % EXE)
print("=" * 70)

proc = subprocess.Popen([EXE], cwd=os.path.dirname(EXE),
                        stdin=subprocess.DEVNULL,
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

hwnd = None
try:
    # ---- 1. 等窗口出现 ----
    for _ in range(80):                      # 最多 40s（onefile 首次解压会慢）
        hwnd = u.FindWindowW(None, TITLE)
        if hwnd:
            break
        if proc.poll() is not None:
            break
        time.sleep(0.5)

    chk(proc.poll() is None, "进程存活（未崩溃退出）")
    if not chk(bool(hwnd), "找到标题为「%s」的窗口" % TITLE):
        raise SystemExit(1)

    buf = ctypes.create_unicode_buffer(256)
    u.GetClassNameW(ctypes.c_void_p(hwnd), buf, 256)
    print("       窗口类名 = %s" % buf.value)
    chk(buf.value.startswith("Tk"), "是 Tk 顶层窗口")
    chk(u.IsWindowVisible(ctypes.c_void_p(hwnd)), "窗口可见")

    # ---- 2. 图标真的挂上了吗（WM_GETICON 非 0 = 已生效）----
    print("\n  -- 窗口图标 --")
    small = u.SendMessageW(ctypes.c_void_p(hwnd), WM_GETICON, ICON_SMALL, 0)
    big = u.SendMessageW(ctypes.c_void_p(hwnd), WM_GETICON, ICON_BIG, 0)
    print("       WM_GETICON ICON_SMALL = %s" % small)
    print("       WM_GETICON ICON_BIG   = %s" % big)
    chk(bool(small) or bool(big), "窗口图标已挂载（非 0）")

    # ---- 3. 截图 ----
    u.SetForegroundWindow(ctypes.c_void_p(hwnd))
    time.sleep(1.2)
    try:
        from PIL import ImageGrab
        rc = wintypes.RECT()
        u.GetWindowRect(ctypes.c_void_p(hwnd), ctypes.byref(rc))
        img = ImageGrab.grab(all_screens=True)          # 物理像素
        # DPI 缩放：逻辑坐标 -> 物理像素
        k = img.width / float(u.GetSystemMetrics(0) or img.width)
        box = (int(rc.left * k), int(rc.top * k), int(rc.right * k), int(rc.bottom * k))
        img.crop(box).save(SHOT)
        print("\n       截图 -> %s  (%dx%d，缩放系数 %.3f)"
              % (SHOT, box[2] - box[0], box[3] - box[1], k))
        chk(os.path.getsize(SHOT) > 3000, "截图有内容")
    except Exception as e:
        print("\n       截图失败：%s" % e)

finally:
    if proc.poll() is None:
        proc.terminate()
        try:
            proc.wait(timeout=10)
        except Exception:
            proc.kill()
        print("\n       已关闭 exe 进程")

print("\n" + "=" * 70)
print("通过 %d 项，失败 %d 项" % (len(PASS), len(FAIL)))
for m in FAIL:
    print("  !! %s" % m)
print("=" * 70)
sys.exit(1 if FAIL else 0)
