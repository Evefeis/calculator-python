# -*- coding: utf-8 -*-
"""
启动过程抓帧 v2：从**外部**盯着真实入口跑起来的那几秒，每 ~60ms 采一帧。

用法：
    python _capture_startup.py <被测脚本.py> <标签>

关键修正（v1 踩的两个坑）：
  1) 只按窗口标题找窗 → 会抓到**用户当前已开着的旧实例**。
     改为按 **被测子进程的 PID** 认窗（EnumWindows + GetWindowThreadProcessId）。
  2) 用「整窗非白占比」判空白 → 标题栏+边框永远不算白，永远判不出空窗。
     改为只量**客户区**（GetClientRect + ClientToScreen），并用
     「与主色调不同的像素占比」作为细节度：空窗 ≈ 0，铺满控件的窗明显 > 0。
"""
import os
import sys
import time
import ctypes
import ctypes.wintypes as wintypes
import subprocess

from PIL import ImageGrab

TITLE_KEY = "BOM 成本核算工作台"
PYW = r"D:\calculator_python\pythonProject1\.venv\Scripts\pythonw.exe"

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    ctypes.windll.user32.SetProcessDPIAware()

u = ctypes.windll.user32
k32 = ctypes.windll.kernel32
u.FindWindowW.restype = wintypes.HWND
u.FindWindowW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
u.EnumWindows.restype = wintypes.BOOL
u.EnumWindows.argtypes = [ctypes.c_void_p, wintypes.LPARAM]
# ★ 64 位下没设 argtypes 的函数会按 32 位 int 传参 → HWND 被截断 → 窗口枚举恒为空。
#   下面每个用到的 user32 函数都必须显式声明参数类型。
u.IsWindowVisible.argtypes = [wintypes.HWND]
u.IsWindowVisible.restype = wintypes.BOOL
u.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
u.GetWindowTextW.restype = ctypes.c_int
u.GetWindowTextLengthW.argtypes = [wintypes.HWND]
u.GetWindowTextLengthW.restype = ctypes.c_int
u.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
u.GetWindowThreadProcessId.restype = wintypes.DWORD
u.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int,
                           ctypes.c_int, ctypes.c_int, ctypes.c_uint]
u.SetWindowPos.restype = wintypes.BOOL
u.ClientToScreen.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.POINT)]
u.ClientToScreen.restype = wintypes.BOOL
u.SystemParametersInfoW.argtypes = [wintypes.UINT, wintypes.UINT, ctypes.c_void_p, wintypes.UINT]
u.SystemParametersInfoW.restype = wintypes.BOOL
CB = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)


class RECT(ctypes.Structure):
    _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long),
                ("right", ctypes.c_long), ("bottom", ctypes.c_long)]


u.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(RECT)]
u.GetClientRect.argtypes = [wintypes.HWND, ctypes.POINTER(RECT)]

HWND_TOPMOST = -1
SWP_NOSIZE, SWP_NOMOVE, SWP_NOACTIVATE = 0x0001, 0x0002, 0x0010
here = os.path.dirname(os.path.abspath(__file__))
_PMAP = None
_PMAP_TS = 0.0


def work_area():
    r = RECT()
    u.SystemParametersInfoW(0x0030, 0, ctypes.byref(r), 0)
    return r


def windows_of_pid(pid):
    """列出属于 pid（或其任意后代进程）的顶层可见窗口 (hwnd, title)。

    ★ 坑：venv 里的 python.exe / pythonw.exe 是**转发器**，真正跑脚本的是它 spawn 的
      子进程，所以窗口所属 PID ≠ Popen 返回的 pid。必须按**进程树祖先**判定。
    """
    out = []
    parent = process_parent_map()

    def is_ours(p):
        seen = 0
        cur = p
        while cur and cur != 0 and seen < 12:
            if cur == pid:
                return True
            cur = parent.get(cur, 0)
            seen += 1
        return False

    def cb(hwnd, lparam):
        p = wintypes.DWORD()
        u.GetWindowThreadProcessId(hwnd, ctypes.byref(p))
        if u.IsWindowVisible(hwnd) and is_ours(p.value):
            n = u.GetWindowTextLengthW(hwnd)
            buf = ctypes.create_unicode_buffer(n + 1)
            u.GetWindowTextW(hwnd, buf, n + 1)
            out.append((hwnd, buf.value))
        return True

    u.EnumWindows(CB(cb), 0)
    return out


class PROCESSENTRY32(ctypes.Structure):
    _fields_ = [("dwSize", wintypes.DWORD), ("cntUsage", wintypes.DWORD),
                ("th32ProcessID", wintypes.DWORD),
                ("th32DefaultHeapID", ctypes.POINTER(ctypes.c_ulong)),
                ("th32ModuleID", wintypes.DWORD), ("cntThreads", wintypes.DWORD),
                ("th32ParentProcessID", wintypes.DWORD),
                ("pcPriClassBase", ctypes.c_long), ("dwFlags", wintypes.DWORD),
                ("szExeFile", ctypes.c_char * 260)]


def process_parent_map(ttl=0.5):
    """pid -> ppid 映射（带 0.5s 缓存，避免每帧都全量快照）"""
    global _PMAP, _PMAP_TS
    now = time.time()
    if _PMAP is not None and (now - _PMAP_TS) < ttl:
        return _PMAP
    k32 = ctypes.windll.kernel32
    TH32CS_SNAPPROCESS = 0x00000002
    k32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
    k32.CreateToolhelp32Snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
    k32.Process32First.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32)]
    k32.Process32Next.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32)]
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    snap = k32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
    m = {}
    if snap not in (0, -1):
        e = PROCESSENTRY32()
        e.dwSize = ctypes.sizeof(PROCESSENTRY32)
        if k32.Process32First(snap, ctypes.byref(e)):
            while True:
                m[e.th32ProcessID] = e.th32ParentProcessID
                if not k32.Process32Next(snap, ctypes.byref(e)):
                    break
        k32.CloseHandle(snap)
    _PMAP, _PMAP_TS = m, now
    return m


def client_rect_on_screen(hwnd):
    cr = RECT()
    u.GetClientRect(hwnd, ctypes.byref(cr))
    pt = wintypes.POINT(0, 0)
    u.ClientToScreen(hwnd, ctypes.byref(pt))
    return (pt.x, pt.y, pt.x + (cr.right - cr.left), pt.y + (cr.bottom - cr.top))


def detail_ratio(img):
    """客户区里「与主色调不同」的像素占比 —— 空窗≈0，有控件>0"""
    small = img.convert("RGB")
    if small.width > 400:                      # 缩小以免太慢
        small = small.resize((400, max(1, int(small.height * 400.0 / small.width))))
    px = list(small.getdata())
    if not px:
        return 0.0
    from collections import Counter
    mode = Counter(px).most_common(1)[0][0]
    diff = sum(1 for c in px if abs(c[0] - mode[0]) > 12 or abs(c[1] - mode[1]) > 12
               or abs(c[2] - mode[2]) > 12)
    return diff / float(len(px))


def main():
    target = os.path.abspath(sys.argv[1])
    label = sys.argv[2]
    if not os.path.isfile(target):
        print("被测脚本不存在：", target)
        return
    wa = work_area()
    wcx, wcy = wa.left + (wa.right - wa.left) // 2, wa.top + (wa.bottom - wa.top) // 2
    print("工作区 = %dx%d，中心 = (%d, %d)" % (wa.right - wa.left, wa.bottom - wa.top, wcx, wcy))
    print("被测脚本 =", target)
    print("=" * 100)
    print("%9s  %-26s  %-22s  %-9s  %s" % ("t(ms)", "整窗矩形(l,t,r,b)", "客户区尺寸", "细节度", "判定"))
    print("-" * 100)

    t0 = time.perf_counter()
    log = open(os.path.join(here, "_cap_%s_child.log" % label), "w", encoding="utf-8", errors="replace")
    p = subprocess.Popen([PYW, target], stdout=log, stderr=subprocess.STDOUT,
                         cwd=os.path.dirname(target))
    child_pid = p.pid
    topmost_done = set()
    prev = None
    frames = []
    blank_png = full_png = None
    last_grab = 0.0
    GRAB_EVERY = 0.25          # 每 250ms 才抓一次像素（抓图会和子进程抢 GDI，越少越准）
    first_seen = None
    first_ratio = None

    while True:
        t = (time.perf_counter() - t0) * 1000.0
        if t > 9000:
            break
        wins = [w for w in windows_of_pid(child_pid) if TITLE_KEY in w[1]]
        if wins:
            hwnd = wins[0][0]
            if hwnd not in topmost_done:
                u.SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0,
                               SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE)
                topmost_done.add(hwnd)
            r = RECT()
            u.GetWindowRect(hwnd, ctypes.byref(r))
            cw, chh = r.right - r.left, r.bottom - r.top
            rect_s = "%d,%d,%d,%d" % (r.left, r.top, r.right, r.bottom)
            if first_seen is None:
                first_seen = (t, rect_s)      # ★ 首次出现：只靠矩形轮询，40ms 精度、几乎零干扰
            if t - last_grab >= GRAB_EVERY * 1000.0:
                last_grab = t
                shot = ratio = None
                try:
                    box = client_rect_on_screen(hwnd)
                    shot = ImageGrab.grab(box, all_screens=True)
                    ratio = detail_ratio(shot)
                except Exception:
                    pass
                if first_ratio is None and ratio is not None:
                    first_ratio = ratio
                key = (rect_s, None if ratio is None else round(ratio, 3))
                if key != prev:
                    exp_l = wa.left + (wa.right - wa.left - cw) // 2
                    exp_t = wa.top + (wa.bottom - wa.top - chh) // 2
                    centered = abs(r.left - exp_l) <= 3 and abs(r.top - exp_t) <= 3
                    if ratio is None:
                        verdict = "?"
                    elif ratio < 0.02:
                        verdict = "★空白/近空窗"
                    else:
                        verdict = "有内容"
                    print("%9.0f  %-26s  %-22s  %-9s  %s%s"
                          % (t, rect_s, "%dx%d" % (cw, chh),
                             "%.2f%%" % (ratio * 100) if ratio is not None else "-",
                             verdict,
                             "  ← 应为(%d,%d) 居中=%s" % (exp_l, exp_t, "是" if centered else "否")),
                          flush=True)
                    if ratio is not None and ratio < 0.02 and blank_png is None and shot is not None:
                        blank_png = shot.copy()
                    if ratio is not None and ratio >= 0.02 and full_png is None and shot is not None:
                        full_png = shot.copy()
                    prev = key
                frames.append((t, rect_s, ratio))
        time.sleep(0.04)

    try:
        p.terminate(); p.wait(timeout=5)
    except Exception:
        p.kill()
    log.close()

    if blank_png is not None:
        bp = os.path.join(here, "%s_blank.png" % label); blank_png.save(bp)
        print("\n已存空白帧：%s" % bp)
    if full_png is not None:
        fp = os.path.join(here, "%s_full.png" % label); full_png.save(fp)
        print("已存完整帧：%s" % fp)

    n_blank = sum(1 for f in frames if f[2] is not None and f[2] < 0.02)
    print()
    print("=" * 100)
    print("采样帧数 = %d，其中空白/近空帧 = %d" % (len(frames), n_blank))
    if first_seen:
        print("★ 窗口首次出现（40ms 轮询，最准）：t=%.0f ms  矩形=%s" % first_seen)
    if first_ratio is not None:
        print("★ 首次出现后第一次抓到的内容细节度 = %.2f%%  → %s"
              % (first_ratio * 100, "完整界面" if first_ratio >= 0.02 else "空白/近空"))
    if n_blank:
        tb = [f[0] for f in frames if f[2] is not None and f[2] < 0.02]
        print("★ 空白/近空窗存续：%.0f ms ~ %.0f ms（约 %.0f ms）" % (tb[0], tb[-1], tb[-1] - tb[0]))
        seen = []
        for f in frames:
            if f[2] is not None and f[2] < 0.02 and f[1] not in seen:
                seen.append(f[1]); print("     空白期矩形：%s" % f[1])
    else:
        print("★ 全程没有出现过空白窗")
    print("★ 首次出现即「有内容」= %s" % (first_ratio is not None and first_ratio >= 0.02))


if __name__ == "__main__":
    main()
