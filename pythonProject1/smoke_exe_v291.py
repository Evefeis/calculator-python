# -*- coding: utf-8 -*-
"""
成本核算 v2.9.1 打包后 exe 冒烟测试（无需人工点界面）

做四件事：
  1. 启动 exe，记录「进程起来 → 主窗口可见」的耗时
  2. 枚举顶层窗口，按标题断言（应含 `v2.9.1`），并核对窗口是否**居中**
     —— 顺带验证 v2.9.0 起引入的「先藏后显」是否在 frozen 模式下也生效：
        旧行为下会先出现一个 200x200 的空窗，本脚本会把它记成「空白窗提前出现」
  3. 抓一张主窗口截图，落盘供人工看一眼（确认 logo / 图标 / 日志区正常）
  4. 发 WM_CLOSE 优雅退出，确认进程真的结束

判据：
  - 主窗口标题含 v2.9.1
  - 主窗口尺寸接近设计尺寸（>= 1000x600）
  - 主窗口水平居中（误差 <= 40 px）
  - 没有出现「小尺寸空白窗」（宽高均 < 400 且标题不含 v2.9.1）
  - 进程可被 WM_CLOSE 关掉
"""
import ctypes
import ctypes.wintypes as wt
import os
import subprocess
import sys
import time

user32 = ctypes.windll.user32
user32.SetProcessDPIAware()

EXE = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
    os.path.dirname(os.path.abspath(__file__)), 'dist', '成本核算v2.9.1.exe')
SHOT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), '自检截图_exe')
TITLE_KEY = 'v2.9.1'

results = []


def check(name, ok, note=''):
    results.append((name, bool(ok), note))
    print('  [%s] %-42s %s' % ('OK' if ok else 'XX', name, note))


def enum_windows(only_pids=None):
    """返回 [(hwnd, title, cls, (l,t,r,b), pid)]，可按 pid 白名单过滤。

    ★ only_pids 很关键：不清过滤会把桌面上任何小窗（实测抓到 PixPin 的 156x156
      悬浮窗）当成「本程序提前冒出的空白窗」，报出假失败。
    """
    out = []

    @ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
    def cb(hwnd, lparam):
        if not user32.IsWindowVisible(hwnd):
            return True
        pid = wt.DWORD()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        if only_pids is not None and pid.value not in only_pids:
            return True
        n = user32.GetWindowTextLengthW(hwnd)
        if n == 0:
            return True
        buf = ctypes.create_unicode_buffer(n + 2)
        user32.GetWindowTextW(hwnd, buf, n + 2)
        cls = ctypes.create_unicode_buffer(256)
        user32.GetClassNameW(hwnd, cls, 256)
        rc = wt.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(rc))
        out.append((hwnd, buf.value, cls.value,
                    (rc.left, rc.top, rc.right, rc.bottom), pid.value))
        return True

    user32.EnumWindows(cb, 0)
    return out


def work_area():
    rc = wt.RECT()
    user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rc), 0)  # SPI_GETWORKAREA
    return rc.left, rc.top, rc.right, rc.bottom


print('=' * 78)
print('  成本核算 v2.9.1 exe 冒烟')
print('  exe: %s' % EXE)
print('=' * 78)

if not os.path.exists(EXE):
    print('★ exe 不存在：%s' % EXE)
    sys.exit(2)

if not os.path.isdir(SHOT_DIR):
    os.makedirs(SHOT_DIR)

pid_before = set()


def pids_of(name):
    r = subprocess.run(['tasklist', '/FI', 'IMAGENAME eq %s' % name, '/FO', 'CSV', '/NH'],
                       capture_output=True, text=True, errors='replace')
    s = set()
    for line in (r.stdout or '').splitlines():
        parts = [p.strip('"') for p in line.split('","')]
        if len(parts) > 1 and parts[1].isdigit():
            s.add(int(parts[1]))
    return s


exe_name = os.path.basename(EXE)
before = pids_of(exe_name)
live = set(before)

t0 = time.time()
proc = subprocess.Popen([EXE], cwd=os.path.dirname(EXE))
print('\n── 1. 启动 ──')
print('  Popen pid = %d' % proc.pid)

main_win = None
blank_win = None
first_seen = None
to_visible = None
deadline = t0 + 40
_poll = 0
while time.time() < deadline:
    time.sleep(0.05)
    _poll += 1
    if _poll % 5 == 1:                # tasklist 本身约 100 ms，别每轮都调
        live = pids_of(exe_name)      # onefile 是 bootloader 父进程 + 真正跑界面的子进程
    wins = enum_windows(only_pids=live)
    for hwnd, title, cls, rect, wpid in wins:
        w, h = rect[2] - rect[0], rect[3] - rect[1]
        if w <= 0 or h <= 0:
            continue
        if cls in ('ConsoleWindowClass', 'CASCADIA_HOSTING_WINDOW_CLASS'):
            continue
        if TITLE_KEY in title:
            if main_win is None:
                main_win = (hwnd, title, cls, rect)
                to_visible = time.time() - t0
        elif w < 400 and h < 400 and first_seen is None:
            first_seen = time.time() - t0
            blank_win = (hwnd, title, cls, rect)
    if main_win is not None:
        break

if main_win is None:
    print('★ 40 s 内没等到标题含 %s 的主窗口' % TITLE_KEY)
    proc.kill()
    sys.exit(3)

hwnd, title, cls, rect = main_win
w, h = rect[2] - rect[0], rect[3] - rect[1]
wa = work_area()
cx_screen = (wa[0] + wa[2]) / 2.0
cx_win = (rect[0] + rect[2]) / 2.0
dx = abs(cx_win - cx_screen)

print('\n── 2. 主窗口 ──')
print('  标题     : %s' % title)
print('  尺寸     : %d x %d' % (w, h))
print('  位置     : %d,%d ~ %d,%d' % rect)
print('  工作区   : %d,%d ~ %d,%d（中心 x=%.0f）' % (wa[0], wa[1], wa[2], wa[3], cx_screen))
print('  水平偏移 : %.0f px' % dx)
print('  可见耗时 : %.2f s' % to_visible)
check('标题含 v2.9.1', TITLE_KEY in title, title[:60])
check('主窗口尺寸 >= 1000x600', w >= 1000 and h >= 600, '%dx%d' % (w, h))
check('水平居中（偏差 <= 40px）', dx <= 40, '偏差 %.0f px' % dx)
check('未出现小尺寸空白窗', blank_win is None,
      '' if blank_win is None else '★ 抓到 %s %dx%d @%.2fs' % (
          blank_win[1][:30], blank_win[3][2] - blank_win[3][0],
          blank_win[3][3] - blank_win[3][1], first_seen))
check('窗口可见耗时 <= 15s（onefile 解包 + 建界面）', to_visible <= 15, '%.2f s' % to_visible)

# ---- 截图
print('\n── 3. 截图 ──')
try:
    user32.SetForegroundWindow(hwnd)
    time.sleep(0.6)
    from PIL import ImageGrab
    pad = 8
    box = (rect[0] - pad, rect[1] - pad, rect[2] + pad, rect[3] + pad)
    img = ImageGrab.grab(bbox=box, all_screens=True)
    shot = os.path.join(SHOT_DIR, 'exe_01_main.png')
    img.save(shot)
    print('  已存 %s  (%d x %d)' % (shot, img.width, img.height))
    check('截图已产出', os.path.getsize(shot) > 10000, '%d B' % os.path.getsize(shot))
except Exception as e:
    check('截图已产出', False, '异常：%s' % e)

# ---- 关闭
print('\n── 4. 优雅关闭 ──')
WM_CLOSE = 0x0010
user32.PostMessageW(hwnd, WM_CLOSE, 0, 0)
t1 = time.time()
closed = False
while time.time() - t1 < 15:
    time.sleep(0.2)
    if proc.poll() is not None:
        closed = True
        break
    if not user32.IsWindow(hwnd):
        closed = True
        break
check('WM_CLOSE 后进程退出', closed, '%.2f s' % (time.time() - t1))
if not closed:
    proc.kill()
    check('（兜底 kill）', True, '已强杀')

print('\n' + '=' * 78)
np_ok = sum(1 for _, ok, _ in results if ok)
print('  总计 %d 项 / 通过 %d 项 / 失败 %d 项' % (len(results), np_ok, len(results) - np_ok))
print('=' * 78)
sys.exit(0 if np_ok == len(results) else 1)
