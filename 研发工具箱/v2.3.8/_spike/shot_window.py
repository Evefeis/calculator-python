# -*- coding: utf-8 -*-
"""只截「工具箱窗口本身」（按物理像素裁切），用于逐像素看布局。

和 shot_shell.py 的区别：那个截全屏（给用户看整体观感），这个裁剪到窗口
客户区，方便核对字号、留白、是否出滚动条。

用法：
    python shot_window.py [--cost|--second] [--name x.png] [--wait 秒]
                          [--page home|settings] [--theme light|warm|blue]
                          [--dbs "a.xlsx;b.xlsx"] [--down N] [--keep-scroll]

    --down N  先回顶部再往下滚 N 格 —— 长页面（三页的卡 4/5「结果预览 + 运行日志」
              在折叠线以下）要看下半部分就靠它。滚轮事件必须落在 `<main>` 上，
              所以脚本把光标放在 main 的 12px 内边距处再滚。
    --theme   强制三套主题之一（只影响本次截图，不写进本机偏好）。
"""

import ctypes
import os
import subprocess
import sys
import time
from ctypes import wintypes

from PIL import ImageGrab

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
EXE = os.path.join(ROOT, "src-tauri", "target", "release", "rd-toolbox.exe")
# 窗口标题（只用于比对 / 日志；真正定位窗口走 PID —— 见 find_window_by_pid）
TITLE = "派能科技 · 研发工具箱 v2.3.8"

# 左侧栏宽度（CSS px，与 app.css 的 .sidebar 一致）——截图脚本要用它把滚轮落点
# 从侧栏上挪到 main 自己的左内边距里：落在侧栏上滚的是侧栏导航，main 一动不动。
SIDEBAR_W = 152

BOM_DIR_TR5 = r"D:\工作\在研项目\M9PACK\TR5\原始数据"
LEGACY_SECOND_CFG = (r"D:\calculator_python\研发工具箱\v2.3.7\工具源码"
                     r"\second_source_config.json")

user32 = ctypes.windll.user32


def find_window_by_pid(pid):
    """按进程号找顶层窗口 —— 比 FindWindowW(按标题找) 可靠得多。

    ★ 连跑多张时，上一个实例可能还没退干净（taskkill 返回不代表已退出），
      FindWindowW 会返回**旧窗口**：标题一模一样，但内容是上一张的页面 ——
      表现为「截设置页却得到二供页」「截二供页却得到订单清洗页」，而且单跑
      永远复现不出来（踩过两次）。按 PID 匹配就只认本次 Popen 起来的那个进程。
    """
    found = []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def cb(hwnd, _lparam):
        wpid = wintypes.DWORD()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(wpid))
        if wpid.value != pid or not user32.IsWindowVisible(hwnd):
            return True
        if user32.GetWindowTextLengthW(hwnd) > 0:
            found.append(hwnd)
            return False          # 找到就停
        return True

    user32.EnumWindows(cb, 0)
    return found[0] if found else 0


# ★ 显式声明参数类型：SetWindowPos 的 hwndInsertAfter 是**指针**，不声明的话
#   传 -1（HWND_TOPMOST）会按 32 位 int 走，置顶可能整个不生效。
user32.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND, ctypes.c_int,
                                ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_uint]
user32.SetWindowPos.restype = wintypes.BOOL
user32.WindowFromPoint.argtypes = [wintypes.POINT]
user32.WindowFromPoint.restype = wintypes.HWND
user32.GetAncestor.argtypes = [wintypes.HWND, ctypes.c_uint]
user32.GetAncestor.restype = wintypes.HWND
user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
user32.GetWindowThreadProcessId.restype = wintypes.DWORD

GA_ROOT = 2


def top_window_at(x, y):
    """这个屏幕坐标上最顶层的窗口（取顶层祖先）—— 遮挡检测用。

    ★ 为什么不用「抓一小块像素看颜色」判：三套主题的界面都是浅色底，**企业微信的
      置顶会话窗口也是白的**，判色永远「通过」，于是截出来是别人的聊天记录
      （真实踩过）。问系统「这个点归哪个窗口」才是准的。
    """
    h = user32.WindowFromPoint(wintypes.POINT(int(x), int(y)))
    if not h:
        return 0
    return user32.GetAncestor(h, GA_ROOT) or h


def main():
    user32.SetProcessDPIAware()

    name = "window.png"
    cost = False
    second = False
    wait = 16.0
    top = True
    down = 0
    ui_page = ""          # RD_UI_PAGE：直接落到哪一页（home / settings / cost / second / rd）
    ui_theme = ""         # RD_UI_THEME=<light|warm|blue>：强制主题（**不落盘**，只影响本次截图）
    dbs_raw = ""          # --dbs "a.xlsx;b.xlsx"：成本页启动即挂这几个价格参考库
    rd_files = ""         # --rd-files "a.xlsx;b.xlsx;c.xlsx"：订单清洗页挂多份源文件
    argv = sys.argv[1:]
    for i, a in enumerate(argv):
        if a == "--name" and i + 1 < len(argv):
            name = argv[i + 1]
        if a == "--cost":
            cost = True
        if a == "--second":
            second = True
        if a == "--wait" and i + 1 < len(argv):
            wait = float(argv[i + 1])
        if a == "--keep-scroll":
            top = False
        if a == "--down" and i + 1 < len(argv):
            down = int(argv[i + 1])      # 往下滚 N 格（看长页面的下半部分）
        if a == "--page" and i + 1 < len(argv):
            ui_page = argv[i + 1]        # 首页 / 设置页截图用（这两页没有自检任务）
        if a == "--theme" and i + 1 < len(argv):
            ui_theme = argv[i + 1]       # light / warm / blue
        if a == "--dbs" and i + 1 < len(argv):
            dbs_raw = argv[i + 1]        # 分号分隔；只挂价格参考库，不自动跑核算
        if a == "--rd-files" and i + 1 < len(argv):
            rd_files = argv[i + 1]       # 分号分隔；订单清洗页一次挂多份源文件

    env = dict(os.environ)
    env.pop("RD_SELFTEST_COST_DBS", None)    # 默认不带，只有 --dbs 显式给了才设

    if dbs_raw:
        # 只挂价格参考库：验证成本页卡 3「添加参考库」的界面刷新。
        # 不设 RD_SELFTEST_COST —— 免得顺带跑一遍完整核算、把界面搅乱。
        env["RD_SELFTEST_COST_DBS"] = dbs_raw
        for k in ("RD_SELFTEST", "RD_SELFTEST_COST", "RD_SELFTEST_SECOND"):
            env.pop(k, None)
    elif ui_page:
        # 指定了 --page = 只想看那一页的界面（首页 / 设置页没有「跑一遍」这回事），
        # 把三个自检变量都摘掉，纯看界面。要「落到某页并跑一遍」就用 --cost /
        # --second / 默认的 RD 自检 —— 那几条路径都不传 --page。
        for k in ("RD_SELFTEST", "RD_SELFTEST_COST", "RD_SELFTEST_SECOND"):
            env.pop(k, None)
    elif cost:
        # 成本核算自检：真实 BOM + 真实参考库 + 真实输出目录
        bom = r"D:\工作\成本核算-脚本版\原始数据\260901-2PCBA01-20243.xlsx"
        out = os.path.join(HERE, "out", "cost_ui")
        os.makedirs(out, exist_ok=True)
        env["RD_SELFTEST_COST"] = f"{bom}|{out}"
        env.pop("RD_SELFTEST", None)
        env.pop("RD_SELFTEST_SECOND", None)
    elif second:
        # 二供识别自检：真实 BOM + 老配置里的 5 个采购订单库 + 输出目录
        import json

        bom = os.path.join(BOM_DIR_TR5, "260910-11HM9A200LA-20002.xlsx")
        out = os.path.join(HERE, "out", "second_ui")
        os.makedirs(out, exist_ok=True)
        dbs = []
        try:
            with open(LEGACY_SECOND_CFG, "r", encoding="utf-8") as f:
                for d in (json.load(f).get("po_db_list") or []):
                    p = d.get("path") if isinstance(d, dict) else str(d)
                    if p and os.path.exists(p):
                        dbs.append(p)
        except Exception as e:
            print(f"读老配置失败：{e}")
        env["RD_SELFTEST_SECOND"] = f"{bom}|{out}|{','.join(dbs)}"
        env.pop("RD_SELFTEST", None)
        env.pop("RD_SELFTEST_COST", None)
    else:
        # 订单清洗自检：默认单份；给了 --rd-files 就按分号挂多份
        # （RD_SELFTEST 的格式是 "<源文件>[;<源文件>…]|<输出目录>"，
        #   多份正是「各法人一周的订单一并合并」的实际用法 —— 单测多选那条改动）
        srcs = rd_files or os.path.join(HERE, "in", "spike_A_区域总表.xlsx")
        env["RD_SELFTEST"] = srcs + "|" + os.path.join(HERE, "out", "UI")
        os.makedirs(os.path.join(HERE, "out", "UI"), exist_ok=True)
        env.pop("RD_SELFTEST_COST", None)
        env.pop("RD_SELFTEST_SECOND", None)

    # 界面自检开关（Rust 侧 cmd_app_info 透传给前端；正常启动时不存在）
    if ui_page:
        env["RD_UI_PAGE"] = ui_page
    if ui_theme:
        env["RD_UI_THEME"] = ui_theme
    else:
        env.pop("RD_UI_THEME", None)

    # ★ taskkill 返回 ≠ 进程已经退干净。连跑多张时（for 循环里连着截成本页 / 首页 /
    #   设置页），上一个实例可能还活着，新实例起来后 FindWindowW 会抓到**旧窗口**
    #   —— 页面状态还是上一张的，表现为「截设置页却得到二供页」这种落错页，
    #   而且两次单跑都复现不出来，极易误判成前端路由坏了。这里等它真的从任务列表
    #   里消失再往下走。
    subprocess.run(["taskkill", "/IM", "rd-toolbox.exe", "/F"], capture_output=True)
    for _ in range(24):
        gone = False
        try:
            # errors="replace"：中文 Windows 的 tasklist 输出是 GBK，按 UTF-8 解会抛
            # UnicodeDecodeError，不能让它把截图流程带崩
            q = subprocess.run(["tasklist", "/FI", "IMAGENAME eq rd-toolbox.exe"],
                               capture_output=True, text=True, errors="replace")
            gone = "rd-toolbox.exe" not in (q.stdout or "")
        except Exception:
            gone = True      # 拿不到列表就往下走，别把截图流程卡死
        if gone:
            break
        time.sleep(0.25)
    else:
        print("  （旧实例仍在，强杀一次再走）")
        subprocess.run(["taskkill", "/IM", "rd-toolbox.exe", "/F"], capture_output=True)
        time.sleep(1.0)

    p = subprocess.Popen([EXE], cwd=os.path.dirname(EXE), env=env)
    time.sleep(wait)

    hwnd = find_window_by_pid(p.pid)
    if not hwnd:
        print("★ 没找到窗口")
        subprocess.run(["taskkill", "/IM", "rd-toolbox.exe", "/F"], capture_output=True)
        return 1

    r = wintypes.RECT()
    user32.GetWindowRect(hwnd, ctypes.byref(r))
    ow, oh = r.right - r.left, r.bottom - r.top
    cr = wintypes.RECT()

    # ★ 截图前把目标窗口提到最前，并且**一直保持 TOPMOST 到截完图**。
    #   原来写的是 TOPMOST → 立刻 NOTOPMOST → SetForegroundWindow，结果只要
    #   有别的程序（微信 / 聊天窗之类）在这一瞬间抢前台，就会盖住我们、截到别人
    #   （踩过两次：截到过 WPS、截到过微信）。TOPMOST 的层级高于普通前台窗口，
    #   所以「顶置着截、截完再撤」最稳。
    SW_RESTORE, HWND_TOPMOST, HWND_NOTOPMOST = 9, wintypes.HWND(-1), wintypes.HWND(-2)
    SWP_NOMOVE, SWP_NOSIZE = 0x0002, 0x0001

    def raise_window():
        """恢复 + 置顶 + 抢前台。三者缺一不可：置顶决定 Z 序（企业微信那种置顶
        会话窗口会一直压在普通窗口上面），前台只是键盘焦点、**不影响截图**。"""
        user32.ShowWindow(hwnd, SW_RESTORE)
        user32.SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE)
        user32.SetForegroundWindow(hwnd)

    raise_window()
    time.sleep(0.7)
    for _ in range(6):                     # 前台被抢就再抢回来（最多 6 次）
        if user32.GetForegroundWindow() == hwnd:
            break
        user32.SetForegroundWindow(hwnd)
        time.sleep(0.3)

    # ★ 量客户区必须在 SW_RESTORE 之后 —— 最小化状态下 GetClientRect 返回 0x0，
    #   之前按外框量侥幸没事，改成按客户区裁切后就撞上「cannot write empty image」。
    #   客户区才是「CSS 像素 × 缩放」的落点；外框含 DWM 不可见边框
    #   （本机左右各 11px、上下共 56px：外框 1462x980 vs 客户区 1440x924）。
    #   按外框裁切还会把阴影一起拍进来，逐像素看布局时容易误判边缘留白。
    user32.GetClientRect(hwnd, ctypes.byref(cr))
    pt = wintypes.POINT(0, 0)
    user32.ClientToScreen(hwnd, ctypes.byref(pt))
    cw, ch = cr.right, cr.bottom
    if cw <= 0 or ch <= 0:
        print(f"★ 客户区尺寸异常（{cw}x{ch}），放弃截图")
        subprocess.run(["taskkill", "/IM", "rd-toolbox.exe", "/F"], capture_output=True)
        return 1
    try:
        scale = user32.GetDpiForWindow(hwnd) / 96.0
    except Exception:
        scale = 1.5

    print(f"外框物理 {ow} x {oh}（含 DWM 边框）")
    print(f"客户区物理 {cw} x {ch}  →  逻辑 {cw / scale:.0f} x {ch / scale:.0f}"
          f"（缩放 {scale:.2f}x）← CSS px")

    # ★ 遮挡自检（比判像素可靠）：窗口中心与两个角上「最顶层的窗口」必须都是 hwnd。
    #   企业微信一类的置顶会话窗口会盖在上面 —— 一盖住，抓到的就是人家的聊天记录
    #   （真实踩过：前台窗口是我们的、标题也对，但像素全是企微的白底聊天页）。
    probe = [(pt.x + cw // 2, pt.y + ch // 2),
             (pt.x + 30, pt.y + 30),
             (pt.x + cw - 30, pt.y + ch - 30)]
    for attempt in range(4):
        blocked = [q for q in probe if top_window_at(*q) != hwnd]
        if not blocked:
            if attempt:
                print(f"  （抢回前台 {attempt} 次后窗口已完全露出）")
            break
        print(f"  （有 {len(blocked)} 个采样点被别的窗口盖住，抢回前台置顶后重试…）")
        raise_window()
        time.sleep(0.9)
    else:
        print("  ★ 窗口始终被遮挡 —— 这张图不可信，先把置顶的聊天窗口关掉再截！")

    fg_pid = wintypes.DWORD()
    user32.GetWindowThreadProcessId(user32.GetForegroundWindow(), ctypes.byref(fg_pid))
    print(f"本次进程 pid={p.pid} / 前台窗口 pid={fg_pid.value}"
          f"{'（一致 ✔）' if fg_pid.value == p.pid else '（★ 不一致）'}")

    bbox = (pt.x, pt.y, pt.x + cw, pt.y + ch)

    # ★ 回到顶部：成本核算页比一屏长，自检跑完后视图停在中间。
    #   页面真正的滚动容器是 <main>（body 是 height:100% 的 flex 行，不滚动），
    #   所以 Ctrl+Home 没用（那只作用于 documentElement）。改用滚轮：
    #   把光标放到 main **自己的左内边距**上，向上猛滚，wheel 事件由 main 吃掉。
    #   ⚠️ 落点必须从客户区左边往右让出整个侧栏（SIDEBAR_W）：
    #     本版布局是「左侧栏 152px + 右侧工作区」，客户区 x=0 起就是侧栏，
    #     而侧栏的 .nav 自己也能滚 —— 落在侧栏上滚的是导航，main 不会动。
    #     main 的 padding-left 是 12px，落点取 152+4 = 156 那一带最稳。
    #   padding 带没有任何子元素覆盖，任何缩放下都成立。
    MOUSEEVENTF_WHEEL = 0x0800
    WHEEL_X = pt.x + int((SIDEBAR_W + 4) * scale)

    def wheel(ticks):
        """滚轮：正值向上、负值向下。"""
        user32.SetCursorPos(WHEEL_X, pt.y + ch // 2)
        time.sleep(0.3)
        for _ in range(abs(ticks)):
            user32.mouse_event(MOUSEEVENTF_WHEEL, 0, 0,
                               120 if ticks > 0 else -120, 0)
            time.sleep(0.02)
        time.sleep(0.5)

    if top:
        wheel(24)          # 先回顶部（自检跑完后视图停在中间）
    if down:
        wheel(-down)       # 再往下看（长页面的下半部分，如卡 5 运行日志）

    shots = os.path.join(HERE, "shots")
    os.makedirs(shots, exist_ok=True)
    img = ImageGrab.grab(bbox=bbox, all_screens=True)

    # 抓图瞬间再核一次采样点（窗口有时是在置顶之后才被别的置顶窗口压上来的）。
    # 判定用「这个点归哪个窗口」，不用像素颜色 —— 三套主题都是浅色底，企微的
    # 聊天页也是白的，判色根本区分不出来（上一版就是这么把企微聊天当成果交了的）。
    if any(top_window_at(*q) != hwnd for q in probe):
        print("  （抓图瞬间被盖住，抢回前台重抓一次）")
        raise_window()
        time.sleep(1.0)
        img = ImageGrab.grab(bbox=bbox, all_screens=True)
        if any(top_window_at(*q) != hwnd for q in probe):
            print("  ★ 重抓仍被遮挡 —— 这张图别用")

    # 撤掉置顶（别把用户的窗口永远压在别人上面）
    user32.SetWindowPos(hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE)

    path = os.path.join(shots, name)
    img.save(path)
    print(f"截图：{path}  ({img.size[0]} x {img.size[1]})")

    subprocess.run(["taskkill", "/IM", "rd-toolbox.exe", "/F"], capture_output=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
