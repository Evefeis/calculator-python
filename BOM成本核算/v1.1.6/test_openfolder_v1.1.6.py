# -*- coding: utf-8 -*-
"""
v1.1.6 补充验证脚本（过程文件）
验证【核算完成后弹出「是否打开目标文件夹」】这一新增功能：

  第 1 部分  逻辑单测：ask_open_output_folder 选「是」-> 打开文件夹；选「否」-> 不打开
  第 2 部分  端到端：真实跑一遍 run_process 流程，核对弹窗顺序
              （结果提示 -> 是否打开目标文件夹 -> 打开资源管理器）以及结果文件确实生成
  第 3 部分  截图：UI_SHOT=1 时用真实弹窗截一张图，存 v1.1.6_打开文件夹弹窗.png

运行：D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe test_openfolder_v1.1.6.py
     加环境变量 UI_SHOT=1 才执行第 3 部分（需要真实弹窗，会短暂弹出窗口）。
"""
import os
import sys
import time
import shutil
import ctypes
import threading
import importlib.util

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = r"D:\calculator_python\pythonProject1\account_v1.1.6.py"
TEST_INPUT = os.path.join(HERE, "v1.1.6_测试原始数据.xlsx")
OUT_DIR = os.path.join(HERE, "output_打开文件夹验证")

# 动态加载带点号的模块
spec = importlib.util.spec_from_file_location("account_v116", SRC)
mod = importlib.util.module_from_spec(spec)
sys.modules["account_v116"] = mod
spec.loader.exec_module(mod)

import tkinter as tk  # noqa: E402  (在模块加载后导入，避免被 DPI 调用影响)

fails = []


def check(name, ok, extra=""):
    print(f"  [{'OK ' if ok else 'FAIL'}] {name}" + (f"  {extra}" if extra else ""))
    if not ok:
        fails.append(name)
    return ok


# =====================================================================
# 第 1 部分：逻辑单测（干跑 ask_open_output_folder）
# =====================================================================
print("=== 第 1 部分：弹窗逻辑单测 ===")

root = tk.Tk()
root.withdraw()          # 不显示主窗口，但保留 Tk 环境供 messagebox 使用
app = mod.ModernCostCleanerApp(root)

calls = {"ask": [], "startfile": [], "warn": []}

orig_ask = mod.messagebox.askyesno
orig_warn = mod.messagebox.showwarning
orig_startfile = getattr(os, "startfile", None)


def fake_askyesno(title, message, **kw):
    calls["ask"].append((title, message))
    return fake_askyesno.reply


def fake_startfile(path):
    calls["startfile"].append(path)


def fake_showwarning(title, message, **kw):
    calls["warn"].append((title, message))


fake_askyesno.reply = True
mod.messagebox.askyesno = fake_askyesno
mod.messagebox.showwarning = fake_showwarning
os.startfile = fake_startfile

target = os.path.abspath(HERE)

# 1.1 选「是」
calls["ask"].clear(); calls["startfile"].clear()
fake_askyesno.reply = True
mod.ask_open_output_folder(target)
check("选「是」时弹窗内容带目标路径",
      len(calls["ask"]) == 1 and target in calls["ask"][0][1],
      f"弹窗标题={calls['ask'][0][0]!r}")
check("选「是」时调用系统打开文件夹", calls["startfile"] == [target],
      f"startfile 收到 {[os.path.basename(p) for p in calls['startfile']]}")

# 1.2 选「否」
calls["ask"].clear(); calls["startfile"].clear()
fake_askyesno.reply = False
mod.ask_open_output_folder(target)
check("选「否」时不打开文件夹", not calls["startfile"])

# 1.3 文件夹不存在（比如被手动删掉）时给出提示而不是崩掉
calls["ask"].clear(); calls["startfile"].clear(); calls["warn"].clear()
fake_askyesno.reply = True
mod.ask_open_output_folder(os.path.join(HERE, "不存在的目录_xyz"))
check("目标文件夹不存在时只弹提示、不抛异常", len(calls["warn"]) == 1 and not calls["startfile"])

mod.messagebox.askyesno = orig_ask
mod.messagebox.showwarning = orig_warn
if orig_startfile is not None:
    os.startfile = orig_startfile
else:
    del os.startfile


# =====================================================================
# 第 2 部分：端到端（真实跑一遍完整流程）
# =====================================================================
print()
print("=== 第 2 部分：端到端流程（真实核算 + 弹窗顺序）===")

if os.path.exists(OUT_DIR):
    shutil.rmtree(OUT_DIR, ignore_errors=True)
os.makedirs(OUT_DIR, exist_ok=True)

events = []

orig_info = mod.messagebox.showinfo
orig_error = mod.messagebox.showerror

mod.messagebox.showinfo = lambda t, m, **kw: events.append(("info", t))
mod.messagebox.showerror = lambda t, m, **kw: events.append(("error", t))
mod.messagebox.showwarning = lambda t, m, **kw: events.append(("warn", t))


def e2e_askyesno(title, message, **kw):
    events.append(("ask", title, message))
    return False          # 测试里选「否」，避免真的弹资源管理器


mod.messagebox.askyesno = e2e_askyesno

app2 = mod.ModernCostCleanerApp(root)
app2.selected_files = [TEST_INPUT]
app2.var_output_dir.set(OUT_DIR)
app2.var_keep_all_prices.set(True)

finished = {"v": False}
orig_on_finish = app2._on_finish


def wrapped_on_finish(*a, **kw):
    orig_on_finish(*a, **kw)
    finished["v"] = True


app2._on_finish = wrapped_on_finish

print(f"  输入: {os.path.basename(TEST_INPUT)} (keep_all_prices=True)")
print(f"  输出: {OUT_DIR}")

# 必须真正跑 mainloop：_worker_process 是子线程，它调用 root.after 时
# 主线程必须已在 Tcl 事件循环里，否则会抛 "main thread is not in main loop"
def poll():
    if finished["v"]:
        root.quit()
    else:
        root.after(100, poll)


t0 = time.time()
root.after(0, app2.run_process)
root.after(100, poll)
root.after(60000, root.quit)      # 兜底超时
root.mainloop()
elapsed = time.time() - t0

check("流程在 60 秒内结束", finished["v"], f"耗时 {elapsed:.2f}s")

out_file = os.path.join(OUT_DIR, os.path.basename(TEST_INPUT))
check("结果文件已生成", os.path.exists(out_file))

kinds = [e[0] for e in events]
check("先出结果提示、再出「是否打开目标文件夹」",
      kinds == ["info", "ask"], f"弹窗序列={kinds}")

if len(events) >= 2 and events[1][0] == "ask":
    check("弹窗里显示的是真实输出目录",
          events[1][2].strip().endswith("output_打开文件夹验证"),
          repr(events[1][2].replace("\n", " | ")))

check("状态栏文案为「处理完成！」", app2.label_status.cget("text") == "处理完成！")
check("按钮已恢复可点击", str(app2.btn_run.cget("state")) == "normal" and app2.btn_run.cget("text") == "开始")

root.destroy()


# =====================================================================
# 第 3 部分：真实弹窗截图（可选）
# =====================================================================
if os.environ.get("UI_SHOT") == "1":
    print()
    print("=== 第 3 部分：真实弹窗截图 ===")

    # 还原真实弹窗，否则第 2 部分的替身会拦掉所有对话框
    mod.messagebox.showinfo = orig_info
    mod.messagebox.showerror = orig_error
    mod.messagebox.showwarning = orig_warn
    mod.messagebox.askyesno = orig_ask

    from ctypes import wintypes

    user32 = ctypes.windll.user32
    user32.FindWindowW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
    user32.FindWindowW.restype = wintypes.HWND
    user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
    user32.GetWindowRect.restype = wintypes.BOOL
    user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]

    WM_CLOSE = 0x0010
    SHOT = os.path.join(HERE, "v1.1.6_打开文件夹弹窗.png")

    state = {"shot": False}

    def watchdog(seconds=60):
        """看门狗：轮询捕获弹窗 -> 给「核算完成」弹窗截图 -> 关闭（WM_CLOSE 等同选「否」）。"""
        t0 = time.time()
        while time.time() - t0 < seconds:
            for title in ("处理成功", "核算完成", "处理结果 (存在失败)"):
                hwnd = user32.FindWindowW(None, title)
                if not hwnd:
                    continue
                time.sleep(0.4)
                if title == "核算完成" and not state["shot"]:
                    try:
                        from PIL import ImageGrab
                        r = wintypes.RECT()
                        user32.GetWindowRect(hwnd, ctypes.byref(r))
                        img = ImageGrab.grab(
                            (r.left - 10, r.top - 34, r.right + 10, r.bottom + 10), all_screens=True)
                        img.save(SHOT)
                        state["shot"] = True
                        print(f"  弹窗截图: {SHOT}  尺寸 {img.size}")
                    except Exception as e:
                        print(f"  截图失败: {e}")
                user32.PostMessageW(hwnd, WM_CLOSE, 0, 0)
            time.sleep(0.15)

    root3 = tk.Tk()
    app3 = mod.ModernCostCleanerApp(root3)
    app3.selected_files = [TEST_INPUT]
    app3.var_output_dir.set(OUT_DIR)

    # 主窗口置顶后再触发，避免截图被其他窗口遮挡
    root3.update_idletasks()
    root3.attributes("-topmost", True)
    root3.update()

    threading.Thread(target=watchdog, daemon=True).start()

    def poll3():
        if state["shot"]:
            root3.after(800, root3.quit)   # 留点时间给看门狗关掉弹窗
        else:
            root3.after(100, poll3)

    root3.after(0, app3.run_process)
    root3.after(100, poll3)
    root3.after(60000, root3.quit)         # 兜底超时，防止卡死
    root3.mainloop()
    try:
        root3.destroy()
    except tk.TclError:
        pass
    check("真实弹窗截图已保存", os.path.exists(SHOT), SHOT)


print()
print("=== 结果:", "全部通过 ✅" if not fails else f"存在不符 ❌ {fails}", "===")
sys.exit(0 if not fails else 1)
