# -*- coding: utf-8 -*-
"""
v2.9.0 结果弹窗「只弹一个」实拍验证
======================================================================
不替换 messagebox —— 让程序**真的弹窗**，用 Win32 看门狗把窗抓下来、读出正文，再关掉。

关窗方式：**不能只发 WM_CLOSE** —— `MB_YESNO` 类型弹窗右上角「×」是禁用的，
WM_CLOSE 会被直接忽略（实测：发了 76 次都没关掉，最后卡到超时）。
正确做法是枚举子控件、给「否(N)」按钮发 `BM_CLICK`（等价于用户点「否」，
不会真的打开资源管理器）；兜底再发 `WM_COMMAND(IDNO=7)`、`WM_SYSCOMMAND/SC_CLOSE`。

证明三件事：
  1. 一批处理完，屏幕上**只出现一个**结果窗，标题 =「处理成功」
  2. 该窗正文末尾带「是否立即打开结果保存文件夹？」
  3. 关掉后继续盯 3 秒，**不会**再冒出「核算完成 / 是否打开目标文件夹？」

截图同时出「按 DPI 缩放」和「不缩放」两个版本，人眼挑对的那张（脚本也会报尺寸）。
======================================================================
"""
import os
import sys
import ctypes
import time
import threading
import shutil
import importlib.util
from ctypes import wintypes
from PIL import ImageGrab, Image

V_DIR = r"D:\calculator_python\BOM成本核算\v2.9.0"
PROJ = r"D:\calculator_python\pythonProject1"
CONFIG = os.path.join(PROJ, "cleaner_config.json")
SRC = (r"D:\工作\成本核算\NE3S-B-I核算\260904-NE3S-I&NE3S-B"
       r"\NE3S-I V1整机PCBA-BOM\BOM导出-2PCBA01-20267 (4).xlsx")
OUT_DIR = os.path.join(V_DIR, "out_dialog_shot")
SHOT = os.path.join(V_DIR, "ui_v290_3_result_dialog.png")

CANDIDATES = ("处理成功", "核算完成", "处理结果 (存在失败)", "处理失败")
WM_CLOSE, WM_COMMAND, WM_SYSCOMMAND, SC_CLOSE, BM_CLICK = 0x0010, 0x0111, 0x0112, 0xF060, 0x00F5
IDNO = 7

CASES = []
SEEN = []          # [(标题, 截图信息, 正文文本, 关闭方式)]


def check(name, cond, detail=""):
    CASES.append((name, bool(cond), detail))
    print("  %s %s%s" % ("✓" if cond else "✗", name,
                         ("：" + detail) if detail and not cond else ""))


def load_mod(path, name):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    cfg_bak = CONFIG + ".shotbak"
    if os.path.exists(CONFIG):
        shutil.copy2(CONFIG, cfg_bak)

    mod = load_mod(os.path.join(PROJ, "account_v2.9.0.py"), "acc290_shot")

    u = ctypes.windll.user32
    u.FindWindowW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
    u.FindWindowW.restype = wintypes.HWND
    u.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
    u.GetWindowRect.restype = wintypes.BOOL
    u.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    u.IsWindow.argtypes = [wintypes.HWND]
    u.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT,
                               wintypes.WPARAM, wintypes.LPARAM]
    ENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    def child_texts(parent):
        """枚举弹窗里所有子控件的文字（正文、按钮文案都在这里）"""
        out = []

        def cb(hwnd, _):
            buf = ctypes.create_unicode_buffer(512)
            u.GetWindowTextW(hwnd, buf, 512)
            if buf.value.strip():
                out.append((hwnd, buf.value))
            return True

        u.EnumChildWindows(parent, ENUMPROC(cb), 0)
        return out

    def close_dialog(hwnd):
        """关窗：先点「否(N)」按钮 → 再 WM_COMMAND(IDNO) → 最后 SC_CLOSE"""
        kids = child_texts(hwnd)
        btn = None
        for h, txt in kids:
            if "否" in txt:                     # 「否(N)」
                btn = h
                break
        attempts = []
        if btn:
            u.PostMessageW(btn, BM_CLICK, 0, 0)
            attempts.append("BM_CLICK(否)")
            time.sleep(0.5)
            if not u.IsWindow(hwnd):
                return " / ".join(attempts)
        u.PostMessageW(hwnd, WM_COMMAND, IDNO, 0)
        attempts.append("WM_COMMAND(IDNO)")
        time.sleep(0.4)
        if not u.IsWindow(hwnd):
            return " / ".join(attempts)
        u.PostMessageW(hwnd, WM_SYSCOMMAND, SC_CLOSE, 0)
        attempts.append("SC_CLOSE")
        time.sleep(0.4)
        return " / ".join(attempts) if not u.IsWindow(hwnd) else "失败：仍未关闭"

    root = mod.TkinterDnD.Tk() if mod.HAS_TKDND else mod.tk.Tk()
    app = mod.ModernCostCleanerApp(root)
    st = {"phase": "load", "t_first": None, "deadline": time.time() + 70}

    screen = ImageGrab.grab(all_screens=True)
    K = screen.width / float(root.winfo_screenwidth())
    print("DPI 比例 K = %.4f  (物理宽 %d / 逻辑宽 %d)" %
          (K, screen.width, root.winfo_screenwidth()))

    shot_once = {"done": set()}
    # 无 DPI 缩放时（K==1）两个版本完全一样，只出一张
    variants = (("", K),) if abs(K - 1.0) < 1e-6 else (("", K), ("_raw", 1.0))

    def snap_dialog(hwnd):
        r = wintypes.RECT()
        u.GetWindowRect(hwnd, ctypes.byref(r))
        img = ImageGrab.grab(all_screens=True)
        outs = []
        for suffix, s in variants:
            box = (max(0, int(r.left * s) - 12), max(0, int(r.top * s) - 12),
                   int(r.right * s) + 12, int(r.bottom * s) + 12)
            p = SHOT if suffix == "" else SHOT.replace(".png", "_raw.png")
            crop = img.crop(box)
            crop.save(p)
            outs.append("%s %s" % (os.path.basename(p), crop.size))
        return " | ".join(outs)

    def watchdog(seconds=65):
        t0 = time.time()
        while time.time() - t0 < seconds:
            for title in CANDIDATES:
                hwnd = u.FindWindowW(None, title)
                if not hwnd:
                    continue
                if title in shot_once["done"]:
                    # 已经截过还活着 → 再试一次关窗，别再重复截图
                    close_dialog(hwnd)
                    time.sleep(0.2)
                    continue
                shot_once["done"].add(title)
                time.sleep(0.7)                        # 等它画完
                try:
                    info = snap_dialog(hwnd)
                except Exception as e:
                    info = "截图失败: %s" % e
                body = " ⏎ ".join(t for _, t in child_texts(hwnd))
                how = close_dialog(hwnd)
                SEEN.append((title, info, body, how))
                print("  · 抓到弹窗「%s」→ %s  [关闭: %s]" % (title, info, how))
                print("      正文: %s" % body[:200])
            time.sleep(0.12)

    def begin_process():
        for sh, v in app.sheet_checkbox_vars.get(SRC, {}).items():
            v.set(sh == "物料清单")
        app.var_output_dir.set(OUT_DIR)
        print("  开始核算（真实弹窗）…")
        app.run_process()

    def start():
        app.selected_files = [SRC]
        app.var_input_text.set("已选中 1 个文件")
        app.price_db_list = []
        app.var_keep_all_prices.set(False)
        app.var_keep_lowest.set(False)
        app._load_bom_files_async([SRC])

    def poll():
        if time.time() > st["deadline"]:
            print("  ! 超时退出")
            st["phase"] = "timeout"
            root.quit()
            return
        if st["phase"] == "load":
            if SRC in app.bom_file_infos:
                st["phase"] = "ready"
                root.after(600, begin_process)
        elif st["phase"] == "ready":
            if SEEN and app.label_status.cget("text") == "处理完成！":
                if st["t_first"] is None:
                    st["t_first"] = time.time()
                    print("  首个弹窗已关闭，继续盯 3 秒确认没有第二个…")
                elif time.time() - st["t_first"] > 3.0:
                    st["phase"] = "done"
                    root.quit()
                    return
        root.after(150, poll)

    root.after(0, start)
    root.after(150, poll)
    root.after(75000, root.quit)
    root.update_idletasks()
    root.attributes("-topmost", True)
    root.lift()
    root.focus_force()
    threading.Thread(target=watchdog, daemon=True).start()
    root.mainloop()
    try:
        root.destroy()
    except mod.tk.TclError:
        pass

    # ---------------- 断言 ----------------
    titles = [t for t, _, _, _ in SEEN]
    bodies = " ".join(b for _, _, b, _ in SEEN)
    print("\n--- 弹窗实拍结论 ---")
    print("     观测到的弹窗序列 =", titles)
    check("未超时", st["phase"] != "timeout")
    check("全程只观测到 1 个结果窗", len(SEEN) == 1, str(titles))
    check("该窗标题 = 处理成功", titles[:1] == ["处理成功"], str(titles))
    check("该窗正文含「是否立即打开结果保存文件夹？」",
          "是否立即打开结果保存文件夹？" in bodies, bodies[:200])
    check("该窗正文含成功摘要", "全部处理完成" in bodies, bodies[:200])
    check("没有出现「核算完成 / 是否打开目标文件夹？」",
          "核算完成" not in titles and "是否打开目标文件夹" not in bodies, str(titles))
    check("弹窗截图已保存", os.path.isfile(SHOT), SHOT)
    if os.path.isfile(SHOT):
        print("     %s 尺寸 %s" % (os.path.basename(SHOT), Image.open(SHOT).size))
        alt = SHOT.replace(".png", "_raw.png")
        if os.path.isfile(alt):
            print("     %s 尺寸 %s" % (os.path.basename(alt), Image.open(alt).size))
    check("看门狗成功关掉了弹窗（未卡住）",
          bool(SEEN) and "失败" not in SEEN[0][3], SEEN[0][3] if SEEN else "无")
    check("结果文件已生成",
          os.path.isfile(os.path.join(OUT_DIR, os.path.basename(SRC))))

    if os.path.exists(cfg_bak):
        shutil.copy2(cfg_bak, CONFIG)
        os.remove(cfg_bak)
        print("\n（cleaner_config.json 已还原）")

    n_ok = sum(1 for _, ok, _ in CASES if ok)
    print("\n" + "=" * 66)
    print("弹窗实拍：通过 %d / %d" % (n_ok, len(CASES)))
    for name, ok, detail in CASES:
        if not ok:
            print("  ✗ %s  %s" % (name, detail))
    print("=" * 66)
    return 0 if n_ok == len(CASES) else 1


if __name__ == "__main__":
    sys.exit(main())
