# -*- coding: utf-8 -*-
"""
v1.1.6 界面冒烟测试（过程文件）

验证两件事：
  1. 勾选 / 不勾选任何组合，窗口高度都不变，且按钮下方不留空白
     （原因：原来那段会随勾选变高矮的说明文字，现在改成「?」悬浮气泡）
  2. 三个「?」徽标都能弹出说明气泡，文案齐全、不越出屏幕
另测：窗口尺寸按内容自适应、复选框仍是两个独立控件、配置能正常落盘。

运行：D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe test_ui_v1.1.6.py
     加 UI_SHOT=1 顺便截图（勾选+气泡 / 不勾选 两张）到本目录。
"""
import os
import sys
import time
import ctypes
import importlib.util
import tkinter as tk

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = r"D:\calculator_python\pythonProject1\account_v1.1.6.py"

spec = importlib.util.spec_from_file_location("account_v116_ui", SRC)
mod = importlib.util.module_from_spec(spec)
sys.modules["account_v116_ui"] = mod
spec.loader.exec_module(mod)

fail = []
orig_cfg = mod.load_config()                     # 跑测试前后把用户配置原样放回去

root = tk.Tk()
app = mod.ModernCostCleanerApp(root)
root.attributes("-topmost", True)
root.lift()
root.update_idletasks()
root.update()
for _ in range(25):
    root.update()
    time.sleep(0.02)

fw, fh = root.winfo_width(), root.winfo_height()
print(f"窗口尺寸: {fw} x {fh} (自适应内容)   是否可缩放: {root.resizable()}")
print("初始值: 保留所有含税单价 =", app.var_keep_all_prices.get(),
      "| 按最低价核算 =", app.var_keep_lowest.get())


def bottom_gap():
    """主按钮下沿到窗口底边之间的距离（= 设计留的 15px 下边距才算正常）。"""
    b = app.btn_run.winfo_y() + app.btn_run.winfo_height()
    return root.winfo_height() - b, b


# ---------- 1. 四种勾选组合：窗口尺寸恒定、按钮下方不留空白 ----------
print("\n[1] 勾选组合对窗口尺寸的影响")
heights, gaps = [], []
for keep_prices, keep_lowest in ((False, False), (True, False), (False, True), (True, True)):
    app.var_keep_all_prices.set(keep_prices)
    app.var_keep_lowest.set(keep_lowest)
    app.on_toggle_options()
    root.update_idletasks()
    root.update()
    for _ in range(6):
        root.update()
        time.sleep(0.01)
    h2 = root.winfo_height()
    gap, b2 = bottom_gap()
    heights.append(h2)
    gaps.append(gap)
    print(f"  保留单价={str(keep_prices):<5} 最低价={str(keep_lowest):<5} | 窗口高 {h2} "
          f"| 按钮下沿 {b2} | 下方空白 {gap}px")

if len(set(heights)) != 1:
    fail.append(f"窗口高度随勾选变化: {sorted(set(heights))}")
else:
    print(f"  -> 四种组合窗口高度完全一致 = {heights[0]} ✅")
if max(gaps) > 20:
    fail.append(f"按钮下方仍有空白 {max(gaps)}px（预期就是 15px 的设计下边距）")
else:
    print(f"  -> 按钮下方只有设计留白 {max(gaps)}px（无多余空白）✅")

# ---------- 2. 「?」徽标与悬浮气泡 ----------
print("\n[2] 「?」徽标的悬浮说明")


def tip_texts(badge):
    """把气泡窗口里的文字全部读出来。"""
    t = getattr(badge.tip, "_tip", None)
    if t is None:
        return None, None
    out = []
    stack = list(t.winfo_children())
    while stack:
        node = stack.pop()
        stack.extend(node.winfo_children() or [])
        if node.winfo_class() in ("Label", "TLabel"):
            out.append(str(node.cget("text")))
    t.update_idletasks()
    return out, (t.winfo_rootx(), t.winfo_rooty(), t.winfo_reqwidth(), t.winfo_reqheight())


badges = [("3. 处理选项（通用说明）", getattr(app, "badge_common", None), "价税合计 = 含税单价 × 数量", "PCBA"),
          ("保留所有含税单价", getattr(app, "badge_keep_prices", None), "含税单价列不做删减", "该组含税单价同样不保留"),
          ("按最低价核算", getattr(app, "badge_keep_lowest", None), "取含税单价最低的一行", "数量会自动对齐同组标准料"),
          ("不存在的徽标", None, "x", "y")]
badges = [b for b in badges if b[1] is not None]
if len(badges) != 3:
    fail.append(f"应有 3 个「?」徽标，实际 {len(badges)} 个")

sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
for name, badge, kw1, kw2 in badges:
    badge.tip.hide()
    badge.tip.show()                        # 直接弹（等价于悬停延迟后弹出）
    root.update()
    texts, geo = tip_texts(badge)
    if not texts:
        fail.append(f"{name} 的气泡没弹出来")
        print(f"  {name}: 气泡未弹出 ❌")
        continue
    joined = "\n".join(texts)
    ok_kw = (kw1 in joined) and (kw2 in joined)
    x, y, tw, th = geo
    on_screen = x >= 0 and y >= 0 and x + tw <= sw and y + th <= sh
    print(f"  {name}: 气泡 {tw}x{th} @ ({x},{y}) 文案{'齐全' if ok_kw else '缺内容 ❌'} "
          f"{'在屏幕内' if on_screen else '越界 ❌'}")
    if not ok_kw:
        fail.append(f"{name} 气泡文案不完整")
    if not on_screen:
        fail.append(f"{name} 气泡越出屏幕")
    badge.tip.hide()
    root.update()
    if badge.tip._tip is not None:
        fail.append(f"{name} 气泡无法关闭")

print("  气泡可正常弹出 / 关闭:", "OK ✅" if not [f for f in fail if "气泡" in f] else "异常 ❌")

# 真正模拟「鼠标移上去」：Enter → 延时 → 气泡出现；移开 → 消失
app.badge_keep_prices.tip.hide()
root.update()
app.badge_keep_prices.event_generate("<Enter>")
t0 = time.time()
appeared = False
while time.time() - t0 < 1.5:
    root.update()
    time.sleep(0.02)
    if app.badge_keep_prices.tip._tip is not None:
        appeared = True
        break
app.badge_keep_prices.event_generate("<Leave>")
root.update()
gone = app.badge_keep_prices.tip._tip is None
print(f"  模拟鼠标悬停弹出（{round((time.time() - t0) * 1000)}ms 内）/ 移开消失:",
      "OK ✅" if (appeared and gone) else "异常 ❌")
if not (appeared and gone):
    fail.append("悬停弹出/移开消失异常")

# 点一下也能固定住说明
app.badge_keep_prices.tip.toggle()
root.update()
fixed = app.badge_keep_prices.tip._tip is not None
app.badge_keep_prices.tip.toggle()
root.update()
resumed = app.badge_keep_prices.tip._tip is None
print("  点击可固定 / 再点收起:", "OK ✅" if (fixed and resumed) else "异常 ❌")
if not (fixed and resumed):
    fail.append("点击固定/收起异常")

# 失焦 / Esc 时气泡要自动收起（否则会滞留在别的程序窗口上面）
app.badge_common.tip.show()
root.update()
app.badge_keep_lowest.tip.show()          # 同时只留一个气泡：后者弹、前者自动收
root.update()
only_one = (app.badge_keep_lowest.tip._tip is not None) and (app.badge_common.tip._tip is None)
root.event_generate("<Escape>")
root.update()
esc_ok = all(b.tip._tip is None for b in app.help_badges)

print("  同时只保留一个气泡:", "OK ✅" if only_one else "异常 ❌")
print("  Esc 收起气泡:", "OK ✅" if esc_ok else "异常 ❌")
# 主窗仍是活动窗口时（== 气泡自己抢了一下焦点）不该收气泡；
# 切到别的程序时要收起。这里 stub 掉「是不是活动窗口」的判定，避免受运行环境（终端当前在最前）影响。
app.badge_common.tip.show()
root.update()
saved = app._is_foreground
app._is_foreground = lambda: True
app._on_root_focus_out()
root.update()
keep_ok = app.badge_common.tip._tip is not None
app._is_foreground = lambda: False
app._on_root_focus_out()
root.update()
gone_ok = all(b.tip._tip is None for b in app.help_badges)
app._is_foreground = saved
print("  自己抢焦点时不误收气泡:", "OK ✅" if keep_ok else "异常 ❌")
print("  切到别的程序时自动收起:", "OK ✅" if gone_ok else "异常 ❌",
      f"（当前实测活动窗口判定 = {saved()}）")
if not (only_one and esc_ok and keep_ok and gone_ok):
    fail.append("气泡的收起逻辑异常")

# ---------- 3. 两个复选框仍是独立控件 ----------
chk_ok = (app.chk_keep_prices is not app.chk_keep_lowest
          and app.chk_keep_prices.cget("text") == "保留所有含税单价"
          and app.chk_keep_lowest.cget("text") == "按最低价核算")
print("\n[3] 两个选项的复选框:", "正常 ✅" if chk_ok else "异常 ❌")
if not chk_ok:
    fail.append("两个复选框控件异常")

# 旧的那段常驻提示文字应当已经取消
if hasattr(app, "label_option_hint"):
    fail.append("旧的常驻提示 label 仍然存在")
print("  旧的常驻提示文字已移除:", "OK ✅" if not hasattr(app, "label_option_hint") else "仍存在 ❌")

# ---------- 4. 配置落盘 ----------
cfg = mod.load_config()
print("\n[4] 配置落盘: keep_all_prices =", cfg.get("keep_all_prices"),
      "| keep_lowest_price =", cfg.get("keep_lowest_price"))
if "keep_lowest_price" not in cfg:
    fail.append("keep_lowest_price 未写入配置")


# ---------- 5. 截图（只抓自己的窗口，不碰桌面） ----------
def _capture_window(hwnd, path):
    from ctypes import wintypes
    from PIL import Image
    u, g = ctypes.windll.user32, ctypes.windll.gdi32
    hwnd = wintypes.HWND(hwnd)
    rect = wintypes.RECT()
    u.GetWindowRect(hwnd, ctypes.byref(rect))
    w, h = rect.right - rect.left, rect.bottom - rect.top
    hdc = u.GetWindowDC(hwnd)
    mem = g.CreateCompatibleDC(hdc)
    bmp = g.CreateCompatibleBitmap(hdc, w, h)
    old = g.SelectObject(mem, bmp)
    try:
        if not u.PrintWindow(hwnd, mem, 2):
            g.BitBlt(mem, 0, 0, w, h, hdc, 0, 0, 0x00CC0020)

        class BMIH(ctypes.Structure):
            _fields_ = [('biSize', wintypes.DWORD), ('biWidth', wintypes.LONG),
                        ('biHeight', wintypes.LONG), ('biPlanes', wintypes.WORD),
                        ('biBitCount', wintypes.WORD), ('biCompression', wintypes.DWORD),
                        ('biSizeImage', wintypes.DWORD), ('biXPelsPerMeter', wintypes.LONG),
                        ('biYPelsPerMeter', wintypes.LONG), ('biClrUsed', wintypes.DWORD),
                        ('biClrImportant', wintypes.DWORD)]
        bi = BMIH()
        bi.biSize = ctypes.sizeof(BMIH)
        bi.biWidth, bi.biHeight = w, -h
        bi.biPlanes, bi.biBitCount = 1, 32
        buf = ctypes.create_string_buffer(w * h * 4)
        g.GetDIBits(mem, bmp, 0, h, buf, ctypes.byref(bi), 0)
        img = Image.frombuffer('RGB', (w, h), buf, 'raw', 'BGRX', 0, 1)
        img.save(path)
        return img
    finally:
        g.SelectObject(mem, old)
        g.DeleteObject(bmp)
        g.DeleteDC(mem)
        u.ReleaseDC(hwnd, hdc)


if os.environ.get("UI_SHOT") == "1":
    try:
        from ctypes import wintypes

        def _win_rect(h):
            r = wintypes.RECT()
            ctypes.windll.user32.GetWindowRect(wintypes.HWND(h), ctypes.byref(r))
            return r.left, r.top, r.right - r.left, r.bottom - r.top

        hwnd = ctypes.windll.user32.GetParent(ctypes.c_void_p(root.winfo_id())) or root.winfo_id()

        # 图一：两个选项都勾上 + 悬停气泡（气泡单独抓一次，再按屏幕坐标贴到主窗图上）
        app.var_keep_all_prices.set(True)
        app.var_keep_lowest.set(True)
        app.on_toggle_options()
        root.update_idletasks()
        root.update()
        time.sleep(0.4)
        root.update()
        main_img = _capture_window(hwnd, os.path.join(HERE, "v1.1.6_界面预览_勾选.png"))
        mx, my, mw, mh = _win_rect(hwnd)

        compositions = []
        for tag, badge in (("保留所有含税单价", app.badge_keep_prices),
                           ("按最低价核算", app.badge_keep_lowest),
                           ("处理选项通用说明", app.badge_common)):
            badge.tip.show()
            root.update()
            time.sleep(0.3)
            root.update()
            tip_hwnd = badge.tip._tip.winfo_id()
            tmp = os.path.join(HERE, "_tmp_tip.png")
            tip_img = _capture_window(tip_hwnd, tmp)
            tx, ty, tw, th = _win_rect(tip_hwnd)
            k = main_img.width / float(max(mw, 1))
            comp = main_img.copy()
            comp.paste(tip_img, (int((tx - mx) * k), int((ty - my) * k)))
            out = os.path.join(HERE, f"v1.1.6_界面预览_气泡_{tag}.png")
            comp.save(out)
            compositions.append(out)
            badge.tip.hide()
            root.update()
            try:
                os.remove(tmp)
            except Exception:
                pass
        print("\n截图:", "、".join(os.path.basename(p) for p in compositions))

        # 图二：两个选项都不勾（原来会空一大块的场景）
        app.var_keep_all_prices.set(False)
        app.var_keep_lowest.set(False)
        app.on_toggle_options()
        root.update_idletasks()
        root.update()
        time.sleep(0.4)
        root.update()
        _capture_window(hwnd, os.path.join(HERE, "v1.1.6_界面预览_不勾选.png"))
        print("截图: v1.1.6_界面预览_不勾选.png", f"{mw}x{mh}")
    except Exception as e:
        print("截图失败:", e)

# 用户的配置原样放回
try:
    mod.save_config(orig_cfg.get("last_input_dir", ""), orig_cfg.get("last_output_dir", ""),
                    orig_cfg.get("keep_all_prices", False), orig_cfg.get("keep_lowest_price", False))
    print("\n已把配置恢复为跑测试前的值: keep_all_prices =", orig_cfg.get("keep_all_prices"),
          "| keep_lowest_price =", orig_cfg.get("keep_lowest_price"))
except Exception as e:
    print("\n配置恢复失败:", e)

root.destroy()
print()
print("界面冒烟测试:", "完成 ✅" if not fail else f"存在问题 ❌ {fail}")
sys.exit(0 if not fail else 1)
