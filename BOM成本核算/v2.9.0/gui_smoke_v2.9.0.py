# -*- coding: utf-8 -*-
"""
v2.9.0 GUI 冒烟测试
======================================================================
真跑 mainloop（不能用 root.update() 轮询 —— run_process 是子线程，
进度靠 root.after 回主线程，手动泵事件会抛 main thread is not in main loop）。

流程：装入缩进式手工 BOM → 勾选 Sheet → 设输出目录 → 点「开始成本核算」
     → 等 _on_finish → 断言结果 + 弹窗序列 + 控件无裁切 + 截图

为可重复，测试里显式清空价格参考库并关掉两个处理选项（价格逻辑由等价性验证覆盖）。
所有界面测量都在 mainloop 里完成 —— 窗口销毁后再调 winfo_* 会抛 TclError。
======================================================================
"""
import os
import sys
import time
import shutil
import importlib.util
from PIL import ImageGrab
from openpyxl import load_workbook

V_DIR = r"D:\calculator_python\BOM成本核算\v2.9.0"
PROJ = r"D:\calculator_python\pythonProject1"
CONFIG = os.path.join(PROJ, "cleaner_config.json")
SRC = (r"D:\工作\成本核算\NE3S-B-I核算\260904-NE3S-I&NE3S-B"
       r"\NE3S-I V1整机PCBA-BOM\BOM导出-2PCBA01-20267 (4).xlsx")
OUT_DIR = os.path.join(V_DIR, "out_gui_smoke")

CASES = []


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


def grab(win, png):
    """DPI 感知截图：winfo_* 是逻辑像素，ImageGrab 是物理像素，要按比例换算"""
    img = ImageGrab.grab(all_screens=True)
    k = img.width / win.winfo_screenwidth()
    box = (int((win.winfo_rootx() - 8) * k), int((win.winfo_rooty() - 40) * k),
           int((win.winfo_rootx() + win.winfo_width() + 8) * k),
           int((win.winfo_rooty() + win.winfo_height() + 8) * k))
    img.crop(box).save(png)
    return png


def main():
    # 只建目录、不清空：结果文件名固定（源 BOM 原名），覆盖即可 —— 不删除文件，
    # 避免误触环境的批量删除保护。
    os.makedirs(OUT_DIR, exist_ok=True)
    # 界面会 persist_settings() 写 cleaner_config.json，跑完还原
    cfg_bak = CONFIG + ".smokebak"
    if os.path.exists(CONFIG):
        shutil.copy2(CONFIG, cfg_bak)

    mod = load_mod(os.path.join(PROJ, "account_v2.9.0.py"), "acc290_gui")

    events = []
    orig_info, orig_ask, orig_warn = (mod.messagebox.showinfo, mod.messagebox.askyesno,
                                      mod.messagebox.showwarning)
    mod.messagebox.showinfo = lambda t, m, **kw: events.append(("info", t))
    mod.messagebox.showwarning = lambda t, m, **kw: events.append(("warn", t))
    mod.messagebox.askyesno = lambda t, m, **kw: (events.append(("ask", t)), False)[1]

    root = mod.TkinterDnD.Tk() if mod.HAS_TKDND else mod.tk.Tk()
    app = mod.ModernCostCleanerApp(root)
    st = {"phase": "load", "deadline": time.time() + 150}

    def snap(label):
        """在窗口活着的时候把要断言的都量下来。

        注意：主内容区在可滚动 Canvas(main_canvas) 里，卡片本来就可能落到窗口可视区
        之下（靠滚动查看）—— 这不算裁切。真正的「裁切」是控件越出**滚动内容区**
        (scrollregion) 或越出窗口右边界。所以量的是「相对内容区顶部」的纵向位置。
        """
        cv = app.main_canvas
        sr = str(cv.cget("scrollregion")).split()
        sr_bottom = float(sr[3]) if len(sr) == 4 else -1
        cv_x, cv_y = cv.winfo_rootx(), cv.winfo_rooty()
        st[label] = dict(
            win=(int(root.winfo_width()), int(root.winfo_height()),
                 int(root.winfo_rootx()), int(root.winfo_rooty())),
            canvas=(int(cv.winfo_width()), int(cv.winfo_height()),
                    int(cv_x), int(cv_y)),
            scrollregion=str(cv.cget("scrollregion")),
            sr_bottom=sr_bottom,
            frame_h=int(app.main_frame.winfo_height()),
            clip={},
            log=app.log_text.get("1.0", "end"),
            out_dir_text=app.var_output_dir.get(),
            status=app.label_status.cget("text"),
            btn_text=app.btn_run.cget("text"),
            btn_state=str(app.btn_run["state"]),
            progress=(app.progress["value"], app.progress["maximum"]),
        )
        for name, w in [("开始按钮", app.btn_run), ("状态栏", app.label_status),
                        ("进度条", app.progress), ("卡片1", app.card_bom),
                        ("卡片3 价格库", app.card_db), ("日志区", app.log_text)]:
            st[label]["clip"][name] = dict(
                mapped=bool(w.winfo_ismapped()),
                # 相对滚动内容区顶部（未滚动时 canvas 视口顶端 == 内容顶部）
                cy0=int(w.winfo_rooty() - cv_y),
                cy1=int(w.winfo_rooty() - cv_y) + int(w.winfo_height()),
                cx1=int(w.winfo_rootx() - cv_x) + int(w.winfo_width()),
            )

    def start():
        app.selected_files = [SRC]
        app.var_input_text.set("已选中 1 个文件")
        app.price_db_list = []              # 确定性：不挂任何价格参考库
        app.var_keep_all_prices.set(False)
        app.var_keep_lowest.set(False)
        app.log("[冒烟] 装入缩进式手工 BOM")
        app._load_bom_files_async([SRC])

    def begin_process():
        for sh, v in app.sheet_checkbox_vars.get(SRC, {}).items():
            v.set(sh == "物料清单")
        app.var_output_dir.set(OUT_DIR)
        st["sheets"] = list(app.sheet_checkbox_vars.get(SRC, {}).keys())
        snap("ready")
        grab(root, os.path.join(V_DIR, "ui_v290_1_ready.png"))
        app.run_process()

    def finish():
        snap("done")
        grab(root, os.path.join(V_DIR, "ui_v290_2_done.png"))
        root.quit()

    def poll():
        if time.time() > st["deadline"]:
            st["timeout"] = True
            print("  ! 超时退出")
            snap("timeout")
            root.quit()
            return
        if st["phase"] == "load":
            if SRC in app.bom_file_infos:
                st["phase"] = "ready"
                root.after(500, begin_process)
        elif st["phase"] == "ready":
            # 结果弹窗已弹出 + 状态栏已收尾 => 全流程结束
            # （v2.9.0 起结果弹窗只有一个，不再有「核算完成 / 是否打开目标文件夹？」那一次）
            if (any(e[0] == "ask" and e[1] == "处理成功" for e in events)
                    and "处理完成" in app.label_status.cget("text")):
                st["phase"] = "finishing"
                root.after(600, finish)
                return
        root.after(150, poll)

    root.after(0, start)
    root.after(150, poll)
    root.after(150000, root.quit)
    root.update_idletasks()
    root.attributes("-topmost", True)
    root.lift()
    root.focus_force()
    root.mainloop()

    print("\n--- 界面状态 ---")
    check("未超时", not st.get("timeout"))
    check("Sheet 清单读出", st.get("sheets") == ["封面", "物料清单"], str(st.get("sheets")))
    rd = st.get("ready", {})
    check("就绪态状态栏正常", "准备就绪" in rd.get("status", "") or "就绪" in rd.get("status", ""),
          rd.get("status"))

    print("\n--- 启动行为（v2.9.0：不冒空窗 / 一次到位的居中 / emoji 延迟补字） ---")
    # 窗口本来就是我们自己建的，构造完必须已经可见（入口 withdraw、reveal 里 deiconify）
    check("构造完成时窗口已可见（withdraw → reveal 生效）",
          bool(root.winfo_ismapped()), "ismapped=%s" % root.winfo_ismapped())
    # 居中口径 = 工作区（扣任务栏）正中，不是整屏正中
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    wl, wt, wr, wb = mod.get_work_area(sw, sh)
    exp_x = wl + (wr - wl - root.winfo_width()) // 2
    exp_y = wt + (wb - wt - root.winfo_height()) // 2
    check("窗口按「工作区」居中（不是整屏）",
          abs(root.winfo_x() - exp_x) <= 3 and abs(root.winfo_y() - exp_y) <= 3,
          "实际=(%d,%d) 期望=(%d,%d) 工作区=%dx%d" % (root.winfo_x(), root.winfo_y(),
                                                     exp_x, exp_y, wr - wl, wb - wt))
    check("窗口尺寸 = 1280x980",
          (root.winfo_width(), root.winfo_height()) == (mod.WIN_W, mod.WIN_H),
          "%dx%d" % (root.winfo_width(), root.winfo_height()))
    # 延迟的 emoji 已在主循环里补完；图例里应是真 emoji，而不是占位全角空格
    check("emoji 延迟补字已完成（队列已清空）", app._late_emoji == [],
          "剩余 %d 个" % len(app._late_emoji))
    check("图例文本已是真 emoji（非占位）",
          "📋" in app.label_legend.cget("text"),
          repr(app.label_legend.cget("text")))

    print("\n--- 弹窗序列 ---")
    print("     events =", events)
    titles = [e[1] for e in events]
    check("没有失败/错误弹窗", not any(e[0] in ("warn", "error") for e in events), str(events))
    check("结果弹窗只有「处理成功」一个（v2.9.0 不再重复确认）",
          titles == ["处理成功"], str(titles))
    dn = st.get("done", {})
    check("结束后按钮恢复可点 + 文案还原",
          dn.get("btn_state") == "normal" and dn.get("btn_text", "").startswith("▶"),
          "%s / %s" % (dn.get("btn_state"), dn.get("btn_text")))
    check("进度条走满", dn.get("progress", (0, 0))[0] == dn.get("progress", (0, 1))[1],
          str(dn.get("progress")))

    print("\n--- 控件无裁切（窗口活着时量的） ---")
    for label in ("ready", "done"):
        s = st.get(label)
        if not s:
            continue
        cv_w = s["canvas"][0]
        sr_bottom = s["sr_bottom"]
        bad = []
        for name, m in s["clip"].items():
            if not m["mapped"]:
                bad.append("%s(未映射)" % name)
            elif m["cx1"] > cv_w + 2:                    # 越出窗口右边界 = 横向裁切
                bad.append("%s(右边界 %d > %d)" % (name, m["cx1"], cv_w))
            elif sr_bottom > 0 and m["cy1"] > sr_bottom + 2:   # 越出滚动内容区 = 纵向裁切
                bad.append("%s(内容底 %d > %d)" % (name, m["cy1"], sr_bottom))
        check("%s 态：6 个关键控件都在可滚动内容区内（未裁切）" % label, not bad,
              "滚动内容底=%.0f，问题：%s" % (sr_bottom, bad))
        check("%s 态：主滚动区 scrollregion 已计算" % label,
              s["scrollregion"].strip() not in ("", "0 0 0 0"), s["scrollregion"])
        check("%s 态：scrollregion 覆盖整块内容(frame_h=%d)" % (label, s["frame_h"]),
              sr_bottom >= s["frame_h"] - 2, "sr_bottom=%.0f" % sr_bottom)
        # 卡片超出窗口可视高度是「可滚动」，不是裁切 —— 记录下来备查
        below = [n for n, m in s["clip"].items() if m["cy1"] > s["canvas"][1]]
        print("     | %s：窗口可视高 %d，需滚动查看的控件 %s"
              % (label, s["canvas"][1], below or "无"))

    print("\n--- 日志内容 ---")
    txt = dn.get("log", "")
    for k in ["缩进式手工 BOM", "展开完成", "223 个标准料 + 328 条替代料",
              "子项类型", "v2.9.0"]:
        check("日志含「%s」" % k, k in txt)
    check("日志无「展开失败」", "展开失败" not in txt)
    check("日志无「非首行」刷屏告警", "非首行" not in txt)
    for line in txt.splitlines():
        if "识别为" in line or "展开" in line or "[结束]" in line:
            print("     |", line.strip())

    print("\n--- 结果文件 ---")
    out = os.path.join(OUT_DIR, os.path.basename(SRC))
    check("结果文件已生成", os.path.isfile(out), out)
    if os.path.isfile(out):
        wb = load_workbook(out, data_only=False)
        check("工作表 = 封面 + 物料清单", wb.sheetnames == ["封面", "物料清单"],
              str(wb.sheetnames))
        ws = wb["物料清单"]
        check("零合并（展开干净）", len(ws.merged_cells.ranges) == 0,
              str(len(ws.merged_cells.ranges)))
        check("行数 = 551 + 表头 + 合计 = 553", ws.max_row == 553, str(ws.max_row))
        check("列数 = 21", ws.max_column == 21, str(ws.max_column))
        hdr = [ws.cell(row=1, column=c).value for c in range(1, 22)]
        check("第 17 列 = 子项类型", hdr[16] == "子项类型", str(hdr[16]))
        check("末两列表头 = 含税单价/价税合计",
              hdr[19] == "含税单价" and hdr[20] == "价税合计", str(hdr[19:21]))
        check("尾行 = 合计 + SUM 公式",
              ws.cell(row=553, column=10).value == "合计"
              and str(ws.cell(row=553, column=21).value).startswith("=SUM("),
              "%r / %r" % (ws.cell(row=553, column=10).value,
                           ws.cell(row=553, column=21).value))
        marks = {}
        for r in range(2, 553):
            v = ws.cell(row=r, column=17).value
            marks[v] = marks.get(v, 0) + 1
        check("标记列只有 标准/替代", set(marks) <= {"标准", "替代"}, str(marks))
        check("标准 223 / 替代 328",
              marks.get("标准") == 223 and marks.get("替代") == 328, str(marks))
        # 语义：默认模式(不勾「保留所有含税单价」)下每个合并组只留 1 行参与补价
        #      = 该组的「标准」行；没挂价格库 → 这些行标橙「待核准」，
        #      被淘汰的「替代」行价格列被清空(NO_FILL)。故橙行数 == 标准行数 == 组数。
        def _fill(r):
            return ws.cell(row=r, column=21).fill.start_color.rgb or ""
        n_std = sum(1 for r in range(2, 553)
                    if ws.cell(row=r, column=17).value == "标准")
        n_alt = sum(1 for r in range(2, 553)
                    if ws.cell(row=r, column=17).value == "替代")
        orange_rows = [r for r in range(2, 553) if _fill(r) == "00FFA500"]
        check("没挂价格库 → 全部保留行(=%d 个标准行)标橙待核准" % n_std,
              len(orange_rows) == n_std == 223, "%d 行标橙 / n_std=%d" % (len(orange_rows), n_std))
        check("橙行全部是「标准」行",
              all(ws.cell(row=r, column=17).value == "标准" for r in orange_rows))
        check("被淘汰的 %d 条替代行价格列已清空(NO_FILL)" % n_alt,
              n_alt == 328 and all(_fill(r) == "00000000"
                                   for r in range(2, 553)
                                   if ws.cell(row=r, column=17).value == "替代"))
        check("保留行价格列均为空(无价格库可补)",
              all(ws.cell(row=r, column=20).value in (None, "") for r in orange_rows))
        check("序号 1..551 连续",
              [ws.cell(row=r, column=1).value for r in range(2, 553)] == list(range(1, 552)))
        wb.close()

    for p in ("ui_v290_1_ready.png", "ui_v290_2_done.png"):
        check("截图 %s 已保存" % p, os.path.isfile(os.path.join(V_DIR, p)))

    # 还原配置
    if os.path.exists(cfg_bak):
        shutil.copy2(cfg_bak, CONFIG)
        os.remove(cfg_bak)
        print("\n（cleaner_config.json 已还原）")

    mod.messagebox.showinfo, mod.messagebox.askyesno, mod.messagebox.showwarning = \
        orig_info, orig_ask, orig_warn

    print("\n" + "=" * 66)
    n_ok = sum(1 for _, ok, _ in CASES if ok)
    print("GUI 冒烟：通过 %d / %d" % (n_ok, len(CASES)))
    for name, ok, detail in CASES:
        if not ok:
            print("  ✗ %s  %s" % (name, detail))
    print("=" * 66)
    return 0 if n_ok == len(CASES) else 1


if __name__ == "__main__":
    sys.exit(main())
