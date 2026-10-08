# -*- coding: utf-8 -*-
"""v2.9.0 启动观感修复 —— 收尾：
   1) 把散落的剖析输出合并成一份《启动性能剖析_记录.txt》
   2) 把 6 份抓帧原始日志合并成一份
   3) 给三个有复用价值的工具起正式名字（并改好互相引用的文件名）
   4) 删掉一次性探针脚本与重复截图、child 日志
   5) 同步主程序归档副本、清 __pycache__
   6) 打印最终清单（含 MD5，供 _MANIFEST.csv 用）
"""
import hashlib
import os
import shutil

V = r"D:\calculator_python\BOM成本核算\v2.9.0"
SRC = r"D:\calculator_python\pythonProject1\account_v2.9.0.py"


def rd(name):
    p = os.path.join(V, name)
    if not os.path.isfile(p):
        return "(缺 %s)\n" % name
    return open(p, encoding="utf-8", errors="replace").read()


def rm(name):
    p = os.path.join(V, name)
    if os.path.isfile(p):
        os.remove(p)
        return True
    return False


# ---------- 1) 合并剖析留档 ----------
parts = [
    ("一、启动各阶段耗时（在进程内给每个阶段套计时；本机实测）", ["_probe_startup_out.txt"]),
    ("二、cProfile：按「自身耗时」排序（看到 394 次 Tcl 调用吃掉 928ms 那次）", ["_profile_out.txt"]),
    ("三、控件「首次触碰」成本（全部 <4ms，说明慢的不是控件数量）", ["_measure_firsttouch_out.txt"]),
    ("四、Tk() 与 TkinterDnD.Tk() 的建窗开销", ["_measure_dnd_out.txt"]),
    ("五、emoji 首次排版成本（真凶：本进程第一个 emoji 要 280~360ms）",
     ["_measure_emoji_out.txt", "_emoji_case3.txt", "_emoji_case1.txt", "_emoji_case2.txt"]),
    ("六、栈采样：耗时落在主程序的哪些行（创建图例 Label 那行占了 235ms）", ["_sample_out.txt"]),
    ("七、外部抓帧：Python 进程树认窗诊断（venv 的 pythonw 是转发器，窗口 PID ≠ Popen PID）",
     ["_diag_find_out.txt"]),
    ("八、改前 / 改后各 3 轮对比汇总", ["_compare_startup_out.txt"]),
]
buf = ["《v2.9.0 启动观感修复 —— 性能剖析与实测记录》",
       "=" * 78,
       "结论速览：",
       "  · Tk()                                            ≈ 130~165 ms",
       "  · 构建界面 create_layout()                        ≈ 470~700 ms",
       "  · 其中「第一个 emoji 排版」一次性开销              ≈ 280~360 ms  ← 已挪到窗口显示之后",
       "  · reveal：lift + 首帧绘制                          ≈ 285 ms",
       "  · 完整体验：完整界面出现 1760 ms → 1370 ms，且不再有空白窗、位置恒定居中",
       "",
       ""]
for title, files in parts:
    buf.append("=" * 78)
    buf.append("### " + title)
    buf.append("=" * 78)
    for f in files:
        buf.append("----- %s -----" % f)
        buf.append(rd(f).rstrip())
        buf.append("")
    buf.append("")
open(os.path.join(V, "启动性能剖析_记录.txt"), "w", encoding="utf-8").write("\n".join(buf))
print("已生成 启动性能剖析_记录.txt")

# ---------- 2) 合并抓帧原始日志 ----------
cg = ["《开窗抓帧原始日志（改前 / 改后 各 3 轮）》",
      "采集方式：capture_startup_v290.py 从外部监视真实入口；窗口按「进程树」认（不按 PID）。",
      "空白/近空判据：客户区里「与主色调不同的像素」占比 < 2%。", ""]
for grp, label in (("before", "改前（改前基线_account_v2.9.0_启动修复前.py）"),
                   ("after", "改后（account_v2.9.0.py）")):
    for i in (1, 2, 3):
        cg.append("=" * 78)
        cg.append("### %s 第 %d 轮" % (label, i))
        cg.append("=" * 78)
        cg.append(rd("_cap_%s_%d.txt" % (grp, i)).rstrip())
        cg.append("")
open(os.path.join(V, "抓帧原始日志_改前改后各3轮.txt"), "w", encoding="utf-8").write("\n".join(cg))
print("已生成 抓帧原始日志_改前改后各3轮.txt")

# ---------- 3) 工具有意义命名 ----------
RENAME = [("_capture_startup.py", "capture_startup_v290.py"),
          ("_compare_startup.py", "compare_startup_v290.py"),
          ("_baseline_before_startup.py", "改前基线_account_v2.9.0_启动修复前.py")]
for old, new in RENAME:
    src_, dst = os.path.join(V, old), os.path.join(V, new)
    if os.path.isfile(src_):
        shutil.move(src_, dst)
        print("  改名 %s → %s" % (old, new))
# 改掉互相引用的文件名
for f, subs in [("compare_startup_v290.py",
                 [("_baseline_before_startup.py", "改前基线_account_v2.9.0_启动修复前.py"),
                  ("_capture_startup.py", "capture_startup_v290.py")])]:
    p = os.path.join(V, f)
    t = open(p, encoding="utf-8").read()
    for a, b in subs:
        if a in t:
            t = t.replace(a, b)
    open(p, "w", encoding="utf-8", newline="\r\n").write(t)
    print("  已修正 %s 内的文件引用" % f)

# ---------- 4) 删除一次性探针与重复产物 ----------
DROP = ["_probe_startup.py", "_probe_startup_out.txt",
        "_profile_startup.py", "_profile_out.txt",
        "_profile_widgets.py", "_profile_widgets_out.txt",
        "_measure_dnd.py", "_measure_dnd_out.txt",
        "_measure_firsttouch.py", "_measure_firsttouch_out.txt",
        "_measure_emoji.py", "_measure_emoji_out.txt", "_measure_emoji2.py",
        "_emoji_case1.txt", "_emoji_case2.txt", "_emoji_case3.txt",
        "_dpi_probe.py", "_dpi_pw.txt", "_pw_probe.py", "_pw_trace.txt",
        "_enum_windows.py", "_diag_find.py", "_diag_find_out.txt", "_diag_find_child.log",
        "_run_and_watch.py", "_run_watch.log", "_run_watch_out.txt",
        "_sample_startup.py", "_sample_out.txt", "_summarize_startup.py",
        "_cap_before_child.log", "_cap_after_child.log",
        "_cap_before1_child.log", "_cap_before2_child.log", "_cap_before3_child.log",
        "_cap_after1_child.log", "_cap_after2_child.log", "_cap_after3_child.log",
        "_cap_before_out.txt", "_cap_after_out.txt", "_compare_startup_out.txt",
        "_patch_doc_startup.py",
        "_cap_before_1.txt", "_cap_before_2.txt", "_cap_before_3.txt",
        "_cap_after_1.txt", "_cap_after_2.txt", "_cap_after_3.txt",
        "before1_blank.png", "before2_blank.png", "before3_blank.png", "before_full.png",
        "before1_full.png", "before2_full.png", "before3_full.png",
        "after_full.png", "after1_full.png", "after2_full.png", "after3_full.png"]
n = sum(1 for f in DROP if rm(f))
print("  已删除一次性文件 %d 个" % n)

# ---------- 5) 同步归档副本 + 清缓存 ----------
shutil.copy2(SRC, os.path.join(V, "account_v2.9.0.py"))
a, b = open(SRC, "rb").read(), open(os.path.join(V, "account_v2.9.0.py"), "rb").read()
print("  归档副本已同步：一致 = %s  (%d 字节)" % (a == b, len(b)))
for d in (V, r"D:\calculator_python\pythonProject1"):
    pc = os.path.join(d, "__pycache__")
    if os.path.isdir(pc):
        shutil.rmtree(pc)
        print("  已清 __pycache__：", pc)

# ---------- 6) 最终清单 ----------
print()
print("=" * 92)
print("v2.9.0 目录最终状态")
print("=" * 92)
tot = 0
for f in sorted(os.listdir(V)):
    p = os.path.join(V, f)
    if os.path.isdir(p):
        s = sum(os.path.getsize(os.path.join(p, x)) for x in os.listdir(p))
        print("  [D] %-46s %9d  (%d files)" % (f, s, len(os.listdir(p))))
    else:
        raw = open(p, "rb").read()
        tot += len(raw)
        print("  [F] %-46s %9d  md5=%s" % (f, len(raw), hashlib.md5(raw).hexdigest()))
print()
print("顶层文件合计 %d 字节 = %.1f KB" % (tot, tot / 1024.0))
rest = [f for f in os.listdir(V) if f.startswith("_") and f.endswith(".py")]
print("残留 _*.py 临时脚本 =", rest or "无")
