# -*- coding: utf-8 -*-
"""安装包（NSIS）验收：静默安装 → 检查文件齐全 → 起一次确认引擎能拉起 → 卸载。

为什么值得单独验一遍：
    `tauri build` 成功 ≠ 装出来能跑。最容易翻车的两点是
      ① `bundle.resources` 有没有把 `engine.exe` 真的放到**主程序同级**
         （`resolve_engine()` 只认同级，放错目录就会静默回退 dev 模式然后报找不到）；
      ② 装到 `%LOCALAPPDATA%` 后配置能不能写（走 data_dir() 的试写回退）。
    还有一条只有装完才验得出来的：**外壳被强杀后引擎会不会变成硬孤儿**。

NSIS 静默安装：`<setup>.exe /S /D=<目录>`（`/D` 必须最后、且**不能加引号**）。
卸载：`<目录>\\uninstall.exe /S`。

孤儿回收为什么分两段断言：引擎是 PyInstaller onefile，跑起来必然是**两个**
engine.exe（bootloader + 真 Python），外壳被强杀后两者死亡时机差一个数量级
（真 Python 秒级、bootloader 15~20s 自行清理收尾）。详见脚本里那段注释。

用法：
    python verify_install.py                      # 自动找最新 setup
    python verify_install.py --setup <路径>
    python verify_install.py --keep               # 验完不卸载（要留着看）
"""

import argparse
import glob
import json
import os
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
BUNDLE_DIR = os.path.join(ROOT, "src-tauri", "target", "release", "bundle", "nsis")
TEST_DIR = os.path.join(HERE, "out", "install_test")

ok_all, bad_all = [], []


def chk(cond, title, detail=""):
    if cond:
        ok_all.append(title)
        print(f"  ✓ {title}")
    else:
        bad_all.append(title)
        print(f"  ✗ {title}" + (f"  —— {detail}" if detail else ""))


def find_setup():
    cands = sorted(glob.glob(os.path.join(BUNDLE_DIR, "*-setup.exe")),
                   key=os.path.getmtime, reverse=True)
    return cands[0] if cands else None


def proc_names():
    r = subprocess.run(["tasklist", "/FO", "CSV", "/NH"], capture_output=True)
    return r.stdout.decode("utf-8", "replace")


def engine_count():
    """当前有几个 engine.exe。

    ★ 为什么是「几个」而不是「有没有」：
      引擎是 PyInstaller **onefile**，正常跑起来必然是**两个** engine.exe ——
      外层 bootloader（解包 + 等子进程）+ 真正跑 Python 的子进程，同名。
      外壳被强杀时两者的死亡时机完全不同（见下面孤儿回收的断言）。
    """
    r = subprocess.run(["tasklist", "/FI", "IMAGENAME eq engine.exe", "/FO", "CSV", "/NH"],
                       capture_output=True)
    return r.stdout.decode("utf-8", "replace").lower().count("engine.exe")


def kill_all():
    for n in ("研发工具箱.exe", "rd-toolbox.exe", "engine.exe"):
        subprocess.run(["taskkill", "/IM", n, "/F"], capture_output=True)


def engine_call(exe, cmd, params=None, timeout=300):
    """把一条指令直接喂给**装好的** engine.exe（不走 Rust 壳），拿它的回包。

    为什么非要碰真 exe：所有回归脚本跑的都是 `engine/engine_main.py`（源码模式），
    venv 里 tkinter / Pillow / pandas 全都有 —— 而冻结后 tkinter/PIL 被
    `--exclude-module` 摘掉了。**只有真 exe 才会暴露「业务源码顶层 imports 缺依赖」**
    （实测踩过：成本核算页在 exe 里点不开，因为 account_v2.9.3.py 顶层要 PIL）。
    """
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    env["PYTHONUNBUFFERED"] = "1"
    req = json.dumps({"id": "1", "cmd": cmd, "params": params or {}},
                     ensure_ascii=False) + "\n"
    try:
        r = subprocess.run([exe], input=req.encode("utf-8"), capture_output=True,
                           cwd=os.path.dirname(exe), env=env, timeout=timeout)
    except subprocess.TimeoutExpired:
        return {"ok": False, "error": {"message": f"{cmd} 超时（{timeout}s）"}}
    for line in r.stdout.decode("utf-8", "replace").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            ev = json.loads(line)
        except Exception:
            continue
        if ev.get("type") == "done":
            return ev
    err = r.stderr.decode("utf-8", "replace")[-400:]
    return {"ok": False, "error": {"message": f"没有 done 回包；stderr 尾部：{err}"}}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--setup", default=None)
    ap.add_argument("--keep", action="store_true", help="验完不卸载")
    args = ap.parse_args()

    setup = args.setup or find_setup()
    if not setup or not os.path.exists(setup):
        print(f"找不到安装包（看 {BUNDLE_DIR}）")
        return 2
    size = os.path.getsize(setup)
    print(f"安装包：{setup}  ({size:,} 字节 / {size/1048576:.1f} MB)\n")

    chk(size > 5 * 1024 * 1024, f"安装包体积合理（{size/1048576:.1f} MB）",
        "太小，引擎八成没打进去")

    target = TEST_DIR
    if os.path.isdir(target):
        subprocess.run(["taskkill", "/IM", "uninstall.exe", "/F"], capture_output=True)
        subprocess.run(["cmd", "/c", "rmdir", "/s", "/q", target],
                       capture_output=True)
    os.makedirs(target, exist_ok=True)

    # ---- 静默安装 ----
    print(f"静默安装到：{target}")
    r = subprocess.run([setup, "/S", f"/D={target}"], capture_output=True, timeout=600)
    # NSIS 的 /S 常常立刻返回，实际解包还在跑；等目录稳定下来
    deadline = time.time() + 180
    while time.time() < deadline:
        names = os.listdir(target) if os.path.isdir(target) else []
        if any(n.lower().endswith(".exe") for n in names) and len(names) >= 3:
            time.sleep(3)
            break
        time.sleep(1)
    print(f"  退出码 {r.returncode}（NSIS 常为 0 或非 0，以目录内容为准）\n")

    names = sorted(os.listdir(target)) if os.path.isdir(target) else []
    print("  安装目录内容：" + ", ".join(names[:12]) + (" ..." if len(names) > 12 else ""))
    print()

    chk("engine.exe" in [n.lower() for n in names],
        "引擎与主程序**同级**（resolve_engine 只认同级）",
        f"目录里没有 engine.exe：{names}")

    mains = [n for n in names
             if n.lower().endswith(".exe")
             and n.lower() not in ("engine.exe", "uninstall.exe")]
    chk(bool(mains), "主程序 exe 存在", f"没找到主程序：{names}")
    if not mains:
        print("\n失败：没有主程序，后面的用例没法跑。")
        return 1
    main_exe = os.path.join(target, mains[0])
    print(f"  主程序：{mains[0]}  ({os.path.getsize(main_exe):,} 字节)\n")

    # ---- 冻结后三份业务源码还导得进吗（只有真 exe 才考得出来）----
    engine_exe = os.path.join(target, "engine.exe")
    ev = engine_call(engine_exe, "probe_imports")
    if ev.get("ok"):
        data = ev.get("data") or {}
        for key, label in (("rd", "研发订单清洗"), ("cost", "BOM 成本核算"),
                           ("second", "BOM 二供识别")):
            info = data.get(key) or {}
            chk(bool(info.get("ok")),
                f"[冻结] {label} 业务源码可加载（{info.get('file')}）",
                str(info.get("error") or "无回包"))
    else:
        chk(False, "[冻结] 三份业务源码 import 探测",
            str(ev.get("error", {}).get("message"))[:300])
    print()

    # ---- 起一次，确认引擎真被拉起 ----
    kill_all()
    log_path = os.path.join(target, "engine.log")
    if os.path.exists(log_path):
        os.remove(log_path)
    p = subprocess.Popen([main_exe], cwd=target)
    time.sleep(25)

    procs = proc_names()
    chk(mains[0] in procs, "主程序进程在跑")
    chk("engine.exe" in procs, "引擎进程被拉起（Python 侧无需用户装 Python）")
    n_engine = engine_count()
    chk(n_engine >= 2, f"引擎是 onefile 双进程形态（bootloader + 真 Python，实得 {n_engine}）",
        "少于 2 个 —— 可能跑的是 dev 模式（未用打包好的 engine.exe）")

    has_log = os.path.exists(log_path)
    chk(has_log, "engine.log 已落盘（Rust 侧 stderr 排水线程在工作）")
    if has_log:
        text = open(log_path, encoding="utf-8", errors="replace").read()
        chk("引擎启动" in text, "engine.log 里有启动横幅")

    # ---- 强杀外壳，看孤儿回收 ----
    #
    # 这里用 taskkill /F 是**故意**的：Rust 侧的 RunEvent::Exit 回收代码根本不会跑，
    # 能救场的只有引擎自己 —— 引擎侧守护线程看的是 RD_SHELL_PID（外壳真实 PID）。
    # 为什么不能用 os.getppid()：onefile 下 getppid() 拿到的是 bootloader，
    # 它并不监视自己的父进程，外壳死了它还活着 → 看门狗永不触发 → 硬孤儿。
    #
    # 两层死亡时机（实测，别把断言写成一个数）：
    #   ① 真 Python 子进程：守护线程 1s 轮询 → **秒级**退出（RD_SHELL_PID 生效）
    #   ② onefile bootloader：它是子进程的父，子进程一死它就**自行**收尾
    #      —— 删掉 %TEMP%\_MEIxxxx 解包目录，实测要 15~20s。
    #      刻意**不**去强杀它：bootloader 一被强杀就没人清理临时目录了，
    #      拿 20s 的「进程还在」换一堆永久留在 %TEMP% 的解包垃圾不划算。
    print(f"\n  强杀主程序（不带 /T，模拟任务管理器结束进程）…")
    subprocess.run(["taskkill", "/IM", mains[0], "/F"], capture_output=True)

    gone_py = None
    t0 = time.time()
    while time.time() - t0 < 12:
        if engine_count() <= 1:          # 真 Python 已退（只剩 bootloader）
            gone_py = time.time() - t0
            break
        time.sleep(0.5)
    chk(gone_py is not None,
        f"真 Python 引擎在 {gone_py:.1f}s 内自退（RD_SHELL_PID 看门狗生效）"
        if gone_py is not None else "",
        "12s 内还是两个进程 —— 看门狗没生效，引擎成了硬孤儿（外壳被强杀后无人回收）")

    gone_all = None
    t0 = time.time()
    while time.time() - t0 < 45:
        if engine_count() == 0:
            gone_all = time.time() - t0
            break
        time.sleep(1)
    chk(gone_all is not None,
        f"bootloader 随后自行收尾并退出（+{gone_all:.0f}s）" if gone_all is not None else "",
        "45s 内 bootloader 还在 —— 临时目录没被清理")

    kill_all()

    # ---- 卸载 ----
    if not args.keep:
        un = os.path.join(target, "uninstall.exe")
        if os.path.exists(un):
            subprocess.run([un, "/S"], capture_output=True, timeout=300)
            time.sleep(6)
            left = os.listdir(target) if os.path.isdir(target) else []
            chk(not left, "卸载后目录已清空", f"残留 {left[:6]}")
        subprocess.run(["cmd", "/c", "rmdir", "/s", "/q", target],
                       capture_output=True)
    else:
        print(f"  （--keep：保留安装结果在 {target}）")

    print(f"\n===== 汇总：{len(ok_all)} 通过 / {len(bad_all)} 未通过 =====")
    for b in bad_all:
        print("  未通过：" + b)
    return 1 if bad_all else 0


if __name__ == "__main__":
    sys.exit(main())
