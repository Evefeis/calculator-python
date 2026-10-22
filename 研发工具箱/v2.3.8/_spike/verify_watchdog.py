# -*- coding: utf-8 -*-
"""孤儿回收专项验证：**外壳被强杀**时引擎会不会自退。

为什么单独验、而不是并进 verify_install：
    ① 快 —— 不用装包、不用等窗口，改完引擎随手就能跑；
    ② 结构可控 —— 真实形态是「外壳 → onefile bootloader → 真 Python」三层，
       这里用假外壳精确复刻，并且能跑**对照组**把「坑」本身拿出来看；
    ③ 能把管道 EOF 那条路**堵死**，单独考「父进程守护线程」。

结构（刻意做成三层）：
    harness(本文件) ──spawn──> 假外壳(shell.py) ──spawn──> engine.exe
                                                     ├─(onefile)─> engine.exe(真 Python)
                                                     └─(可选)─> 托管进程（只握着 stdin 写端）
然后**只杀假外壳**（`taskkill /PID <shell> /F`，不带 /T），复刻「任务管理器结束进程」：
Rust 侧的 RunEvent::Exit 回收代码根本没机会跑，能救场的只剩引擎自己。

★ 为什么要那个「托管进程」：
    引擎还有一条更早的退路 —— stdin 管道读到 EOF（外壳一死，它持有的写端就关）。
    实测这条**总是先赢**，于是「看门狗到底有没有生效」根本看不出来。
    托管进程（`stdin=<引擎 stdin 的写端>`，自己啥也不干）把写端攥住，
    管道永远不 EOF，就只剩守护线程一条路 —— 这时才考得准。

两组（都挂托管进程）：
  实验组  RD_SHELL_PID = 假外壳 PID  → 守护线程应当秒级把真 Python 带走
  对照组  不传（回退 os.getppid()）   → 拿到的是 bootloader，外壳死了它还活着
                                       → 引擎残留（这组用来证明坑真实存在，不计成败）

★ 关于「多久算退干净」—— onefile 的双进程死亡时机差一个数量级，别写成一个数：
    · 真 Python 子进程：守护线程 1s 轮询 → **秒级**
    · bootloader：它是子进程的父，子进程一死它**自行**收尾 —— 删掉
      `%TEMP%\\_MEIxxxx` 解包目录，实测 15~22s。
      刻意**不**去强杀它：bootloader 一被强杀就没人清理临时目录，
      拿 20s 的「进程还在」换一堆永久留在 %TEMP% 的解包垃圾不划算。
    所以断言拆两条：真 Python 6s 内必退（硬指标）；整棵树 40s 内归零（无长期孤儿）。

★ 踩过的坑（别改回去）：
    · `os.getppid()` 在 onefile 下是 bootloader，**不是**外壳 → 看门狗永不触发；
      所以外壳真实 PID 由 Rust 侧用 `RD_SHELL_PID` 环境变量传进来。
    · 本脚本自己必须让假外壳**自报 PID**：venv 的 `Scripts\\python.exe` 是个
      redirector，会再 spawn 真正的解释器，外面 `Popen().pid` 拿到的不是它。

用法：
    python verify_watchdog.py             # 实验组 + 对照组
    python verify_watchdog.py --only-fix  # 只跑实验组（CI 用，快不了多少但少一组）
"""

import argparse
import json
import os
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
ENGINE = os.path.join(ROOT, "dist", "engine.exe")
VENV_PY = r"D:\calculator_python\pythonProject1\.venv\Scripts\python.exe"
TMP = os.path.join(HERE, "out", "_wd")
CREATE_NO_WINDOW = 0x08000000

SHELL_SRC = r'''# -*- coding: utf-8 -*-
import os, subprocess, sys, time
eng, logpath = sys.argv[1], sys.argv[2]
use_shell_pid, hold_stdin = sys.argv[3] == "1", sys.argv[4] == "1"

env = dict(os.environ)
if use_shell_pid:
    env["RD_SHELL_PID"] = str(os.getpid())   # 复刻 Rust 的 .env("RD_SHELL_PID", ...)
else:
    env.pop("RD_SHELL_PID", None)

log = open(logpath, "wb")
p = subprocess.Popen([eng], stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                     stderr=log, env=env, creationflags=0x08000000)

if hold_stdin:
    # 托管进程：把引擎 stdin 的**写端**攥在手里（它自己不读不写，只 hold）。
    # 外壳死后管道就不会 EOF，于是只剩「父进程守护线程」一条退路。
    keeper = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(600)"],
                              stdin=p.stdin, creationflags=0x08000000)
    sys.stdout.write("KEEPERPID %d\n" % keeper.pid)

line = p.stdout.readline().decode("utf-8", "replace").strip()
sys.stdout.write("SHELLPID %d\n" % os.getpid())   # 必须自报，见文件头注释
sys.stdout.write("READY " + line + "\n")
sys.stdout.flush()
time.sleep(600)
'''

ok_all, bad_all = [], []


def chk(cond, title, detail=""):
    if cond:
        ok_all.append(title)
        print(f"  ✓ {title}")
    else:
        bad_all.append(title)
        print(f"  ✗ {title}" + (f"  —— {detail}" if detail else ""))


def engine_count():
    r = subprocess.run(["tasklist", "/FI", "IMAGENAME eq engine.exe", "/FO", "CSV", "/NH"],
                       capture_output=True)
    return r.stdout.decode("utf-8", "replace").lower().count("engine.exe")


def kill_all_engine():
    subprocess.run(["taskkill", "/IM", "engine.exe", "/T", "/F"], capture_output=True)
    time.sleep(1.5)


def run_case(use_shell_pid, label, judge):
    print(f"--- {label} ---")
    kill_all_engine()
    os.makedirs(TMP, exist_ok=True)
    sh = os.path.join(TMP, "shell.py")
    logf = os.path.join(TMP, "engine_stderr.txt")
    with open(sh, "w", encoding="utf-8") as f:
        f.write(SHELL_SRC)
    if os.path.exists(logf):
        os.remove(logf)

    p = subprocess.Popen([VENV_PY, sh, ENGINE, logf, "1" if use_shell_pid else "0", "1"],
                         stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                         creationflags=CREATE_NO_WINDOW)
    shell_pid = keeper_pid = None
    ready = None
    end = time.time() + 60
    while time.time() < end:
        line = p.stdout.readline().decode("utf-8", "replace").strip()
        if line.startswith("SHELLPID "):
            shell_pid = int(line.split()[1])
        elif line.startswith("KEEPERPID "):
            keeper_pid = int(line.split()[1])
        elif line.startswith("READY "):
            ready = json.loads(line[6:])
            break
    if not ready or not shell_pid:
        print("  ✗ 拿不到握手（看 out/_wd/engine_stderr.txt）")
        subprocess.run(["taskkill", "/PID", str(p.pid), "/T", "/F"], capture_output=True)
        return None, None

    print(f"  握手：pid={ready.get('pid')}  ppid={ready.get('ppid')}"
          f"（onefile 下这是 bootloader）  shell_pid={ready.get('shell_pid')!r}")
    print(f"  引擎进程数={engine_count()}（bootloader + 真 Python）"
          f"  ·  stdin 写端由托管进程 {keeper_pid} 攥着（管道不会 EOF）")
    if use_shell_pid:
        chk(ready.get("shell_pid") == str(shell_pid),
            f"引擎收到 RD_SHELL_PID == 假外壳真实 PID（{shell_pid}）",
            f"实得 {ready.get('shell_pid')!r} —— 环境变量没传进去")

    print(f"  只杀假外壳（不带 /T，模拟任务管理器结束进程）…")
    subprocess.run(["taskkill", "/PID", str(shell_pid), "/F"], capture_output=True)

    # ① 真 Python 退没退：进程数由 2 掉到 1
    py_gone = None
    t0 = time.time()
    while time.time() - t0 < 6:
        if engine_count() <= 1:
            py_gone = time.time() - t0
            break
        time.sleep(0.25)

    # ② 整棵树（含 bootloader 自行收尾）多久归零
    all_gone = None
    t0 = time.time()
    while time.time() - t0 < 40:
        if engine_count() == 0:
            all_gone = time.time() - t0
            break
        time.sleep(1)

    err = ""
    if os.path.exists(logf):
        with open(logf, "rb") as f:
            err = f.read().decode("utf-8", "replace")
    wd_line = next((ln.strip() for ln in err.splitlines() if "[watchdog]" in ln), "")
    if wd_line:
        print(f"  引擎侧日志：{wd_line}")

    print(f"  真 Python 退出：{('%.1fs' % py_gone) if py_gone else '否'}"
          f"  ·  整棵树归零：{('%.0fs' % all_gone) if all_gone else '否（40s 内）'}")

    if keeper_pid:
        subprocess.run(["taskkill", "/PID", str(keeper_pid), "/F"], capture_output=True)
    kill_all_engine()
    print()

    if judge == "must_exit":
        chk(py_gone is not None,
            f"外壳被强杀后真 Python 秒级自退（{('%.1fs' % py_gone) if py_gone else '没退'}）"
            f" —— 唯一退路是父进程守护线程（管道被托管进程堵住了）",
            "6s 内还是两个进程：看门狗没生效（RD_SHELL_PID 没传 / 守护线程没起来）")
        chk(bool(wd_line), "引擎 stderr 里有 [watchdog] 自退日志（可追责）")
        chk(all_gone is not None,
            f"整棵树在 {('%.0fs' % all_gone) if all_gone else '>40'} 内归零（bootloader 自行清理 %TEMP%）",
            "bootloader 40s 还没走 —— 临时目录没被清理")
    else:
        verdict = "残留（坑复现）" if py_gone is None else f"{py_gone:.1f}s 后也退了（本机复现不出坑）"
        print(f"  （对照，不计成败）旧逻辑 os.getppid() 的结果：{verdict}")
    return py_gone, all_gone


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--only-fix", action="store_true", help="只跑实验组")
    args = ap.parse_args()

    if not os.path.exists(ENGINE):
        print(f"找不到引擎：{ENGINE}（先 python engine/build_engine.py）")
        return 2

    run_case(True, "实验组：传 RD_SHELL_PID（修复后，应自退）", judge="must_exit")
    if not args.only_fix:
        run_case(False, "对照组：不传，回退 os.getppid（老逻辑）", judge="info")

    print(f"===== 汇总：{len(ok_all)} 通过 / {len(bad_all)} 未通过 =====")
    for b in bad_all:
        print("  未通过：" + b)
    return 1 if bad_all else 0


if __name__ == "__main__":
    sys.exit(main())
