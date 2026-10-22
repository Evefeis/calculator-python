# -*- coding: utf-8 -*-
"""启动 exe 并截图，验证「窗口渲染 + 引擎链路」是否真的跑通。

默认：只启动、截图（看 UI）。
--selftest：额外设置 RD_SELFTEST，让前端预填路径并自动跑一次 RD 清洗，
            截图里应能看到进度条走满、校验清单全 OK、结果预览有表 —— 
            这一张图就把整条链路证完了。
"""

import argparse
import os
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
EXE = os.path.join(ROOT, "src-tauri", "target", "release", "rd-toolbox.exe")
SHOT_DIR = os.path.join(HERE, "shots")

SRC = os.path.join(HERE, "in", "spike_A_区域总表.xlsx")
OUT = os.path.join(HERE, "out", "UI")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--selftest", action="store_true")
    ap.add_argument("--wait", type=float, default=4.0)
    ap.add_argument("--name", default="shell.png")
    args = ap.parse_args()

    os.makedirs(SHOT_DIR, exist_ok=True)
    shot = os.path.join(SHOT_DIR, args.name)

    env = dict(os.environ)
    if args.selftest:
        os.makedirs(OUT, exist_ok=True)
        env["RD_SELFTEST"] = f"{SRC}|{OUT}"
        print(f"自检模式：{SRC}|{OUT}")

    p = subprocess.Popen([EXE], cwd=os.path.dirname(EXE), env=env)
    time.sleep(args.wait)

    try:
        from PIL import ImageGrab
        img = ImageGrab.grab()
        img.save(shot)
        print("截图：", shot, img.size)
    except Exception as e:
        print("截图失败：", e)

    subprocess.run(["taskkill", "/IM", "rd-toolbox.exe", "/F"], capture_output=True)
    try:
        rc = p.wait(timeout=5)
        print("进程退出码 =", rc)
    except Exception:
        print("进程未退出（已在前面强杀）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
