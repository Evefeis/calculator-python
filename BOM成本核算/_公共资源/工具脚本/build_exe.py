# -*- coding: utf-8 -*-
"""
一键打包脚本（Windows）
============================================================
用法：在项目目录下执行
    .venv\\Scripts\\python.exe build_exe.py

它做三件事：
 1) 用 Pillow 把 calculator_hd.png 转成"真正的"多尺寸 calculator_hd.ico
    —— 关键点：直接把 png 改后缀成 .ico 是无效文件，PyInstaller 打包时
       会报错或直接静默忽略，导致 exe 图标不显示。
 2) 调用 PyInstaller 打包成单文件、无控制台窗口的 exe。
 3) 把 png 与 ico 一起塞进包内（--add-data），这样程序运行时
    标题栏 / 任务栏图标也能正常显示（不是只有 exe 文件本身有图标）。
"""
import os
import sys
import shutil
import subprocess

BASE = os.path.dirname(os.path.abspath(__file__))
PNG = os.path.join(BASE, "calculator_hd.png")
ICO = os.path.join(BASE, "calculator_hd.ico")
ENTRY = os.path.join(BASE, "main_workbench.py")
APP_NAME = "派能科技_研发采购综合管理工作台"
SIZES = [(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (24, 24), (16, 16)]


def make_ico():
    """由 PNG 生成真正的多分辨率 ICO（含 16~256 共 7 档，兼顾任务栏/资源管理器/高 DPI）

    关键：先裁掉透明留白，让图形占满画框，否则 16x16 下会缩成一团糊的方块。
    """
    if not os.path.exists(PNG):
        print(f"[错误] 找不到图标源文件: {PNG}")
        sys.exit(1)

    from PIL import Image
    im = Image.open(PNG).convert("RGBA")
    bbox = im.split()[3].getbbox()          # 非透明像素边界
    if bbox:
        im = im.crop(bbox)
    side = max(im.size)
    canvas = Image.new("RGBA", (side, side), (0, 0, 0, 0))
    canvas.paste(im, ((side - im.size[0]) // 2, (side - im.size[1]) // 2))
    canvas.save(ICO, format="ICO", sizes=SIZES, bitmap_format="bmp")

    # 校验：真 ICO 的文件头必须是 00 00 01 00（PNG 是 89 50 4E 47）
    with open(ICO, "rb") as f:
        head = f.read(4)
    if head != b"\x00\x00\x01\x00":
        print(f"[错误] 生成的 ICO 文件头异常: {head!r}")
        sys.exit(1)
    print(f"[1/3] 已生成多尺寸 ICO: {ICO}  ({os.path.getsize(ICO)} 字节, 去留白后 {canvas.size[0]}px)")


def build():
    print(f"[2/3] 开始 PyInstaller 打包（首次约 1~3 分钟，请稍候）...")
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean",
        "--onefile",          # 打成单个 exe
        "--windowed",         # 不弹黑框
        "--name", APP_NAME,
        "--icon", ICO,        # exe 文件本身的图标
        # 把图标资源打进包内，供运行时代码（_setup_crisp_native_icon）动态加载
        "--add-data", f"{PNG}{os.pathsep}.",
        "--add-data", f"{ICO}{os.pathsep}.",
        "--hidden-import", "pandas",
        "--hidden-import", "openpyxl",
        "--hidden-import", "PIL",
        "--hidden-import", "PIL.Image",
        "--hidden-import", "PIL.ImageTk",
        ENTRY,
    ]
    print("      " + " ".join(cmd))
    r = subprocess.run(cmd, cwd=BASE)
    if r.returncode != 0:
        print(f"[错误] 打包失败，返回码 {r.returncode}")
        sys.exit(r.returncode)

    exe = os.path.join(BASE, "dist", APP_NAME + ".exe")
    print(f"[3/3] 打包完成 -> {exe}")
    if not os.path.exists(exe):
        print("[警告] 未在 dist 下找到产物，请检查上方日志。")
        return exe
    print(f"      文件大小: {os.path.getsize(exe) / 1024 / 1024:.1f} MB")
    print("\n提示：dist\\ 目录下的 exe 可直接拷走使用，图标资源已内置，无需附带 png/ico。")
    return exe


if __name__ == "__main__":
    # 确保用的是装了 PyInstaller/Pillow 的解释器
    try:
        import PyInstaller  # noqa: F401
        import PIL  # noqa: F401
    except ImportError as e:
        print(f"[错误] 当前解释器缺少依赖: {e}")
        print(f"       请改用项目虚拟环境执行：{os.path.join(BASE, '.venv', 'Scripts', 'python.exe')} build_exe.py")
        sys.exit(1)

    make_ico()
    build()
