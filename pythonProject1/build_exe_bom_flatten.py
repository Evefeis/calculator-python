# -*- coding: utf-8 -*-
"""
「手工BOM预处理」一键打包脚本（Windows）
============================================================
用法：
    .venv\\Scripts\\python.exe build_exe_bom_flatten.py            # 正常打包
    .venv\\Scripts\\python.exe build_exe_bom_flatten.py --no-icon  # 跳过图标重生成

做四件事：
 1) 调 make_icon.py 生成「真」多档 ICO（14 档），并把 ico/png 同步一份到本目录
    —— 关键点：直接把 png 改后缀成 .ico 是无效文件，PyInstaller 会报错或静默忽略，
       结果是 exe 图标不显示。且只有 7 档的 ICO 在 125%/250% 缩放下会取不到原生档 → 发虚。
 2) PyInstaller 打成单文件、无控制台窗口的 exe
 3) --icon 给 exe 文件本身；--add-data 把 ico/png 打进包内供运行时代码加载
    （两个都要有，否则会出现「exe 有图标但标题栏/任务栏没图标」）
 4) 打包后自检：exe 资源段是否真有图标 + 内嵌 ICO 档位是否齐全
============================================================
"""
import os
import struct
import shutil
import subprocess
import sys

BASE = os.path.dirname(os.path.abspath(__file__))                 # pythonProject1
STAGE = os.path.join(os.path.dirname(BASE), "BOM预处理", "v1.0")   # 图标源与过程文件
MAKE_ICON = os.path.join(STAGE, "make_icon.py")

ENTRY = os.path.join(BASE, "bom_flatten_v1.0.py")
ICO = os.path.join(BASE, "bom_flatten.ico")
PNG = os.path.join(BASE, "bom_flatten.png")
APP_NAME = "手工BOM预处理"
NEED_SIZES = [16, 20, 24, 28, 32, 36, 40, 48, 56, 64, 80, 96, 128, 256]


def ensure_icon():
    """生成 ICO/PNG 并同步到程序所在目录（源码模式下程序也要能找到图标）"""
    if os.path.isfile(MAKE_ICON):
        print("[1/4] 调用 make_icon.py 生成图标 ...")
        r = subprocess.run([sys.executable, MAKE_ICON], cwd=STAGE)
        if r.returncode != 0:
            print("[错误] make_icon.py 失败")
            sys.exit(r.returncode)
        for name in ("bom_flatten.ico", "bom_flatten.png"):
            s = os.path.join(STAGE, name)
            if os.path.isfile(s):
                shutil.copy2(s, os.path.join(BASE, name))
        print("      已同步 bom_flatten.ico / bom_flatten.png -> %s" % BASE)
    elif not os.path.isfile(ICO):
        print("[错误] 既没有 %s，也没有现成的 %s" % (MAKE_ICON, ICO))
        sys.exit(1)

    # 自检：真 ICO 文件头 + 档位齐全
    with open(ICO, "rb") as f:
        head = f.read(6)
    if head[:4] != b"\x00\x00\x01\x00":
        print("[错误] %s 不是真 ICO（文件头 %r），PyInstaller 会忽略它" % (ICO, head[:4]))
        sys.exit(1)
    cnt = struct.unpack("<H", head[4:6])[0]
    with open(ICO, "rb") as f:
        b = f.read()
    got = []
    for i in range(cnt):
        w = struct.unpack("<B", b[6 + i * 16: 7 + i * 16])[0]
        got.append(w or 256)
    missing = [s for s in NEED_SIZES if s not in sorted(got)]
    if missing:
        print("[错误] ICO 缺档 %s —— 这些缩放比下图标会被系统硬缩而发虚" % missing)
        sys.exit(1)
    print("      图标自检通过：真 ICO，%d 档齐全，%d 字节"
          % (len(got), os.path.getsize(ICO)))


def build(clean=True):
    print("[2/4] PyInstaller 打包中（首次约 1~3 分钟）...")
    sep = os.pathsep      # Windows 上是 ';'
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm",
        # --clean 会清掉 build/ 缓存与全局缓存（几十个文件）。
        # 在带「批量删除保护」的环境里这一步可能被拦下 → 用 --no-clean 复用缓存重跑。
        *(["--clean"] if clean else []),
        "--onefile",                      # 单文件
        "--windowed",                     # 不弹黑框
        "--name", APP_NAME,
        "--icon", ICO,                    # exe 文件本身的图标
        # 把图标资源打进包内，供运行时代码（set_window_icon）动态加载
        "--add-data", "%s%s." % (ICO, sep),
        "--add-data", "%s%s." % (PNG, sep),
        "--hidden-import", "openpyxl",
        "--hidden-import", "openpyxl.styles",
        "--hidden-import", "openpyxl.utils",
        "--hidden-import", "openpyxl.worksheet._writer",
        # 瘦身：PyInstaller 的 openpyxl hook 会收进 openpyxl.utils.dataframe，
        # 而它 import pandas -> 连带 numpy/scipy 一大串（约 10MB+）。
        # 本程序只用 openpyxl 读写单元格，完全用不到，排除掉。
        # 注意：PIL 不能排除 —— openpyxl.drawing.image 是硬导入 PIL。
        "--exclude-module", "pandas",
        "--exclude-module", "numpy",
        "--exclude-module", "scipy",
        "--exclude-module", "matplotlib",
        ENTRY,
    ]
    print("      " + " ".join(cmd))
    r = subprocess.run(cmd, cwd=BASE)
    if r.returncode != 0:
        print("[错误] 打包失败，返回码 %d" % r.returncode)
        sys.exit(r.returncode)

    exe = os.path.join(BASE, "dist", APP_NAME + ".exe")
    if not os.path.isfile(exe):
        print("[错误] 未在 dist 下找到 %s" % exe)
        sys.exit(1)
    print("[3/4] 打包完成 -> %s  (%.1f MB)" % (exe, os.path.getsize(exe) / 1048576))
    return exe


def verify(exe):
    """自检：exe 资源段里到底有没有图标（打包日志说 'Copying icon to EXE' 不算数）"""
    import ctypes
    from ctypes import wintypes
    sh = ctypes.windll.shell32
    sh.ExtractIconExW.argtypes = [wintypes.LPCWSTR, ctypes.c_int,
                                  ctypes.POINTER(ctypes.c_void_p),
                                  ctypes.POINTER(ctypes.c_void_p), wintypes.UINT]
    sh.ExtractIconExW.restype = wintypes.UINT
    lg, sm = (ctypes.c_void_p * 1)(), (ctypes.c_void_p * 1)()
    n = sh.ExtractIconExW(exe, -1, lg, sm, 1)     # -1 = 数图标组数
    print("[4/4] 自检 exe 资源段：图标组 %d 个" % n)
    if n == 0:
        print("      [失败] exe 里没有图标资源！")
        return False

    # 逐档位检查 RT_GROUP_ICON（ExtractIconEx 只能数组数，证明不了档位）
    k32 = ctypes.windll.kernel32
    k32.LoadLibraryExW.argtypes = [wintypes.LPCWSTR, ctypes.c_void_p, wintypes.DWORD]
    k32.LoadLibraryExW.restype = ctypes.c_void_p
    k32.FreeLibrary.argtypes = [ctypes.c_void_p]
    # ⚠️ 这几个必须逐个声明 argtypes：默认按 32 位 int 传，
    #    64 位句柄会抛 "OverflowError: int too long to convert"。
    #    注意三者参数个数不同：FindResourceW 3 个 / LoadResource 2 个 / LockResource 1 个，
    #    写成同一套签名会报 "this function takes 3 arguments (2 given)"。
    k32.FindResourceW.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p]
    k32.FindResourceW.restype = ctypes.c_void_p
    k32.LoadResource.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    k32.LoadResource.restype = ctypes.c_void_p
    k32.LockResource.argtypes = [ctypes.c_void_p]
    k32.LockResource.restype = ctypes.c_void_p
    k32.SizeofResource.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    k32.SizeofResource.restype = wintypes.DWORD
    h = k32.LoadLibraryExW(exe, None, 0x2 | 0x20)   # AS_DATAFILE | AS_IMAGE_RESOURCE
    if not h:
        print("      [警告] 无法作为资源映像加载，跳过档位检查")
        return True

    RT_GROUP_ICON = 14
    found = []

    # ⚠️ 回调必须 4 个参数；GRPICONDIRENTRY 必须 _pack_=1（真实布局 14 字节紧凑结构）
    class GRPICONDIRENTRY(ctypes.Structure):
        _pack_ = 1
        _fields_ = [("bWidth", ctypes.c_ubyte), ("bHeight", ctypes.c_ubyte),
                    ("bColorCount", ctypes.c_ubyte), ("bReserved", ctypes.c_ubyte),
                    ("wPlanes", ctypes.c_ushort), ("wBitCount", ctypes.c_ushort),
                    ("dwBytesInRes", ctypes.c_uint), ("nID", ctypes.c_ushort)]

    EnumResNameProc = ctypes.WINFUNCTYPE(wintypes.BOOL, ctypes.c_void_p,
                                         ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)
    k32.EnumResourceNamesW.argtypes = [ctypes.c_void_p, ctypes.c_void_p,
                                       EnumResNameProc, ctypes.c_void_p]
    k32.EnumResourceNamesW.restype = wintypes.BOOL

    def cb(hMod, lpType, lpName, lParam):
        r = k32.FindResourceW(hMod, lpName, ctypes.c_void_p(RT_GROUP_ICON))
        if r:
            size = k32.SizeofResource(hMod, r)
            data = k32.LockResource(k32.LoadResource(hMod, r))
            if data and size >= 6:
                buf = ctypes.string_at(data, size)
                cnt = struct.unpack("<H", buf[4:6])[0]
                off = 6
                for _ in range(cnt):
                    if off + 14 > len(buf):
                        break
                    e = GRPICONDIRENTRY.from_buffer_copy(buf[off:off + 14])
                    found.append(e.bWidth or 256)
                    off += 14
        return True

    k32.EnumResourceNamesW(ctypes.c_void_p(h), ctypes.c_void_p(RT_GROUP_ICON),
                           EnumResNameProc(cb), None)
    sizes = sorted(found)
    print("      exe 内嵌图标档位: %s" % sizes)
    ok = all(s in sizes for s in NEED_SIZES)
    print("      %s" % ("14 档齐全 OK" if ok else "缺档 -> %s" % [s for s in NEED_SIZES if s not in sizes]))
    return ok


if __name__ == "__main__":
    try:
        import PyInstaller  # noqa: F401
    except ImportError:
        print("[错误] 当前解释器没装 PyInstaller，请改用项目虚拟环境：")
        print("       %s build_exe_bom_flatten.py" % os.path.join(BASE, ".venv", "Scripts", "python.exe"))
        sys.exit(1)

    if "--no-icon" not in sys.argv:
        ensure_icon()
    exe = build(clean="--no-clean" not in sys.argv)
    ok = verify(exe)
    print()
    print("产物：%s" % exe)
    print("图标：%s" % ("已内嵌 OK" if ok else "有问题，见上"))
    print("提示：dist\\ 下的 exe 可直接拷走用，图标资源已内置，无需附带 ico/png。")
    sys.exit(0 if ok else 2)
