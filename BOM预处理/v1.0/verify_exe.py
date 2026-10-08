# -*- coding: utf-8 -*-
"""
打包后的 exe 验收脚本（不依赖主程序内部实现，独立复算）
============================================================
【1】exe 资源段里真有图标（ExtractIconExW）
【2】内嵌 ICO 档位 14 档齐全（枚举 RT_GROUP_ICON）
【3】包内真的打进了 bom_flatten.ico / .png
【4】--selftest：冻结后资源/配置路径落在 exe 旁边（不是 _MEIPASS 临时目录）
【5】★核心★ 等价性：源码版 vs exe 处理同一份源 BOM，逐格比对必须 0 差异
【6】结构自检：0 合并 / 标记列取值 / 默认无价格 / 序号连续
【附】与磁盘上「金标文件」比对 —— 仅作信息展示，因为它可能比源 BOM 旧

用法：
    python verify_exe.py [exe] [源BOM]
============================================================
"""
import ctypes
import datetime
import os
import shutil
import struct
import subprocess
import sys
import tempfile
from ctypes import wintypes

import openpyxl
from openpyxl.utils import get_column_letter as L

PROG = r"D:\calculator_python\pythonProject1\bom_flatten_v1.0.py"
PY = r"D:\calculator_python\pythonProject1\.venv\Scripts\python.exe"
DEFAULT_EXE = r"D:\calculator_python\pythonProject1\dist\手工BOM预处理.exe"
DEFAULT_SRC = (r"D:\工作\成本核算\NE3S-B-I核算\260904-NE3S-I&NE3S-B"
               r"\NE3S-I V1整机PCBA-BOM\BOM导出-2PCBA01-20267 (4).xlsx")
GOLD = (r"D:\工作\成本核算\NE3S-B-I核算\260904-NE3S-I&NE3S-B"
        r"\NE3S-I V1整机PCBA-BOM\BOM导出-2PCBA01-20267 (4)-展开.xlsx")
NEED_SIZES = [16, 20, 24, 28, 32, 36, 40, 48, 56, 64, 80, 96, 128, 256]
SHEET = "物料清单-展开"
MARK_COL, PRICE_COL, AMOUNT_COL = 17, 20, 21

PASS, FAIL, INFO = [], [], []


def chk(cond, msg):
    (PASS if cond else FAIL).append(msg)
    print("  [%s] %s" % ("OK" if cond else "!!", msg))
    return cond


def info(msg):
    INFO.append(msg)
    print("  [--] %s" % msg)


# --------------------------------------------------------------------------
def check_resource_icon(exe):
    print("\n【1】exe 资源段图标")
    sh = ctypes.windll.shell32
    sh.ExtractIconExW.argtypes = [wintypes.LPCWSTR, ctypes.c_int,
                                  ctypes.POINTER(ctypes.c_void_p),
                                  ctypes.POINTER(ctypes.c_void_p), wintypes.UINT]
    sh.ExtractIconExW.restype = wintypes.UINT
    lg, sm = (ctypes.c_void_p * 1)(), (ctypes.c_void_p * 1)()
    n = sh.ExtractIconExW(exe, -1, lg, sm, 1)
    chk(n > 0, "资源段图标组数 = %d（>0 才算 exe 真有图标）" % n)

    print("\n【2】内嵌 ICO 档位")
    k32 = ctypes.windll.kernel32
    k32.LoadLibraryExW.argtypes = [wintypes.LPCWSTR, ctypes.c_void_p, wintypes.DWORD]
    k32.LoadLibraryExW.restype = ctypes.c_void_p
    k32.FreeLibrary.argtypes = [ctypes.c_void_p]
    # ⚠️ 这几个必须逐个声明 argtypes：默认按 32 位 int 传，
    #    64 位句柄会报 "OverflowError: int too long to convert"。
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

    h = k32.LoadLibraryExW(exe, None, 0x2 | 0x20)     # AS_DATAFILE | AS_IMAGE_RESOURCE
    if not chk(bool(h), "可作为资源映像加载"):
        return

    class GRPICONDIRENTRY(ctypes.Structure):
        _pack_ = 1                    # 真实布局 14 字节，默认对齐补成 16 会读错
        _fields_ = [("bWidth", ctypes.c_ubyte), ("bHeight", ctypes.c_ubyte),
                    ("bColorCount", ctypes.c_ubyte), ("bReserved", ctypes.c_ubyte),
                    ("wPlanes", ctypes.c_ushort), ("wBitCount", ctypes.c_ushort),
                    ("dwBytesInRes", ctypes.c_uint), ("nID", ctypes.c_ushort)]

    EnumResNameProc = ctypes.WINFUNCTYPE(wintypes.BOOL, ctypes.c_void_p,
                                         ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)
    k32.EnumResourceNamesW.argtypes = [ctypes.c_void_p, ctypes.c_void_p,
                                       EnumResNameProc, ctypes.c_void_p]
    k32.EnumResourceNamesW.restype = wintypes.BOOL
    RT_GROUP_ICON = 14
    found = []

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
                    found.append(GRPICONDIRENTRY.from_buffer_copy(buf[off:off + 14]).bWidth or 256)
                    off += 14
        return True

    k32.EnumResourceNamesW(ctypes.c_void_p(h), ctypes.c_void_p(RT_GROUP_ICON),
                           EnumResNameProc(cb), None)
    k32.FreeLibrary(ctypes.c_void_p(h))
    sizes = sorted(found)
    print("       档位: %s" % sizes)
    chk(len(sizes) == 14, "内嵌 %d 档（期望 14）" % len(sizes))
    chk(all(s in sizes for s in NEED_SIZES),
        "14 档齐全（缺: %s）" % ([s for s in NEED_SIZES if s not in sizes] or "无"))


def check_archive(exe):
    print("\n【3】包内资源")
    names = []
    try:
        from PyInstaller.archive.readers import CArchiveReader
        toc = CArchiveReader(exe).toc
        names = [str(k) for k in (toc.keys() if hasattr(toc, "keys") else [e[-1] for e in toc])]
    except Exception as e:
        print("       (API 读取失败: %s，改用 pyi-archive_viewer)" % e)
        r = subprocess.run([PY, "-m", "PyInstaller.utils.cliutils.archive_viewer", "-l", exe],
                           stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        names = r.stdout.decode("utf-8", "replace").split()
    hits = sorted({n for n in names if "bom_flatten" in n})
    print("       命中: %s" % hits)
    chk(any("bom_flatten.ico" in n for n in names), "包内有 bom_flatten.ico")
    chk(any("bom_flatten.png" in n for n in names), "包内有 bom_flatten.png")


def check_selftest(exe):
    print("\n【4】冻结后的资源/配置路径（--selftest）")
    exedir = os.path.dirname(exe)
    txt = os.path.join(exedir, "bom_flatten_selftest.txt")
    if os.path.isfile(txt):
        os.remove(txt)
    r = subprocess.run([exe, "--selftest"], timeout=120, stdin=subprocess.DEVNULL,
                       stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    print("       退出码 = %d" % r.returncode)
    if not chk(os.path.isfile(txt), "生成自检文件"):
        return
    body = open(txt, encoding="utf-8").read()
    for ln in body.strip().splitlines():
        print("       | " + ln)
    chk("是否冻结运行    = True" in body, "确实是冻结程序")
    chk("未找到" not in body, "图标 ico/png 都能找到")
    chk(("CONFIG_PATH     = %s" % exedir) in body,
        "配置文件落在 exe 所在目录（不是 _MEIPASS 临时目录）")
    os.remove(txt)


def run_one(cmd, cwd=None):
    return subprocess.run(cmd, cwd=cwd, timeout=600, stdin=subprocess.DEVNULL,
                          stdout=subprocess.PIPE, stderr=subprocess.STDOUT)


def load_rows(path):
    a = openpyxl.load_workbook(path)[SHEET]
    rows = []
    for r in range(1, a.max_row + 1):
        rows.append([a.cell(row=r, column=c).value for c in range(1, a.max_column + 1)])
    return a, rows


def check_equivalence(exe, src):
    print("\n【5】等价性：源码版 vs exe（同一份源 BOM）")
    outname = os.path.splitext(os.path.basename(src))[0] + "-展开.xlsx"
    tmp = tempfile.mkdtemp(prefix="bomflatten_verify_")
    try:
        d1, d2 = os.path.join(tmp, "src"), os.path.join(tmp, "exe")
        os.makedirs(d1); os.makedirs(d2)
        r1 = run_one([PY, PROG, src, "-o", d1])
        r2 = run_one([exe, src, "-o", d2])
        print("       源码版退出码 %d / exe 退出码 %d" % (r1.returncode, r2.returncode))
        f1, f2 = os.path.join(d1, outname), os.path.join(d2, outname)
        if not chk(os.path.isfile(f1) and os.path.isfile(f2), "两边都产出了结果文件"):
            return None
        a, ra = load_rows(f1)
        b, rb = load_rows(f2)
        chk(len(ra) == len(rb), "行数一致 %d vs %d" % (len(ra), len(rb)))
        n, diffs = 0, []
        for i in range(max(len(ra), len(rb))):
            ra_i = ra[i] if i < len(ra) else []
            rb_i = rb[i] if i < len(rb) else []
            for j in range(max(len(ra_i), len(rb_i))):
                va = ra_i[j] if j < len(ra_i) else None
                vb = rb_i[j] if j < len(rb_i) else None
                if isinstance(va, str):
                    va = va.strip()
                if isinstance(vb, str):
                    vb = vb.strip()
                n += 1
                if va != vb:
                    diffs.append((i + 1, j + 1, va, vb))
        chk(not diffs, "逐格比对 %d 个单元格，差异 %d 个" % (n, len(diffs)))
        for r, c, va, vb in diffs[:8]:
            print("       %s%d  源码版=%r  exe=%r" % (L(c), r, va, vb))
        return b
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def check_structure(ws):
    print("\n【6】结果表结构自检")
    chk(len(ws.merged_cells.ranges) == 0,
        "合并单元格 = %d（应为 0）" % len(ws.merged_cells.ranges))

    marks, bad = {}, 0
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=MARK_COL).value
        marks[v] = marks.get(v, 0) + 1
        if v not in ("标准", "替代"):
            bad += 1
    print("       标记分布: %s" % marks)
    n_std, n_alt = marks.get("标准", 0), marks.get("替代", 0)
    chk(bad == 0, "标记列取值只有「标准/替代」（异常 %d 个）" % bad)
    chk(n_std + n_alt == ws.max_row - 1,
        "标准 %d + 替代 %d = %d = 数据行数" % (n_std, n_alt, ws.max_row - 1))

    # 每一行「标准」后面紧跟的必须全是「替代」（组内连续）
    seq = [ws.cell(row=r, column=MARK_COL).value for r in range(2, ws.max_row + 1)]
    ok = True
    i = 0
    n_alt_follow = 0
    while i < len(seq):
        if seq[i] == "标准":
            j = i + 1
            while j < len(seq) and seq[j] == "替代":
                j += 1
            n_alt_follow += (j - i - 1)
            i = j
        else:
            ok = False
            break
    chk(ok, "每个标准行后面紧跟连续替代行，无游离替代行")
    chk(n_alt_follow == n_alt, "替代行都与某个标准行同组（%d/%d）" % (n_alt_follow, n_alt))

    # 默认口径：末两列应全空
    n_price = sum(1 for r in range(2, ws.max_row + 1)
                  if ws.cell(row=r, column=PRICE_COL).value is not None
                  or ws.cell(row=r, column=AMOUNT_COL).value is not None)
    chk(n_price == 0, "默认口径下「含税单价/价税合计」全空（非空 %d 个）" % n_price)

    # 表头
    hdr = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    print("       表头: %s" % " | ".join(str(h) for h in hdr if h))
    chk(ws.max_column == 21, "21 列（实际 %d）" % ws.max_column)
    chk(hdr[19] == "含税单价" and hdr[20] == "价税合计",
        "末两列表头 = 含税单价 / 价税合计（实际 %r / %r）" % (hdr[19], hdr[20]))
    chk(hdr[16] not in (None, ""), "标记列表头非空（当前 = %r）" % hdr[16])

    # 序号连续
    nums = [ws.cell(row=r, column=1).value for r in range(2, ws.max_row + 1)]
    chk(nums == list(range(1, ws.max_row)), "序号 1..%d 连续" % (ws.max_row - 1))


def check_gold(got, gold):
    print("\n【附】与磁盘上「金标文件」比对（仅信息展示）")
    if not os.path.isfile(gold):
        info("金标文件不存在，跳过")
        return
    t_src = os.path.getmtime(DEFAULT_SRC)
    t_gold = os.path.getmtime(gold)
    info("源 BOM mtime = %s" % datetime.datetime.fromtimestamp(t_src))
    info("金标文件 mtime = %s" % datetime.datetime.fromtimestamp(t_gold))
    if t_src > t_gold:
        info("★ 源 BOM 比金标文件新 %.0f 分钟 -> 金标已过期，差异不算失败"
             % ((t_src - t_gold) / 60))
    b = openpyxl.load_workbook(gold)[SHEET]
    # ⚠️ 先取尺寸：下面循环里访问越界单元格会把 max_row 撑大，后取就失真了
    g_rows, g_cols = b.max_row, b.max_column
    o_rows, o_cols = got.max_row, got.max_column
    n, d = 0, 0
    for r in range(1, max(o_rows, g_rows) + 1):
        for c in range(1, max(o_cols, g_cols) + 1):
            va, vb = got.cell(row=r, column=c).value, b.cell(row=r, column=c).value
            if isinstance(va, str):
                va = va.strip()
            if isinstance(vb, str):
                vb = vb.strip()
            n += 1
            if va != vb:
                d += 1
    info("与金标比对 %d 格，差异 %d 个（过期金标，仅供参考）" % (n, d))
    info("金标尺寸 %dx%d，本次 %dx%d" % (g_rows, g_cols, o_rows, o_cols))


def main():
    exe = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_EXE
    src = sys.argv[2] if len(sys.argv) > 2 else DEFAULT_SRC
    print("=" * 78)
    print("exe : %s" % exe)
    print("源  : %s" % src)
    print("=" * 78)
    if not chk(os.path.isfile(exe), "exe 存在（%.1f MB）"
               % (os.path.getsize(exe) / 1048576 if os.path.isfile(exe) else 0)):
        return 1
    if not chk(os.path.isfile(src), "源 BOM 存在"):
        return 1

    check_resource_icon(exe)
    check_archive(exe)
    check_selftest(exe)
    ws = check_equivalence(exe, src)
    if ws:
        check_structure(ws)
        check_gold(ws, GOLD)

    print("\n" + "=" * 78)
    print("通过 %d 项，失败 %d 项" % (len(PASS), len(FAIL)))
    for m in FAIL:
        print("  !! %s" % m)
    print("=" * 78)
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
