# -*- coding: utf-8 -*-
"""读 .lnk 里的目标路径（不用 COM，直接扫 UTF-16LE / ANSI 串）+ 列出现有 exe。"""
import glob
import os


def runs(d, minlen=3):
    out, cur, i = [], b"", 0
    while i < len(d) - 1:
        if d[i + 1] == 0 and (32 <= d[i] <= 126 or d[i] >= 0x80):
            cur += d[i:i + 2]
            i += 2
        else:
            if len(cur) >= minlen * 2:
                out.append(cur.decode("utf-16le", "ignore"))
            cur = b""
            i += 1
    if len(cur) >= minlen * 2:
        out.append(cur.decode("utf-16le", "ignore"))
    # ANSI 串也扫一遍
    import re
    for m in re.finditer(rb"[\x20-\x7e]{6,}", d):
        out.append(m.group().decode("latin1"))
    return out


KEYS = (".exe", ".py", ".vbs", ".bat", ".cmd", "python", "核算", "calculator", "工作", "dist")

print("=" * 90)
print("桌面与开始菜单里的快捷方式")
print("=" * 90)
for f in sorted(glob.glob(r"C:\Users\LENOVO\Desktop\*.lnk")) + \
         sorted(glob.glob(r"C:\Users\LENOVO\AppData\Roaming\Microsoft\Windows\Start Menu\**\*.lnk", recursive=True)):
    name = os.path.basename(f)
    if "核算" not in name and "研发" not in name:
        continue
    print(f"\n== {name}")
    seen = set()
    for s in runs(open(f, "rb").read()):
        s = s.strip("\x00").strip()
        if not s or s in seen or len(s) > 200:
            continue
        if any(k in s for k in KEYS):
            seen.add(s)
            print("   ", s)

print()
print("=" * 90)
print("现有的 exe")
print("=" * 90)
n = 0
for p in glob.glob(r"D:\calculator_python\**\dist\*.exe", recursive=True):
    n += 1
    mt = __import__("datetime").datetime.fromtimestamp(os.path.getmtime(p)).strftime("%Y-%m-%d %H:%M")
    print(f"{os.path.getsize(p):>12,}  {mt}  {p}")
if not n:
    print("   （dist 下没有 exe）")
