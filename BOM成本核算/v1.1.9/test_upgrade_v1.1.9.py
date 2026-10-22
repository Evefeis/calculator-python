# -*- coding: utf-8 -*-
"""v1.1.9 升级等价性：与 v1.1.8 逐格对照，必须 **0 差异**。

v1.1.9 是「纯版本号升级」——「不勾总览不写品类列」与「USD ×1.13」两项改动
已经在 1.1.8 里落地，1.1.9 只是把这两项正式归入本版并接上版本号。
所以这里的判据比 test_summary 更严：同一份输入分别用两版跑一遍，
**每一格（值 / 数字格式 / 底色）、sheet 名单、行列数**都必须完全相同。
勾与不勾「核算总览」两种模式都验（分别覆盖「写品类列 + 总览」和「12 列」两条路径）。

运行：D:\\calculator_python\\pythonProject1\\.venv\\Scripts\\python.exe test_upgrade_v1.1.9.py
"""
import importlib.util
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
V119 = r"D:\calculator_python\pythonProject1\account_v1.1.9.py"
V118 = r"D:\calculator_python\pythonProject1\account_v1.1.8.py"
RAW = r"D:\工作\成本核算-脚本版\原始数据"
TMP = os.path.join(HERE, "_tmp_upgrade")

sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def load_mod(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    m = importlib.util.module_from_spec(spec)
    sys.modules[name] = m
    spec.loader.exec_module(m)
    return m


m9 = load_mod("acct119", V119)
m8 = load_mod("acct118", V118)

fail = []
passed = [0]


def check(cond, msg):
    if cond:
        passed[0] += 1
        print(f"    ✅ {msg}")
    else:
        fail.append(msg)
        print(f"    ❌ {msg}")


def cellsig(c):
    """单元格指纹：值 + 数字格式 + 底色（样式里只比这两项，字体/框线由 openpyxl 保持）。"""
    fill = c.fill
    fg = fill.start_color.rgb if (fill and fill.fill_type) else None
    return (c.value, c.number_format, fg)


def book_grid(path):
    """返回 {sheet 名: [[指纹...] ...]}，按真实数据行裁剪（合计行之后不再多比空行）。"""
    wb = openpyxl.load_workbook(path)
    out = {}
    for sn in wb.sheetnames:
        ws = wb[sn]
        last = m9.sheet_real_last_row(ws) if sn != "总览" else ws.max_row
        rows = [[cellsig(ws.cell(row=r, column=c)) for c in range(1, ws.max_column + 1)]
                for r in range(1, last + 1)]
        out[sn] = rows
    wb.close()
    return out


CASES = [
    ("260908-11FH10050ZA-00001.xlsx", "含 8 行 USD"),
    ("260907-22M7AEUICAA-20013.xlsx", "含 USD + 大量未分类"),
    ("260914-22M1DAFICAA-20001.xlsx", "长表 1456 行"),
    ("260825-11FB20000ZA-20001.xlsx", "829 行 + 多组替代料"),
    ("260901-2PCBA01-20256.xlsx", "PCBA 浅蓝标注"),
    ("260902-11BP48100ZA-20004.xlsx", "普通表"),
    ("260901-2PCBA01-20243.xlsx", "普通表"),
    ("261008-22M5AEU0DAE-00004.xlsx", "旧模板（若不存在跳过）"),
]


def main():
    os.makedirs(TMP, exist_ok=True)
    print("=" * 90)
    print("v1.1.9 ↔ v1.1.8 逐格对照：纯版本号升级，必须 0 差异")
    print("=" * 90)

    tested = 0
    for fname, note in CASES:
        src = os.path.join(RAW, fname)
        if not os.path.isfile(src):
            alt = os.path.join(RAW, "261008-22M5AEU0DAZ-00004.xlsx")
            if "261008" in fname and os.path.isfile(alt):
                src, fname = alt, os.path.basename(alt)
            else:
                print(f"\n[跳过] {fname}（文件不在原始数据目录）")
                continue
        for make_summary in (False, True):
            tag = "勾总览" if make_summary else "不勾总览"
            a = os.path.join(TMP, f"v118_{'S' if make_summary else 'N'}_{fname}")
            b = os.path.join(TMP, f"v119_{'S' if make_summary else 'N'}_{fname}")
            try:
                m8.clean_single_excel(src, a, False, False, make_summary)
                m9.clean_single_excel(src, b, False, False, make_summary)
            except Exception as e:                                    # noqa: BLE001
                check(False, f"{fname} / {tag}: 运行出错 {type(e).__name__}: {str(e)[:70]}")
                continue
            ga, gb = book_grid(a), book_grid(b)
            tested += 1
            if list(ga) != list(gb):
                check(False, f"{fname} / {tag}: sheet 名单不同 {list(ga)} vs {list(gb)}")
                continue

            diffs = []
            for sn in ga:
                ra, rb = ga[sn], gb[sn]
                if len(ra) != len(rb):
                    diffs.append(f"{sn} 行数 {len(ra)} vs {len(rb)}")
                    continue
                for i, (x, y) in enumerate(zip(ra, rb), 1):
                    if len(x) != len(y):
                        diffs.append(f"{sn} 第{i}行列数 {len(x)} vs {len(y)}")
                        break
                    for j, (cx, cy) in enumerate(zip(x, y), 1):
                        if cx != cy:
                            diffs.append(f"{sn} 第{i}行第{j}列 {cx} vs {cy}")
                            break
                    if diffs:
                        break
                if diffs:
                    break
            check(not diffs,
                  f"{fname:<32} / {tag}: 与 v1.1.8 逐格一致"
                  + ("" if not diffs else f" —— {diffs[:2]}"))

    print()
    print("=" * 90)
    print(f"结果: {passed[0]} 项通过 / {len(fail)} 项失败（共对照 {tested} 组，每组 2 版本 × 全表逐格）")
    if fail:
        print("失败项：")
        for x in fail:
            print("   -", x)
    else:
        print("v1.1.9 与 v1.1.8 输出完全等价 —— 本次只有版本号变化")
    return 0 if not fail else 1


if __name__ == "__main__":
    sys.exit(main())
