# -*- coding: utf-8 -*-
"""探针：把 研发工具箱v2.3.6.py 里内嵌的 cost 源码解出来，
   与磁盘上的 D:\\calculator_python\\pythonProject1\\account_v2.9.1.py
   做「多口径」逐字符比对，定位 False 的真正来源。

   口径设计：
     raw        —— 原样（都不做任何归一）
     lf         —— 两侧都把 CRLF 归一成 LF
     lf_rstrip  —— lf 之后再 rstrip 右侧空白（每行 rstrip 尾空白）
     lf_stripnl —— lf 之后再统一去掉开头/结尾换行
"""
import ast
import base64
import io
import os
import sys
import zlib

TOOLBOX = r"C:\Users\LENOVO\WorkBuddy\2026-09-11-15-51-32\versions\deepseekv2\研发工具箱v2.3.6.py"
DISK = r"D:\calculator_python\pythonProject1\account_v2.9.1.py"
ARCHIVE = r"D:\calculator_python\BOM成本核算\v2.9.1\研发工具箱v2.3.6.py"


def read_text(p):
    with open(p, "rb") as f:
        raw = f.read()
    return raw


def extract_embed_cost(path):
    """从工具箱源码里取 _EMBED_SRC['cost'] 解压结果（bytes）"""
    raw = read_text(path)
    text = raw.decode("utf-8", errors="replace")
    tree = ast.parse(text)
    for node in ast.walk(tree):
        if isinstance(node, ast.Assign):
            for t in node.targets:
                if isinstance(t, ast.Name) and t.id == "_EMBED_SRC":
                    d = ast.literal_eval(node.value)
                    label, b64 = d["cost"]
                    return label, zlib.decompress(base64.b64decode(b64))
    return None, None


def norm_variants(b: bytes):
    lf = b.replace(b"\r\n", b"\n")
    lines = lf.split(b"\n")
    lf_rstrip = b"\n".join(ln.rstrip() for ln in lines)
    lf_stripnl = lf.strip(b"\n")
    return {
        "raw": b,
        "lf": lf,
        "lf_rstrip": lf_rstrip,
        "lf_stripnl": lf_stripnl,
    }


def first_diff(a, b, name_a="embed", name_b="disk"):
    n = min(len(a), len(b))
    for i in range(n):
        if a[i] != b[i]:
            la = a.rfind(b"\n", 0, i) + 1
            lb = b.rfind(b"\n", 0, i) + 1
            line_no = a.count(b"\n", 0, i) + 1
            return (i, line_no,
                    a[la:a.find(b"\n", i)] if a.find(b"\n", i) >= 0 else a[la:],
                    b[lb:b.find(b"\n", i)] if b.find(b"\n", i) >= 0 else b[lb:])
    if len(a) != len(b):
        return (n, a.count(b"\n", 0, n) + 1,
                ("<LEN-DIFF embed=%d disk=%d>" % (len(a), len(b))).encode(), b"")
    return None


def show_diff_lines(a, b, limit=8):
    """逐行 diff（LF 归一后），打印前 limit 处差异行"""
    la = a.split(b"\n")
    lb = b.split(b"\n")
    out = []
    for i in range(max(len(la), len(lb))):
        x = la[i] if i < len(la) else "<缺失>".encode()
        y = lb[i] if i < len(lb) else "<缺失>".encode()
        if x != y:
            out.append((i + 1, x, y))
            if len(out) >= limit:
                break
    return out


def main():
    print("=" * 78)
    print("内嵌 cost 源码  vs  磁盘 account_v2.9.1.py  —— 多口径比对")
    print("=" * 78)

    disk_raw = read_text(DISK)
    print("\n[磁盘] %s" % DISK)
    print("  字节 = %d  CRLF = %d  孤立LF = %d"
          % (len(disk_raw), disk_raw.count(b"\r\n"), disk_raw.count(b"\n") - disk_raw.count(b"\r\n")))

    for tag, p in (("工作副本", TOOLBOX), ("归档副本", ARCHIVE)):
        if not os.path.exists(p):
            print("\n[%s] 不存在：%s" % (tag, p))
            continue
        label, embed_raw = extract_embed_cost(p)
        print("\n[%s] %s" % (tag, p))
        print("  cost 标签 = %s" % label)
        print("  字节 = %d  CRLF = %d  孤立LF = %d"
              % (len(embed_raw), embed_raw.count(b"\r\n"), embed_raw.count(b"\n") - embed_raw.count(b"\r\n")))

        dv = norm_variants(disk_raw)
        ev = norm_variants(embed_raw)
        print("  --- 口径结果 ---")
        for k in ("raw", "lf", "lf_rstrip", "lf_stripnl"):
            same = (dv[k] == ev[k])
            print("    %-11s : %s   (disk=%d / embed=%d)"
                  % (k, "一致" if same else "不一致", len(dv[k]), len(ev[k])))

        # 用最严格已通过的口径定位首个差异
        d = first_diff(ev["lf_rstrip"], dv["lf_rstrip"])
        if d is None:
            print("  --- lf_rstrip 口径下完全相同，无差异 ---")
        else:
            off, line_no, le, ld = d
            print("  --- lf_rstrip 口径首个差异 @ offset %d (第 %d 行) ---" % (off, line_no))
            print("      embed: %r" % le[:200])
            print("      disk : %r" % ld[:200])
            print("  --- 逐行差异（前 8 处）---")
            for ln, x, y in show_diff_lines(ev["lf_rstrip"], dv["lf_rstrip"]):
                print("    L%-6d embed: %r" % (ln, x[:160]))
                print("           disk : %r" % (y[:160]))


if __name__ == "__main__":
    main()
