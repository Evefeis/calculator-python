# -*- coding: utf-8 -*-
"""收尾同步：交付说明数字对齐最新证据 + 归档索引 + _MANIFEST.csv"""
import hashlib
import os
import sys

ARC = r"D:\calculator_python\BOM成本核算"
V = os.path.join(ARC, "v2.9.0")
DOC = os.path.join(V, "交付说明.md")
IX = os.path.join(ARC, "_INDEX.md")
MF = os.path.join(ARC, "_MANIFEST.csv")
SRC = r"D:\calculator_python\pythonProject1\account_v2.9.0.py"


def read_norm(path):
    raw = open(path, "rb").read()
    return raw, raw.decode("utf-8-sig").replace("\r\n", "\n")


def write_back(path, text, crlf, bom):
    out = text.replace("\n", "\r\n") if crlf else text
    data = out.encode("utf-8")
    if bom:
        data = b"\xef\xbb\xbf" + data
    open(path, "wb").write(data)


def apply(text, edits, tag):
    bad = 0
    for old, new in edits:
        c = text.count(old)
        if c != 1:
            print("  ✗ [%s] 命中 %d 次：%s" % (tag, c, old.split("\n")[0][:66]))
            bad += 1
            continue
        text = text.replace(old, new, 1)
    return text, bad


# ============ 1) 交付说明：数字对齐最新一轮证据 ============
raw_doc, doc = read_norm(DOC)
d_crlf = b"\r\n" in raw_doc
d_bom = raw_doc[:3] == b"\xef\xbb\xbf"

E = []
E.append(("| 完整界面出现 | 改前中位数 **1760 ms** | 且窗口**始终没回到中间**（Tk 的定位请求在「已映射」的窗上没生效） |",
          "| 完整界面出现 | 改前中位数 **1615 ms**（另一次实测 1760 ms） | 且窗口**始终没回到中间**（Tk 的定位请求在「已映射」的窗上没生效） |"))

E.append(("""| 轮次 | 组 | 空窗出现 | 完整界面出现 | 首次矩形 | 居中 |
|---|---|---|---|---|---|
| 1 | 改前 | 852 ms | 1812 ms | 228,228 | 否 |
| 2 | 改前 | 814 ms | 1653 ms | 38,38 | 否 |
| 3 | 改前 | 947 ms | 1760 ms | 114,114 | 否 |
| 1 | 改后 | **无** | 1272 ms | 640,200 | **是** |
| 2 | 改后 | **无** | 1406 ms | 640,200 | **是** |
| 3 | 改后 | **无** | 1370 ms | 640,200 | **是** |""",
          """| 轮次 | 组 | 空窗出现 | 完整界面出现 | 首次矩形 | 居中 |
|---|---|---|---|---|---|
| 1 | 改前 | 807 ms | 1574 ms | 190,190 | 否 |
| 2 | 改前 | 821 ms | 1615 ms | 304,304 | 否 |
| 3 | 改前 | 896 ms | 1774 ms | 114,114 | 否 |
| 1 | 改后 | **无** | 1283 ms | 640,200 | **是** |
| 2 | 改后 | **无** | 1396 ms | 640,200 | **是** |
| 3 | 改后 | **无** | 1331 ms | 640,200 | **是** |"""))

E.append(("""> 改前：空窗 852 ms 冒出（位置每次不同、都不居中），完整界面 1760 ms 才出来，
> 中间约 0.9 s 空窗冻着 —— 与用户描述完全一致。
> 改后：**空窗彻底消失**；完整界面 **1370 ms** 一次性出现（**提前 390 ms / 22%**），
> 位置三次都是 **640,200**（工作区正中）。""",
          """> 改前：空窗 821 ms 冒出（位置每次不同、都不居中），完整界面 **1615 ms** 才出来，
> 中间 **794 ms** 空窗冻着 —— 与用户描述完全一致（空窗期矩形 190/304/114，全是 Windows 默认层叠位）。
> 改后：**空窗彻底消失**；完整界面 **1331 ms** 一次性出现（**提前 284 ms / 18%**），
> 位置三次都是 **640,200**（工作区正中）。
> 两次独立的 3 轮实测：改后完整界面 1331 / 1370 ms，改前 1615 / 1760 ms —— 机器负载不同会有
> 约 10% 抖动，但「空窗消失 + 位置恒定居中 + 提前 0.28~0.39 s」这三条结论每次都成立。"""))

E.append(("| 开窗观感（外部抓帧 3 轮） | 空窗 0 次 / 完整界面 1370 ms / 位置 640,200 | **通过 ✓** |",
          "| 开窗观感（外部抓帧 3 轮） | 空窗 0 次 / 完整界面 1331 ms / 位置恒为 640,200 | **通过 ✓** |"))
E.append(("| 一键回归总耗时 | — | 16.7 s，失败 0 |", "| 一键回归总耗时 | — | 16.7 s，失败 0（另一次 17.4 s） |"))

doc, bad = apply(doc, E, "doc")
if bad:
    print("交付说明未写入（有 %d 处未唯一命中）" % bad)
    sys.exit(1)
write_back(DOC, doc, d_crlf, d_bom)
print("交付说明.md 数字已对齐最新证据（%d 处）" % len(E))

# ============ 2) _MANIFEST.csv ============
raw_mf, mf = read_norm(MF)
m_crlf = b"\r\n" in raw_mf
m_bom = raw_mf[:3] == b"\xef\xbb\xbf"
lines = mf.split("\n")

ORDER = [
    ("account_v2.9.0.py", "account_v2.9.0.py"),
    ("交付说明.md", "<workbuddy:v2.9.0>"),
    ("run_all_v2.9.0.py", "<workbuddy:v2.9.0>"),
    ("verify_v290_equivalence.py", "<workbuddy:v2.9.0>"),
    ("test_v290_edge_cases.py", "<workbuddy:v2.9.0>"),
    ("gui_smoke_v2.9.0.py", "<workbuddy:v2.9.0>"),
    ("shot_result_dialog_v290.py", "<workbuddy:v2.9.0>"),
    ("capture_startup_v290.py", "<workbuddy:v2.9.0>"),
    ("compare_startup_v290.py", "<workbuddy:v2.9.0>"),
    ("改前基线_account_v2.9.0_启动修复前.py", "<workbuddy:v2.9.0>"),
    ("启动性能剖析_记录.txt", "<workbuddy:v2.9.0>"),
    ("启动对比_证据.txt", "<workbuddy:v2.9.0>"),
    ("抓帧原始日志_改前改后各3轮.txt", "<workbuddy:v2.9.0>"),
    ("ui_v290_1_ready.png", "<workbuddy:v2.9.0>"),
    ("ui_v290_1_running.png", "<workbuddy:v2.9.0>"),
    ("ui_v290_2_done.png", "<workbuddy:v2.9.0>"),
    ("ui_v290_3_result_dialog.png", "<workbuddy:v2.9.0>"),
    ("开窗对比_改前_空窗卡住.png", "<workbuddy:v2.9.0>"),
    ("开窗对比_改前_界面终于出现但位置偏左上.png", "<workbuddy:v2.9.0>"),
    ("开窗对比_改后_首帧即完整且居中.png", "<workbuddy:v2.9.0>"),
    ("_run_all_out.txt", "<workbuddy:v2.9.0>"),
    ("_shot_out.txt", "<workbuddy:v2.9.0>"),
]

new_rows = []
for name, source in ORDER:
    p = os.path.join(V, name)
    if not os.path.isfile(p):
        print("  ✗ 清单里要登记但文件不存在：", name)
        sys.exit(1)
    b = open(p, "rb").read()
    new_rows.append('"v2.9.0/%s","%s",%d,%s' % (name, source, len(b), hashlib.md5(b).hexdigest()))

idx_start = idx_end = None
for i, l in enumerate(lines):
    if l.startswith('"v2.9.0/'):
        if idx_start is None:
            idx_start = i
        idx_end = i
if idx_start is None:
    print("  ✗ 清单里找不到 v2.9.0 段")
    sys.exit(1)
old_rows = lines[idx_start:idx_end + 1]
old_bytes = sum(int(l.split(",")[2]) for l in old_rows)

lines = lines[:idx_start] + new_rows + lines[idx_end + 1:]
write_back(MF, "\n".join(lines), m_crlf, m_bom)

raw2, mf2 = read_norm(MF)
data = [l for l in mf2.split("\n")[1:] if l.strip()]
tot = sum(int(l.split(",")[2]) for l in data)
n_v290 = sum(1 for l in data if l.startswith('"v2.9.0/'))
new_bytes = sum(int(l.split(",")[2]) for l in new_rows)
print("清单：v2.9.0 %d 条 → %d 条（%.1f KB → %.1f KB）"
      % (len(old_rows), len(new_rows), old_bytes / 1024.0, new_bytes / 1024.0))
print("清单：总登记 %d 条 / %.2f MB" % (len(data), tot / 1024.0 / 1024.0))

# ============ 3) _INDEX.md ============
raw_ix, ix = read_norm(IX)
i_crlf = b"\r\n" in raw_ix
i_bom = raw_ix[:3] == b"\xef\xbb\xbf"

I = []
I.append(("| `v2.9.0` | 三、规则深化期 | 3473 | 151.1 KB | 整包交付：交付说明 · 等价性验证 · 边界用例51 · GUI冒烟37 · 弹窗实拍9 · 一键回归 · 界面截图 · 回归日志 | 1.4 MB |",
          "| `v2.9.0` | 三、规则深化期 | 3629 | 160.7 KB | 整包交付：交付说明 · 等价性验证 · 边界用例63 · GUI冒烟42 · 弹窗实拍9 · 开窗抓帧对比 · 一键回归 · 界面截图 · 回归日志 | 1.1 MB |"))
I.append(("**规模演进**：534 行（v1.1） → 3473 行（v2.9.0），单文件膨胀约 **6.5 倍**；",
          "**规模演进**：534 行（v1.1） → 3629 行（v2.9.0），单文件膨胀约 **6.8 倍**；"))
I.append(("""> 当日追加修正（用户反馈）：结果弹窗由「连弹两次」收敛为「每次只弹一个」，
> 失败详情与「是否立即打开结果保存文件夹？」合并进同一个窗（A~I 共 51 项用例已钉住）。""",
          """> 当日追加修正（用户反馈）：结果弹窗由「连弹两次」收敛为「每次只弹一个」，
> 失败详情与「是否立即打开结果保存文件夹？」合并进同一个窗（A~I 共 51 项用例已钉住）。
> 当日追加修正 2（用户反馈）：**开窗观感**。原来双击后会先冒出一个**空白窗且不在屏幕正中**、
> 卡约 0.8s 再变成完整界面。根因是 `center_window()` 里的 `update_idletasks()` 在建控件之前
> 就触发了绘制，把零控件的空窗按 Windows 默认层叠位（190/304/114）推上了屏幕。
> 现改为「入口先 `withdraw()` → 全部建完 → `reveal_window()` 一次性定位+显示+画首帧」，
> 并把「第一次 emoji 排版」那 ~0.3s 挪到显示之后。实测完整界面 1615 → 1331 ms、空窗 0 次、
> 位置恒为 640,200（工作区正中）。边界用例加 J 组 12 条 + GUI 冒烟加 5 条防回归
> （A~J 共 63 项 / 冒烟 42 项），另有 `capture_startup_v290.py` + `compare_startup_v290.py` 从外部抓帧复现。"""))
I.append(("`_MANIFEST.csv` 记录每个归档文件的**归档路径 / 源路径 / 字节数 / MD5**，共 97 条，可用于逐文件比对。",
          "`_MANIFEST.csv` 记录每个归档文件的**归档路径 / 源路径 / 字节数 / MD5**，共 %d 条，可用于逐文件比对。" % len(data)))
I.append(("归档文件总数 : 97 条（`_MANIFEST.csv` 登记；磁盘上另有未登记的 out_* 回归中间产物与 build/）",
          "归档文件总数 : %d 条（`_MANIFEST.csv` 登记；磁盘上另有未登记的 out_* 回归中间产物与 build/）" % len(data)))
I.append(("归档总体积   : 87.42 MB（登记文件合计）",
          "归档总体积   : %.2f MB（登记文件合计）" % (tot / 1024.0 / 1024.0)))
I.append(("> v2.9.0 贡献 13 条（源码 1 + 文档 1 + 测试/回归 4 + 弹窗实拍 2 + 日志 2 + 界面截图 3）。",
          "> v2.9.0 贡献 %d 条（源码 1 + 文档 1 + 测试与工具 7 + 改前基线 1 + 剖析/证据 3 + 界面截图 4 + 开窗对比图 3 + 日志 2）。" % n_v290))

ix, bad = apply(ix, I, "index")
if bad:
    print("索引未写入（有 %d 处未唯一命中）" % bad)
    sys.exit(1)
write_back(IX, ix, i_crlf, i_bom)
print("_INDEX.md 已同步（%d 处）" % len(I))

# ============ 自检 ============
print()
print("—— 自检 ——")
raw3, mf3 = read_norm(MF)
bad = []
for l in mf3.split("\n"):
    if not l.startswith('"v2.9.0/'):
        continue
    rel = l.split('","')[0].strip('"').replace("/", os.sep)
    n = int(l.split(",")[2])
    md5 = l.split(",")[3]
    fp = os.path.join(ARC, rel)
    b = open(fp, "rb").read()
    if len(b) != n or hashlib.md5(b).hexdigest() != md5:
        bad.append(rel)
print("清单 v2.9.0 逐条校验：", "全部一致 ✓" if not bad else bad)
print("清单 BOM=%s CRLF=%s ｜ 索引 CRLF=%s ｜ 交付说明 CRLF=%s"
      % (m_bom, m_crlf, i_crlf, d_crlf))
ixc = open(IX, encoding="utf-8").read()
for k in ["3629", "边界用例63", "开窗观感", "%d 条" % len(data)]:
    print("  %s 索引含 %s" % ("✓" if k in ixc else "✗", k))
docc = open(DOC, encoding="utf-8").read()
for k in ["1615 ms", "1331 ms", "284 ms", "640,200"]:
    print("  %s 交付说明含 %s" % ("✓" if k in docc else "✗", k))
