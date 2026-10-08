# -*- coding: utf-8 -*-
"""扫描 D:\\calculator_python\\研发工具箱\\，生成 _索引.md 与 _MANIFEST.csv。

自动采集（不靠手抄）：
  · 每个版本文件夹的源码文件名 / 行数 / 字节 / 文件内自报 APP_VERSION
  · 内嵌成本核算：_EMBED_SRC['cost'] 的**标签名** 与 **实际内容指纹**（是否对得上）
  · exe 清单与体积
  · 文件数 / 总体积
"""
import ast
import base64
import hashlib
import io
import json
import os
import re
import zlib

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BOM = r'D:\calculator_python\BOM成本核算'
PPJ = r'D:\calculator_python\pythonProject1'

# 已知 account_* 源码的内容指纹（用于判定「内嵌的到底是哪一版」）
KNOWN_ACCOUNT = {}
for d in (PPJ, BOM):
    for r, ds, fs in os.walk(d):
        ds[:] = [x for x in ds if not x.startswith(('.', '_')) and x != 'build']
        for f in fs:
            if f.startswith('account_v') and f.endswith('.py'):
                p = os.path.join(r, f)
                try:
                    b = open(p, 'rb').read().replace(b'\r\n', b'\n')
                except Exception:
                    continue
                KNOWN_ACCOUNT.setdefault(hashlib.md5(b).hexdigest(), f)

FOLDER_NOTE = {
    '_原型_gemini版v1': '另一条思路的原型（`111.py`），未继续演进',
    '_副本_与v1.5同源的pythonProject1副本': '与 `v1.5` 逐字节相同，仅留证',
    'v3.0': '架构另起分支，**已废弃**（09-15 之后无后续）',
}

ORDER_HINT = ['v1.4', 'v1.5', 'v1.6', 'v1.7', 'v1.8', 'v1.9', 'v2.0', 'v2.1',
              'v2.3', 'v2.3.5', 'v2.3.6', 'v3.0',
              '_原型_gemini版v1', '_副本_与v1.5同源的pythonProject1副本']


def read_lf(p):
    with io.open(p, 'r', encoding='utf-8', errors='replace') as f:
        return f.read().replace('\r\n', '\n')


def probe_source(p):
    """返回 (行数, 字节, APP_VERSION, 内嵌cost标签, 内嵌cost实际指纹/行数)"""
    raw = open(p, 'rb').read()
    txt = raw.decode('utf-8', 'replace')
    lines = txt.count('\n') + 1
    m = re.search(r"APP_VERSION\s*=\s*'([^']+)'", txt)
    appver = m.group(1) if m else '—'
    label = actual = '—'
    if '_EMBED_SRC' in txt:
        try:
            tree = ast.parse(txt)
            emb = None
            for n in ast.walk(tree):
                if isinstance(n, ast.Assign):
                    for t in n.targets:
                        if isinstance(t, ast.Name) and t.id == '_EMBED_SRC':
                            emb = ast.literal_eval(n.value)
            if emb and 'cost' in emb:
                label = emb['cost'][0]
                d = zlib.decompress(base64.b64decode(emb['cost'][1])).replace(b'\r\n', b'\n')
                actual = KNOWN_ACCOUNT.get(hashlib.md5(d).hexdigest(),
                                           '?（未匹配到已归档的 account_*，%d 行）' % (d.count(b'\n') + 1))
        except Exception as e:
            label = actual = '（解析失败 %s）' % e
    return lines, len(raw), appver, label, actual


def scan():
    rows = []
    for name in sorted(os.listdir(ROOT)):
        p = os.path.join(ROOT, name)
        if not os.path.isdir(p) or name.startswith('_归档脚本'):
            continue
        n_files = 0
        n_bytes = 0
        srcs = []
        exes = []
        for r, ds, fs in os.walk(p):
            ds[:] = [x for x in ds if x not in ('build', '__pycache__', '.idea')]
            for f in fs:
                fp = os.path.join(r, f)
                sz = os.path.getsize(fp)
                n_files += 1
                n_bytes += sz
                rel = os.path.relpath(fp, p).replace(os.sep, '/')
                if f.lower().endswith('.py') and f.startswith('研发工具箱') or f == '111.py':
                    srcs.append(rel)
                if f.lower().endswith('.exe'):
                    exes.append((rel, sz))
        rows.append({'name': name, 'files': n_files, 'bytes': n_bytes,
                     'srcs': srcs, 'exes': exes})
    order = {k: i for i, k in enumerate(ORDER_HINT)}
    rows.sort(key=lambda r: (order.get(r['name'], 99), r['name']))
    return rows


def fmt(b):
    return '%.1f MB' % (b / 1048576.0) if b >= 1048576 else '%.0f KB' % (b / 1024.0)


def main():
    rows = scan()
    main_rows = [r for r in rows if not r['name'].startswith('_')]
    aux_rows = [r for r in rows if r['name'].startswith('_')]

    # 每个版本的主源码探测
    for r in rows:
        r['probe'] = {}
        for s in r['srcs']:
            fp = os.path.join(ROOT, r['name'], s.replace('/', os.sep))
            try:
                r['probe'][s] = probe_source(fp)
            except Exception as e:
                r['probe'][s] = (0, 0, 'ERR', '—', str(e))

    tot_f = sum(r['files'] for r in rows)
    tot_b = sum(r['bytes'] for r in rows)
    n_exe = sum(len(r['exes']) for r in rows)
    exe_b = sum(s for r in rows for _, s in r['exes'])

    L = []
    A = L.append
    A('# 研发工具箱 —— 版本归档索引')
    A('')
    A('> 归档目录：`D:\\calculator_python\\研发工具箱`')
    A('> 来源目录：`C:\\Users\\LENOVO\\WorkBuddy\\2026-09-11-15-51-32\\versions\\`'
      '（源目录**未做任何改动**）')
    A('> 归档方式：**副本复制**，文件夹名 = 工具箱**外壳版本号**')
    A('> 生成时间：2026-09-28　｜　配套清单：`_MANIFEST.csv`'
      '（逐文件 目标相对路径 / 字节 / MD5）')
    A('> 姊妹归档：`D:\\calculator_python\\BOM成本核算`'
      '（成本核算源码线 + 索引 `_INDEX.md`）；速查见 `pythonProject1\\_版本地图.md`')
    A('')
    A('---')
    A('')
    A('## 〇、一句话')
    A('')
    A('研发工具箱是**把 3 个工具（BOM 二供识别 / BOM 成本核算 / 研发订单清洗）'
      '打包进 1 个程序**的外壳，内嵌工具源码。')
    A('本目录收纳其全部 **%d 个版本文件夹 / %d 个文件 / %s**，'
      '其中 **%d 个 exe（合计 %s）**。' % (len(rows), tot_f, fmt(tot_b), n_exe, fmt(exe_b)))
    A('')
    A('> ★ **两个版本号不要混**：')
    A('> · 外壳号 = `研发工具箱 vX.Y.Z`（见本目录文件夹名）')
    A('> · 内嵌号 = `account_vA.B.C`（外壳里装的那份成本核算，见 §四）')
    A('> 外壳号只 +0.0.1，内嵌工具可能跨代 —— **看外壳号判断内嵌工具新旧会误判**。')
    A('')
    A('---')
    A('')
    A('## 一、归档约定')
    A('')
    A('| 项 | 说明 |')
    A('|---|---|')
    A('| 文件夹命名 | 直接用工具箱**外壳版本号**（`v1.4` ~ `v2.3.6`）|')
    A('| 每个文件夹装什么 | 该版本的**源码** + **exe**（如有）+ spec + 启动 bat + '
      '版本说明 + 自检报告/截图 + 该版本工作目录里的其它产物 |')
    A('| `_` 前缀目录 | 非版本区：原型、副本 |')
    A('| **已排除** | `build\\`（PyInstaller 中间件）、`__pycache__\\`、`.idea\\`'
      ' —— 均可重新生成 |')
    A('| exe | **有就收**；**旧版本没打包的保持原状不补**，'
      '最新版 v2.3.6 本次已补打包（见 §三）|')
    A('| 源目录 | 未删除、未移动、未修改任何文件 |')
    A('')

    # ---------------------------------------------------------------- 版本总表
    A('## 二、版本总表')
    A('')
    A('| 文件夹 | 自称版本 | 源码 | 行数 | 源码字节 | 内嵌成本核算 | 内嵌实际 | exe | 文件数 | 体积 |')
    A('|---|---|---|---:|---:|---|---|---|---:|---:|')
    for r in rows:
        dump = [k for k in r['probe'] if k.endswith(('.py',)) and '研发工具箱' in k]
        if not dump:
            dump = list(r['probe'].keys())
        if dump:
            k = sorted(dump)[-1]
            lines, sz, appver, label, actual = r['probe'][k]
            src = k
        else:
            lines = sz = 0
            appver = label = actual = '—'
            src = '—'
        cnt_exe = len(r['exes'])
        exe_txt = ('%d 个（%s）' % (cnt_exe, fmt(sum(s for _, s in r['exes'])))
                   if cnt_exe else '**无**')
        A('| `%s`%s | %s | `%s` | %d | %s | %s | %s | %s | %d | %s |'
          % (r['name'],
             ('　' + FOLDER_NOTE[r['name']]) if r['name'] in FOLDER_NOTE else '',
             ('`%s`' % appver) if appver != '—' else '—（无 APP_VERSION）',
             src, lines, fmt(sz), ('`%s`' % label) if label != '—' else '—',
             ('`%s`' % actual) if actual != '—' else '—',
             exe_txt, r['files'], fmt(r['bytes'])))
    A('')
    A('> 源码列给的是该文件夹里**主程序**（`研发工具箱vX.Y.py`）；v1.4 的文件名是'
      ' `研发工具箱.py`（无后缀版本号）。')
    A('> 行数/字节按文件实际内容统计（CRLF 计入）。')
    A('')

    # ---------------------------------------------------------------- exe
    A('## 三、安装包（exe）清单')
    A('')
    A('| 所在文件夹 | exe | 体积 | 说明 |')
    A('|---|---|---:|---|')
    for r in rows:
        for rel, sz in sorted(r['exes']):
            base = os.path.basename(rel)
            d = os.path.dirname(rel)
            stem = os.path.splitext(base)[0]
            # onedir 的特征：exe 所在文件夹名 == exe 主名（PyInstaller onedir 的固定布局）
            is_onedir = (d and os.path.basename(d) == stem)
            if is_onedir:
                note = 'PyInstaller **onedir** 产物（同目录另有 1600+ 个依赖文件，非单文件）'
            elif '/研发工具箱/' in '/' + rel:
                note = 'PyInstaller **onedir** 产物'
            else:
                note = 'PyInstaller **onefile** 单文件（可直接拷走）'
            A('| `%s`%s | `%s` | %s | %s |'
              % (r['name'], ('　`%s`' % d) if d else '', base, fmt(sz), note))
    A('')
    A('> 共 **%d 个 exe / %s**。' % (n_exe, fmt(exe_b)))
    A('> **v2.3.6（最新版）的 exe 见 `v2.3.6\\研发工具箱 v2.3.6.exe`**，'
      '由 `v2.3.6\\研发工具箱.spec` 打包（`pyinstaller 研发工具箱.spec`）。')
    A('')

    # ---------------------------------------------------------------- 内嵌对照
    A('## 四、外壳号 ↔ 内嵌成本核算号 对照')
    A('')
    A('| 外壳版本 | 内嵌 cost 标签 | 内嵌 cost 实际内容 | 一致？ |')
    A('|---|---|---|---|')
    for r in rows:
        ks = [k for k in r['probe'] if '_EMBED_SRC' in open(
            os.path.join(ROOT, r['name'], k.replace('/', os.sep)),
            'rb').read().decode('utf-8', 'replace')] if r['probe'] else []
        k = sorted(ks)[-1] if ks else None
        if not k:
            A('| `%s` | —（无内嵌，靠外部 `.py`）| — | — |' % r['name'])
            continue
        lines, sz, appver, label, actual = r['probe'][k]
        ok = ('**是**' if label == actual else '**否 —— 标签滞后**')
        A('| `%s` | `%s` | `%s` | %s |' % (r['name'], label, actual, ok))
    A('')
    A('> ★ **v2.3.5 的 `cost` 标签写着 `account_v2.8.3.py`，实际内嵌的却是 '
      '`account_v2.8.5.py`** —— `switch_to_285.py` 换了源码却忘了改标签。'
      '标签只在界面上显示「资源目录」，不影响加载，但排查时极易看错。')
    A('> 该标签在 **v2.3.6** 才被一并修正为 `account_v2.9.1.py`。')
    A('')

    # ---------------------------------------------------------------- 目录树
    A('## 五、目录结构')
    A('')
    A('```')
    A('D:\\calculator_python\\')
    A('├─ pythonProject1\\              ← PyCharm 项目根（源码主战场）')
    A('│  ├─ account_v1.1.py … account_v2.9.1.py      （成本核算源码线，见姊妹归档）')
    A('│  ├─ 研发工具箱v1_5.py                        （v1.5 的副本，见 _副本_… 目录）')
    A('│  └─ _版本地图.md                              （全局速查：5 条源码线 + 能力矩阵）')
    A('├─ BOM成本核算\\                  ← 姊妹归档（成本核算源码线，35 个版本文件夹）')
    A('│  ├─ _INDEX.md')
    A('│  └─ v1.1\\ … v2.9.1\\ v3.1\\')
    A('└─ 研发工具箱\\                   ← **本目录**（工具箱线）')
    for r in rows:
        mark = '★' if r['name'] == 'v2.3.6' else ' '
        A('   ├─ %-34s %s %s' % (r['name'] + '\\', mark,
                                '（%d 文件 / %s）' % (r['files'], fmt(r['bytes']))))
    A('   ├─ _索引.md                    ← 本文件')
    A('   ├─ _MANIFEST.csv               ← 逐文件清单（含 MD5）')
    A('   └─ _归档脚本\\                  ← 归档与索引生成脚本（可复现）')
    A('```')
    A('')

    # ---------------------------------------------------------------- 坑
    A('## 六、看版本号之前，先看这四条')
    A('')
    A('1. **外壳号 ≠ 内嵌号**，且外壳只 +0.0.1 时内嵌可能跨代'
      '（v2.3.5 内嵌 v2.8.5 → v2.3.6 内嵌 v2.9.1）。见 §四。')
    A('2. **文件名可能不可信**：`v2.3\\研发工具箱v2.3.py` 文件名写 v2.3，'
      '但文件内 `APP_VERSION = \'v2.2\'` —— 与 `_原型_gemini版v1\\111.py` 同号，'
      '说明它是从原型基础上改的、忘了改版本号。')
    A('3. **v3.0 不是最新版**：`v3.0` 是 09-15 另起架构的**已废弃**分支；'
      '真正最新的是 09-28 的 `v2.3.6`。**版本号大小 ≠ 新旧**。')
    A('4. **标签不一定是内容**：v2.3.5 的 `cost` 标签是 v2.8.3、内容是 v2.8.5（§四）。')
    A('')
    A('另有两条与成本核算侧共通的坑（源文件内无版本号、归档缺口），'
      '见 `_版本地图.md` §7 与 `BOM成本核算\\_INDEX.md` §五。')
    A('')

    # ---------------------------------------------------------------- 脚本
    A('## 七、可复现')
    A('')
    A('| 脚本 | 作用 |')
    A('|---|---|')
    A('| `_归档脚本\\build_archive.py` | 从源目录重新生成本归档（纯复制，可安全重跑；'
      '已存在的目标文件会跳过）|')
    A('| `_归档脚本\\gen_index.py` | 重新扫描本目录，生成 `_索引.md` 与 `_MANIFEST.csv` |')
    A('')
    A('> 排除规则写在 `build_archive.py` 的 `EXCLUDE_DIRS`；'
      '源路径映射写在 `DIR_MAP` / `V235_FILES` / `V235_DIRS` / `V236_FILES`。')
    A('')

    out = os.path.join(ROOT, '_索引.md')
    with io.open(out, 'w', encoding='utf-8', newline='') as f:
        f.write('\n'.join(L) + '\n')
    print('已写出 %s（%d 行 / %d 字节）' % (out, len(L), len('\n'.join(L).encode('utf-8'))))

    # ---------------------------------------------------------------- manifest 重生成
    man = []
    for r in rows:
        for r2, ds, fs in os.walk(os.path.join(ROOT, r['name'])):
            ds[:] = [x for x in ds if x not in ('build', '__pycache__', '.idea')]
            for f in fs:
                fp = os.path.join(r2, f)
                rel = os.path.relpath(fp, ROOT).replace(os.sep, '/')
                h = hashlib.md5(open(fp, 'rb').read()).hexdigest()
                man.append((rel, os.path.getsize(fp), h))
    mpath = os.path.join(ROOT, '_MANIFEST.csv')
    with io.open(mpath, 'w', encoding='utf-8-sig', newline='') as f:
        f.write('目标相对路径,字节,MD5\n')
        for rel, sz, h in sorted(man):
            f.write('%s,%d,%s\n' % (rel, sz, h))
    print('已写出 %s（%d 条）' % (mpath, len(man)))
    print('总计 %d 个文件夹 / %d 个文件 / %s；exe %d 个 / %s'
          % (len(rows), tot_f, fmt(tot_b), n_exe, fmt(exe_b)))


if __name__ == '__main__':
    main()
