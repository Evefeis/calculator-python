# -*- coding: utf-8 -*-
"""构建 account_v2.9.2.py = account_v2.9.1.py + v1.1.8 的「USD 行 ×1.3 折算」。

为什么要有这支脚本：
  v2.9.1 与 v1.1.8 是两条独立演进的源码线，手改容易漏、且改动无法复核。
  这里把「改哪几处」显式写成锚点对，全部锚点先在原始快照上断言 count==1，
  再按顺序替换 —— 任何一处对不上就直接退出，不会产出半成品。

★ 已踩过的坑（务必保留这层断言）：
  str.replace 找不到就**静默原样返回**（不报错）。所以：
    · 每个锚点必须先 t.count(old) == 1 再替换；
    · 大块替换会覆盖后面的锚点区域，让后续替换变成 no-op ——
      本次把 USD 折算块插在「备份含税单价」之前，锚点只到
      `orig_price_values[r] = ...` 那一行为止，不与任何后续编辑重叠。

输出：CRLF（源码交付约定）、ast.parse 自检。
"""
import ast
import io
import os
import sys

SRC = r'D:\calculator_python\pythonProject1\account_v2.9.1.py'
DST = r'D:\calculator_python\pythonProject1\account_v2.9.2.py'

NEW_VER = 'v2.9.2'
OLD_VER = 'v2.9.1'


def read_lf(path):
    with io.open(path, encoding='utf-8', newline='') as f:
        return f.read().replace('\r\n', '\n')


# ============================================================ 1. 锚点定义

# ---- A1：模块级常量（紧跟 NO_FILL，与 v1.1.8 的常量位置同性质）
A1_OLD = '''PART_PREFIX_SET = set(CORP_PART_PREFIXES)
PART_CODE_PATTERN = re.compile(r'^[1-5][A-Z]{4}')
NO_FILL = PatternFill(fill_type=None)
'''
A1_NEW = '''PART_PREFIX_SET = set(CORP_PART_PREFIXES)
PART_CODE_PATTERN = re.compile(r'^[1-5][A-Z]{4}')
NO_FILL = PatternFill(fill_type=None)

# ================= 2.1 【v2.9.2 并入自 v1.1.8】USD 折算系数 =================
# 本系数有**两处**用法，口径不同、不要合并：
#   ① BOM 表「币种」列 = USD 的行 —— 那列数值**已经是人民币**（ERP 已折算过），
#      缺的只是税，所以只 ×本系数。见 clean_sheet_system_bom 第 7.5 步。
#   ② 价格参考库里的 USD 价 —— 那是**美元原价**，要先 ×汇率换成人民币，
#      再 ×本系数补税。见 parse_price_with_currency_and_format()。
# 位置：① 的折算在系统 BOM 路径的「取价之前、备份单价之前」执行，必须同时早于
#   · select_retained_row() —— 「按最低价核算」要同口径比价，否则 USD 会假性胜出；
#   · 备份原始含税单价 —— 后面会拿那份备份把价格**还原回去**，
#     折算插在备份之后会被原样冲掉。
# 口径与 v1.1.8 保持一致：系数写死在代码里（不进 cleaner_config.json、不做界面开关）。
USD_TAX_FACTOR = 1.3

# 认作 USD 的币种写法（去空格、转大写后比较；真实数据里只有 CNY / USD 两种）
USD_CURRENCY_ALIASES = ("USD", "US$", "$", "美元")
'''

# ---- A2：docstring 头 + 新增 v2.9.2 段落
A2_OLD = '''# -*- coding: utf-8 -*-
"""BOM 成本核算工作台 v2.9.1

v2.9.1 更新（合并 v1.1.7 的「标准 BOM 分析报表」能力）：'''
A2_NEW = '''# -*- coding: utf-8 -*-
"""BOM 成本核算工作台 v2.9.2

v2.9.2 更新（USD 折算：并入 v1.1.8 + 参考库补税修正）：
  【BOM 表】「币种」列写 USD 的行，含税单价与价税合计都自动 ×1.3。
    · ERP 里 USD 结算的金额是不含税的，乘完才是含税口径 —— 不折算就成了拿一个
      不含税的美元数字去和 CNY 行的含税单价比大小。
    · 折算发生在**取价之前**，所以「按最低价核算」比的是折算后的含税单价，
      USD 行不会因为数字偏小假性胜出。
    · 折算也发生在**备份原始单价之前** —— 勾选「保留所有含税单价」时会备份单价、
      之后据此还原，插在备份之后折算结果会被原样冲掉。
    · 折算后的价税合计仍由原有的「含税单价 × 数量」统一重算，所以含税单价与
      价税合计都**恰好**是原值的 1.3 倍；单价按「原位数 + 1 位」修约
      （十进制下 ×1.3 最多多一位小数，属无损）。
    · 系数据 v1.1.8 写死在代码里（不进 cleaner_config.json、不做界面开关）。
    · 表里没有「币种」列时整段跳过；只作用于**系统 BOM（标准 BOM）路径** ——
      手工 BOM 路径（缩进式原始 BOM）没有「币种」列口径，按 v1.1.8 原样不折算。
  【价格参考库】被识别为 USD 的价（值或单元格数字格式里带 USD / $），改按「×汇率 ×1.3」折算。
    · 参考库是**美元原价**：先 ×汇率（界面上那个「美元汇率(USD/CNY)」，默认 7.20）换成
      人民币，再 ×1.3 补税 —— 两步做完才与 BOM 表「含税单价」同口径，能直接比价。
    · 与 BOM 表口径不同：BOM 表「币种」那列数值本就是人民币、只补税、不再乘汇率。

v2.9.1 更新（合并 v1.1.7 的「标准 BOM 分析报表」能力）：'''

# ---- A3：把折算循环插在「备份含税单价」这段之前（= 取价之前）
#      锚点必须含「★ v1.1.5 移植：备份含税单价（当 keep_all_prices）」这行注释，
#      否则块会插到注释与代码之间，把注释和它标注的代码隔开。
A3_OLD = '''    # ★ v1.1.5 移植：备份含税单价（当 keep_all_prices）
    orig_price_values = {}
    if keep_all_prices:
        for r in range(2, max_row + 1):
            orig_price_values[r] = ws.cell(row=r, column=price_col).value
'''
A3_NEW = '''    # 7.5 【v2.9.2 并入自 v1.1.8】USD 折算：币种 = USD 的行，含税单价与价税合计都 × USD_TAX_FACTOR
    #      插入位置是刻意的（取价之前、备份含税单价之前）：
    #        · 早于取价 —— 「按最低价核算」是拿含税单价横向比价，USD 行是不含税金额，
    #          不先折算就会因为数字偏小假性胜出；先折算才同口径。
    #        · 早于备份 —— 勾选「保留所有含税单价」时会备份原始单价，后面拿它还原含税单价；
    #          插在备份之后，折算结果会被原样冲掉。
    #      这里乘过 1.3 的价税合计只是兜底：后面仍按「含税单价 × 数量」统一重算
    #      （只有数量/单价缺失、重算不了的行才沿用此处乘好的值），所以两种路径下
    #      结果都恰好是原值的 1.3 倍。单价按「原位数 + 1 位」修约（无损，见下）。
    currency_col = None
    for _kw in ["币种", "货币", "币别", "结算币种"]:
        if _kw in header:
            currency_col = header.index(_kw) + 1
            break

    n_usd_rows = 0
    if currency_col is None:
        _log("  · 表里没有「币种」列，跳过 USD 折算")
    else:
        for r in range(2, max_row + 1):
            cur_val = ws.cell(row=r, column=currency_col).value
            cur_str = str(cur_val if cur_val is not None else "").strip().upper()
            if cur_str not in USD_CURRENCY_ALIASES:
                continue
            price_cell = ws.cell(row=r, column=price_col)
            _p = parse_number(price_cell.value)
            if _p is not None:
                # 【小数位】按「原单价位数 + 1」修约：
                #   十进制下 ×1.3 = ×13/10，乘积最多只多出 1 位小数，
                #   所以保留 orig+1 位是**无损**的（结果恰好等于真值），
                #   同时顺手抹掉浮点尾巴（17.65244*1.3 = 22.948171999999997 -> 22.948172）。
                price_cell.value = round_like_price(_p * USD_TAX_FACTOR, price_cell.value,
                                                    decimals_of(price_cell.value) + 1)
            amount_cell = ws.cell(row=r, column=amount_col)
            _a = parse_number(amount_cell.value)
            if _a is not None:
                # 金额的小数位参照**折算后的含税单价**（与后面统一重算同一口径）——
                # 不能拿金额自己当参照：Excel 存下来的金额常带浮点尾巴
                # （如 353.04879999999997），按它取位数会把这个尾巴保留下来。
                amount_cell.value = round_like_price(_a * USD_TAX_FACTOR, price_cell.value)
            n_usd_rows += 1
        _log(f"  · 币种=USD 的 {n_usd_rows} 行已按 ×{USD_TAX_FACTOR} 折算"
             f"（含税单价 + 价税合计，列「{header[currency_col - 1]}」）")

    # ★ v1.1.5 移植：备份含税单价（当 keep_all_prices）
    orig_price_values = {}
    if keep_all_prices:
        for r in range(2, max_row + 1):
            orig_price_values[r] = ws.cell(row=r, column=price_col).value
'''

# ---- A4/A5/A6：版本号三处
A4_OLD = 'self.root.title("派能科技 · BOM 成本核算工作台 (v2.9.1)")'
A4_NEW = 'self.root.title("派能科技 · BOM 成本核算工作台 (v2.9.2)")'

A5_OLD = 'self.log("BOM 成本核算工作台 v2.9.1 启动")'
A5_NEW = 'self.log("BOM 成本核算工作台 v2.9.2 启动")'

A6_OLD = 'tk.Label(top_bar, text="● 企业版 v2.9.1", font=("微软雅黑", 8, "bold"),'
A6_NEW = 'tk.Label(top_bar, text="● 企业版 v2.9.2", font=("微软雅黑", 8, "bold"),'

# ---- A7：选项提示（按最低价那段，与 v1.1.8 的 HELP_LOWEST_TEXT 同位置）
A7_OLD = '''                             "取到替代料时，替代料数量自动对齐同组标准料。")'''
A7_NEW = '''                             "取到替代料时，替代料数量自动对齐同组标准料。\\n"
                             "「币种 = USD」的行会先 ×1.3 折算成含税口径，再参与比价。")'''

# ---- A8：选项提示的 tail 行 —— USD 折算常开，两个分支都带一句
A8_OLD = '''            tail = "被取用行的价税合计 = 数量 × 含税单价（公式）。"'''
A8_NEW = '''            # 【v2.9.2 并入自 v1.1.8】USD 折算常开（界面上没有开关），提示里固定带一句
            usd_note = ("\\n【USD 折算】表里「币种」列写 USD 的行，含税单价与价税合计自动 ×1.3 —— "
                        "ERP 里 USD 金额是不含税口径，乘完才是含税口径；折算发生在取价之前，"
                        "所以「按最低价核算」比的是折算后的含税单价。表里没有「币种」列时不做折算。"
                        "\\n【参考库】库里带 USD / $ 的价按「×美元汇率 ×1.3」折算（先换人民币、再补税）。")
            tail = "被取用行的价税合计 = 数量 × 含税单价（公式）。" + usd_note'''

# ---- A9：价格参考库的 USD 价 —— 由「只 ×汇率」改为「×汇率 ×1.3」
#      与 BOM 表口径不同：BOM 表那列数值已是人民币（只需补税 ×1.3）；
#      参考库是美元原价，汇率与税都要补。判定沿用既有的 is_usd（值/数字格式带 USD 或 $）。
A9_OLD = "            return round(num * usd_rate, 4) if is_usd else round(num, 4)"
A9_NEW = '''            # 【v2.9.2】参考库里的 USD 价：先 ×汇率换成人民币，再 ×USD_TAX_FACTOR 补税。
            #   与 BOM 表口径不同 —— BOM 表「币种」列那列数值已是人民币、只补税；
            #   参考库是美元原价，汇率和税都要补。is_usd 由值/数字格式里的 USD / $ 判定。
            return round(num * usd_rate * USD_TAX_FACTOR, 4) if is_usd else round(num, 4)'''

EDITS = [
    ('A1 常量', A1_OLD, A1_NEW),
    ('A2 docstring', A2_OLD, A2_NEW),
    ('A3 USD 折算块', A3_OLD, A3_NEW),
    ('A4 标题', A4_OLD, A4_NEW),
    ('A5 启动日志', A5_OLD, A5_NEW),
    ('A6 界面标签', A6_OLD, A6_NEW),
    ('A7 提示·最低价', A7_OLD, A7_NEW),
    ('A8 提示·tail', A8_OLD, A8_NEW),
    ('A9 参考库 USD', A9_OLD, A9_NEW),
]


def main():
    if not os.path.isfile(SRC):
        sys.exit('✗ 找不到基座：%s' % SRC)

    src = read_lf(SRC)
    snapshot = src  # 所有锚点都在**原始快照**上校验，避免被前序替换干扰

    print('基座 : %s' % SRC)
    print('       行数 %d / 字节 %d' % (snapshot.count('\n') + 1,
                                       len(snapshot.encode('utf-8'))))
    print()

    # ---- 1. 先在快照上断言每个锚点唯一
    print('── 锚点校验（必须在原始快照上 count == 1）──')
    bad = 0
    for name, old, _new in EDITS:
        n = snapshot.count(old)
        flag = 'OK ' if n == 1 else 'FAIL'
        if n != 1:
            bad += 1
        print('  [%s] %-16s count=%d' % (flag, name, n))
    if bad:
        sys.exit('\n✗ 有 %d 个锚点命中数不为 1，已中止（未写出任何文件）' % bad)

    # ---- 2. 冲突预检：本轮新增标识符不能与既有代码重名
    print()
    print('── 标识符冲突预检 ──')
    for ident in ('USD_TAX_FACTOR', 'USD_CURRENCY_ALIASES', 'currency_col', 'n_usd_rows'):
        n = snapshot.count(ident)
        print('  %-22s 基座中出现 %d 次' % (ident, n))
        if n:
            print('     ↑ 已存在，需人工确认（若是新增常量请改名）')

    # ---- 3. 顺序替换
    print()
    print('── 应用替换 ──')
    t = src
    for name, old, new in EDITS:
        before = t
        t = t.replace(old, new, 1)
        changed = (t != before)
        print('  [%s] %-16s' % ('OK ' if changed else 'FAIL', name))
        if not changed:
            sys.exit('✗ %s 替换未生效（str.replace 静默返回）' % name)

    # ---- 4. 还原 CRLF
    out = t.replace('\n', '\r\n')

    # ---- 5. 自检
    print()
    print('── 自检 ──')
    try:
        ast.parse(t)
        print('  语法          : OK')
    except SyntaxError as e:
        sys.exit('✗ 语法错误：%s' % e)

    checks = [
        ('v2.9.2 出现次数（3 版本号 + docstring 2 + 注明 3 + A9 注释 1）', t.count('v2.9.2'), 9),
        ('USD_TAX_FACTOR（1 定义 + 注释 2 + 使用 4）', t.count('USD_TAX_FACTOR'), 7),
        ('USD_CURRENCY_ALIASES（1 定义 + 1 使用）', t.count('USD_CURRENCY_ALIASES'), 2),
        ('currency_col', t.count('currency_col'), 5),
        ('n_usd_rows', t.count('n_usd_rows'), 3),
        ('「表里没有「币种」列」（日志 1 + 提示 1 + docstring 1）', t.count('表里没有「币种」列'), 3),
        ('参考库 USD 折算（×汇率 ×USD_TAX_FACTOR）',
         t.count('round(num * usd_rate * USD_TAX_FACTOR, 4)'), 1),
    ]
    for label, got, want in checks:
        print('  [%s] %-48s %d（期望 %d）'
              % ('OK ' if got == want else 'DIF', label, got, want))

    # 位置校验：常量在文件头、折算块在系统 BOM 段内、且排在「备份单价」之前
    idx_const = t.find('USD_TAX_FACTOR = 1.3')
    idx_sys = t.find('def clean_sheet_system_bom')
    idx_use = t.find('# 7.5 【v2.9.2')
    idx_backup = t.find('orig_price_values[r] = ws.cell(row=r, column=price_col).value')
    idx_manual = t.find('def clean_sheet_manual_bom')
    print('  [%s] 常量在文件头（const@%d < sys@%d）' % ('OK ' if idx_const < idx_sys else 'FAIL',
                                                idx_const, idx_sys))
    print('  [%s] 折算块在系统 BOM 段内（sys@%d < use@%d < manual@%d）'
          % ('OK ' if idx_sys < idx_use < idx_manual else 'FAIL', idx_sys, idx_use, idx_manual))
    print('  [%s] 折算块排在「备份含税单价」之前（use@%d < backup@%d）'
          % ('OK ' if idx_use < idx_backup else 'FAIL', idx_use, idx_backup))

    idx_parse = t.find('def parse_price_with_currency_and_format')
    idx_loaddb = t.find('def load_multi_price_dicts')
    print('  [%s] 参考库折算落在 parse_price... 内（parse@%d < loaddb@%d）'
          % ('OK ' if 0 < idx_parse < idx_loaddb else 'FAIL', idx_parse, idx_loaddb))
    print('  [%s] 常量定义早于 parse_price...（const@%d < parse@%d）'
          % ('OK ' if idx_const < idx_parse else 'FAIL', idx_const, idx_parse))

    # 旧版本号残留只允许出现在 docstring 的历史段落里
    n_old = t.count('v2.9.1')
    print('  旧版本号 v2.9.1 残留 %d 处（docstring 段落里属正常，非 docstring 里则为漏改）' % n_old)
    for i, line in enumerate(t.split('\n'), 1):
        if 'v2.9.1' in line:
            print('      L%-5d %s' % (i, line.strip()[:110]))

    with io.open(DST, 'w', encoding='utf-8', newline='') as f:
        f.write(out)

    raw = open(DST, 'rb').read()
    print()
    print('已写出 %s' % DST)
    print('  行数 %d / 字节 %d / CRLF %d'
          % (out.count('\r\n') + 1, len(raw), raw.count(b'\r\n')))


if __name__ == '__main__':
    main()
