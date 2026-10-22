# -*- coding: utf-8 -*-
"""把 USD 折算系数 1.3 -> 1.13（二进制读写，保 CRLF 不动）。

用法: python _spike/patch_usd_factor.py <目标.py> [...]
"""
import hashlib
import sys

def main(paths):
    for p in paths:
        raw = open(p, "rb").read()
        crlf_before = raw.count(b"\r\n")
        pairs = [
            # 1) 系数本体
            (b"USD_TAX_FACTOR = 1.3\r\n", b"USD_TAX_FACTOR = 1.13\r\n"),

            # 2) v2.9.3 文件头：说明本版唯一差异
            (
                "  · 核算算法与 v2.9.2 **逐字节一致** —— 本版没有新的核算口径改动，\r\n"
                "    只是把成本核算模块的序号随「研发工具箱 v2.3.8（Tauri 2 线）」推进一格。\r\n"
                "  · 13 项能力与两处 USD 折算口径（BOM 表 USD 行「只补税 ×1.3」；\r\n"
                "    价格参考库的 USD 价「先 ×汇率、再 ×1.3」）**全部保持不变**，\r\n"
                "    详见下方 v2.9.2 的逐条说明。\r\n".encode("utf-8"),
                "  · 核算算法与 v2.9.2 一致，**唯一差异**：USD 折算系数由 1.3 更正为 1.13\r\n"
                "    （13% 增值税口径；1.3 属笔误）。两处用法同步更正 ——\r\n"
                "    BOM 表 USD 行「只补税 ×1.13」、价格参考库 USD 价「先 ×汇率、再 ×1.13」。\r\n"
                "    13 项能力全部保持不变，详见下方 v2.9.2 的逐条说明。\r\n".encode("utf-8"),
            ),

            # 3) v2.9.2 小标题：标注笔误与更正
            (
                "v2.9.2 更新（USD 折算：并入 v1.1.8 + 参考库补税修正）：".encode("utf-8"),
                "v2.9.2 更新（USD 折算：并入 v1.1.8 + 参考库补税修正；\r\n"
                "          系数原写 1.3 属笔误，v2.9.3 已更正为 1.13）：".encode("utf-8"),
            ),

            # 4) BOM 表口径
            (
                "【BOM 表】「币种」列写 USD 的行，含税单价与价税合计都自动 ×1.3。".encode("utf-8"),
                "【BOM 表】「币种」列写 USD 的行，含税单价与价税合计都自动 ×1.13。".encode("utf-8"),
            ),

            # 5) 「恰好是 1.3 倍」+ 位数无损论证
            (
                "      价税合计都**恰好**是原值的 1.3 倍；单价按「原位数 + 1 位」修约\r\n"
                "      （十进制下 ×1.3 最多多一位小数，属无损）。\r\n".encode("utf-8"),
                "      价税合计都**恰好**是原值的 1.13 倍；单价按「原位数 + 2 位」修约\r\n"
                "      （十进制下 ×1.13 = ×113/100，乘积最多多两位小数，属无损）。\r\n".encode("utf-8"),
            ),

            # 6) 参考库口径
            (
                "【价格参考库】被识别为 USD 的价（值或单元格数字格式里带 USD / $），改按「×汇率 ×1.3」折算。".encode("utf-8"),
                "【价格参考库】被识别为 USD 的价（值或单元格数字格式里带 USD / $），改按「×汇率 ×1.13」折算。".encode("utf-8"),
            ),
            (
                "      人民币，再 ×1.3 补税 —— 两步做完才与 BOM 表「含税单价」同口径，能直接比价。".encode("utf-8"),
                "      人民币，再 ×1.13 补税 —— 两步做完才与 BOM 表「含税单价」同口径，能直接比价。".encode("utf-8"),
            ),

            # 7) 7.5 步的注释
            (
                "    #      这里乘过 1.3 的价税合计只是兜底：后面仍按「含税单价 × 数量」统一重算".encode("utf-8"),
                "    #      这里乘过 1.13 的价税合计只是兜底：后面仍按「含税单价 × 数量」统一重算".encode("utf-8"),
            ),
            (
                "    #      结果都恰好是原值的 1.3 倍。单价按「原位数 + 1 位」修约（无损，见下）。".encode("utf-8"),
                "    #      结果都恰好是原值的 1.13 倍。单价按「原位数 + 2 位」修约（无损，见下）。".encode("utf-8"),
            ),

            # 8) 小数位论证 + 修约位数
            (
                "                # 【小数位】按「原单价位数 + 1」修约：\r\n"
                "                #   十进制下 ×1.3 = ×13/10，乘积最多只多出 1 位小数，\r\n"
                "                #   所以保留 orig+1 位是**无损**的（结果恰好等于真值），\r\n"
                "                #   同时顺手抹掉浮点尾巴（17.65244*1.3 = 22.948171999999997 -> 22.948172）。\r\n".encode("utf-8"),
                "                # 【小数位】按「原单价位数 + 2」修约：\r\n"
                "                #   十进制下 ×1.13 = ×113/100，乘积最多只多出 2 位小数，\r\n"
                "                #   所以保留 orig+2 位是**无损**的（结果恰好等于真值），\r\n"
                "                #   同时顺手抹掉浮点尾巴（17.65244*1.13 = 19.947257199999996 -> 19.9472572）。\r\n".encode("utf-8"),
            ),
            (
                b"decimals_of(price_cell.value) + 1)",
                b"decimals_of(price_cell.value) + 2)",
            ),

            # 9) 界面提示（三条）
            (
                "「币种 = USD」的行会先 ×1.3 折算成含税口径，再参与比价。".encode("utf-8"),
                "「币种 = USD」的行会先 ×1.13 折算成含税口径，再参与比价。".encode("utf-8"),
            ),
            (
                "usd_note = (\"\\n【USD 折算】表里「币种」列写 USD 的行，含税单价与价税合计自动 ×1.3 —— \"".encode("utf-8"),
                "usd_note = (\"\\n【USD 折算】表里「币种」列写 USD 的行，含税单价与价税合计自动 ×1.13 —— \"".encode("utf-8"),
            ),
            (
                "\"\\n【参考库】库里带 USD / $ 的价按「×美元汇率 ×1.3」折算（先换人民币、再补税）。\")".encode("utf-8"),
                "\"\\n【参考库】库里带 USD / $ 的价按「×美元汇率 ×1.13」折算（先换人民币、再补税）。\")".encode("utf-8"),
            ),
        ]

        md5_before = hashlib.md5(raw).hexdigest()
        problems = []
        for old, new in pairs:
            n = raw.count(old)
            if n != 1:
                problems.append((old[:60], n))
            raw = raw.replace(old, new)

        if problems:
            print("!! %s 有 %d 处未命中，已放弃写入：" % (p, len(problems)))
            for frag, n in problems:
                print("   count=%d  %r" % (n, frag))
            return 2

        open(p, "wb").write(raw)
        crlf_after = raw.count(b"\r\n")
        print("OK %s" % p)
        print("   md5 %s -> %s" % (md5_before, hashlib.md5(raw).hexdigest()))
        print("   CRLF %d -> %d ; 残留 \"×1.3\" = %d ; 残留 \"USD_TAX_FACTOR = 1.3\\r\" = %d"
              % (crlf_before, crlf_after,
                 raw.count("×1.3".encode("utf-8")),
                 raw.count(b"USD_TAX_FACTOR = 1.3\r")))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
