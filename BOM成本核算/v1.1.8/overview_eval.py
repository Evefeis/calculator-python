# -*- coding: utf-8 -*-
"""回读「总览」sheet：把程序写出的活公式算成值。

为什么需要它
    v1.1.8 起，总览主表金额是 SUMIF **活公式**（在数据表里改品类，总览自动跟着变）。
    openpyxl 本身不会计算公式，`data_only=True` 读公式格只会拿到 None；
    而这些表又是刚生成的、Excel 还没打开过，所以没有缓存值可读。

做法
    只解析**本程序自己写出的那 5 种公式形状**，不做通用公式引擎：

      1. =IF(SUMIF('S'!$C$2:$C$N,$A13,'S'!$K$2:$K$N)=0,"/",SUMIF(...))   品类总价
      2. =SUM('S'!$K$2:$K$N)                                              总计
      3. =IF(ISNUMBER($B13),$B13/$B$28,"/")                               品类 WH成本
      4. =IF($B$28>0,$B$24/$B$28,"/")                                     单WH成本 / 底部 wh成本
      5. =$B$24-SUM($B$13:$B$23)                                          未分类合计
      6. 数据表「合计」行的 =SUM($K$2:$K$827)                             求值时同样要算出来

    形状对不上就原样返回公式字符串（调用方一看就知道是新形状没覆盖）。
"""
import re

import openpyxl
from openpyxl.utils import column_index_from_string

R_SUMIF = re.compile(
    r"SUMIF\('(?P<s1>.+?)'!\$(?P<cc>[A-Z]{1,3})\$(?P<r1>\d+):\$[A-Z]{1,3}\$(?P<r2>\d+),"
    r"\$(?P<kc>[A-Z]{1,3})(?P<kr>\d+),"
    r"'(?P<s2>.+?)'!\$(?P<ac>[A-Z]{1,3})\$(?P<a1>\d+):\$[A-Z]{1,3}\$(?P<a2>\d+)\)")
R_SHEETSUM = re.compile(r"^=SUM\('(?P<s>.+?)'!\$(?P<col>[A-Z]{1,3})\$(?P<r1>\d+):\$[A-Z]{1,3}\$(?P<r2>\d+)\)$")
R_DIV_ISNUM = re.compile(r'^=IF\(ISNUMBER\(\$(?P<c1>[A-Z]{1,3})(?P<r1>\d+)\),'
                         r'\$[A-Z]{1,3}(?P=r1)/\$(?P<cap>[A-Z]{1,3})\$(?P<cr>\d+),"/"\)$')
R_DIV_GUARD = re.compile(r'^=IF\(\$(?P<c1>[A-Z]{1,3})\$(?P<cr>\d+)>0,'
                         r'\$(?P<c2>[A-Z]{1,3})\$(?P<tr>\d+)/\$(?P<c3>[A-Z]{1,3})\$(?P<cr2>\d+),"/"\)$')
R_DIFF_SUM = re.compile(r"^=\$(?P<c1>[A-Z]{1,3})\$(?P<tr>\d+)-"
                        r"SUM\(\$(?P<c2>[A-Z]{1,3})\$(?P<a>\d+):\$[A-Z]{1,3}\$(?P<b>\d+)\)$")
# 数据表末尾「合计」行的自我求和：=SUM($K$2:$K$827)
R_SELFSUM = re.compile(r"^=SUM\(\$(?P<col>[A-Z]{1,3})\$(?P<r1>\d+):\$[A-Z]{1,3}\$(?P<r2>\d+)\)$")


class OverviewReader(object):
    """把总览读成「值」，公式就地求值。"""

    def __init__(self, path, sheet="总览"):
        self.wb = openpyxl.load_workbook(path, data_only=False)
        self.ws = self.wb[sheet]
        self.max_row = self.ws.max_row
        self.max_col = self.ws.max_column
        self.raw = {(c.row, c.column): c.value
                    for row in self.ws.iter_rows() for c in row}
        self._memo = {}
        self._cols = {}
        self._busy = set()

    def _sheet_col(self, sheet, col_letter, r1, r2):
        """取数据表某列的一段值。

        区间里如果碰到「合计」行的 `=SUM($列$起:$列$止)`，**也要算出来** ——
        Excel 是真算的。跳过去的话会让「总计把合计行又加一遍」这种 bug 从测试里溜走
        （260831 实测：区间圈到合计行，Excel 里总计 2035.72 会变成 4071.43）。
        """
        key = (sheet, col_letter, r1, r2)
        if key not in self._cols:
            if key in self._busy:                     # 自引用保护
                return []
            self._busy.add(key)
            ws = self.wb[sheet.replace("''", "'")]
            vals = []
            for r in range(r1, r2 + 1):
                v = ws["%s%d" % (col_letter, r)].value
                if isinstance(v, str) and v.startswith("="):
                    m = R_SELFSUM.match(v.strip())
                    if m:
                        inner = self._sheet_col(sheet, m.group("col"),
                                                int(m.group("r1")), int(m.group("r2")))
                        v = sum(x for x in inner if isinstance(x, (int, float)))
                vals.append(v)
            self._busy.discard(key)
            self._cols[key] = vals
        return self._cols[key]

    def value(self, r, c):
        if (r, c) in self._memo:
            return self._memo[(r, c)]
        v = self.raw.get((r, c))
        out = v
        if isinstance(v, str) and v.startswith("="):
            try:
                out = self._eval(v)
            except Exception:
                out = v
        self._memo[(r, c)] = out
        return out

    def _eval(self, f):
        # 1) 品类总价：SUMIF(数据表品类列, $A{本行}, 数据表金额列)
        m = R_SUMIF.search(f)
        if m:
            cat_col, r1, r2 = m.group("cc"), int(m.group("r1")), int(m.group("r2"))
            crit = self.value(int(m.group("kr")), column_index_from_string(m.group("kc")))
            cats = self._sheet_col(m.group("s1"), cat_col, r1, r2)
            amts = self._sheet_col(m.group("s2"), m.group("ac"), int(m.group("a1")), int(m.group("a2")))
            s = 0.0
            for cv, av in zip(cats, amts):
                if cv is not None and str(cv).strip() == str(crit or "").strip() \
                        and isinstance(av, (int, float)):
                    s += av
            return "/" if s == 0 else s

        # 2) 总计：=SUM(数据表!列区间)
        m = R_SHEETSUM.match(f)
        if m:
            vals = self._sheet_col(m.group("s"), m.group("col"), int(m.group("r1")), int(m.group("r2")))
            return sum(v for v in vals if isinstance(v, (int, float)))

        # 5) 未分类合计
        m = R_DIFF_SUM.match(f)
        if m:
            tot = self.value(int(m.group("tr")), column_index_from_string(m.group("c1")))
            part = sum(x for x in (self.value(i, column_index_from_string(m.group("c2")))
                                   for i in range(int(m.group("a")), int(m.group("b")) + 1))
                       if isinstance(x, (int, float)))
            return (tot if isinstance(tot, (int, float)) else 0) - part

        # 3) 品类 WH成本：=IF(ISNUMBER($Bn),$Bn/$B$cap,"/")
        m = R_DIV_ISNUM.match(f)
        if m:
            a = self.value(int(m.group("r1")), column_index_from_string(m.group("c1")))
            cap = self.value(int(m.group("cr")), column_index_from_string(m.group("cap")))
            if not isinstance(a, (int, float)) or not isinstance(cap, (int, float)) or cap == 0:
                return "/"
            return a / cap

        # 4) 单WH成本 / 底部 wh成本：=IF($B$cap>0,$B$tot/$B$cap,"/")
        m = R_DIV_GUARD.match(f)
        if m:
            cr = int(m.group("cr"))
            cap = self.value(cr, column_index_from_string(m.group("c1")))
            tot = self.value(int(m.group("tr")), column_index_from_string(m.group("c2")))
            if not isinstance(cap, (int, float)) or cap <= 0 or not isinstance(tot, (int, float)):
                return "/"
            return tot / cap

        return f

    def grid(self):
        return [[self.value(r, c) for c in range(1, self.max_col + 1)]
                for r in range(1, self.max_row + 1)]

    def close(self):
        self.wb.close()


def read_overview(path, sheet="总览"):
    rd = OverviewReader(path, sheet)
    g = rd.grid()
    rd.close()
    return g


def cell(rows, label, col=None):
    """按标签找一行；col 指定则取该列（0-based）。"""
    for row in rows:
        for i, v in enumerate(row):
            if str(v or "").strip() == label:
                if col is not None:
                    return row[col] if col < len(row) else None
                for j, w in enumerate(row):
                    if j != i and w not in (None, ""):
                        return w
                return None
    return None


if __name__ == "__main__":
    import sys
    g = read_overview(sys.argv[1])
    for i, row in enumerate(g, 1):
        vals = ["" if v is None else str(v) for v in row]
        if any(vals):
            print("r%-3d| %s" % (i, " | ".join(v[:38] for v in vals)))
