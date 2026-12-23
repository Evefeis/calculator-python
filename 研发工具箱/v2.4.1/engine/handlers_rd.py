# -*- coding: utf-8 -*-
"""RD 订单清洗 —— 引擎侧实现（对应 Python 线 `everyweek_RD_PO.py` 的 main()）。

业务算法**原样复用**，一个字没改：
    match_table_type() / clean_table() / format_worksheet()
都来自 `工具源码/everyweek_RD_PO.py`（单一真源）。本文件只做三件事：

    1. 拆掉 GUI（进度条窗口 / 文件对话框 / 结果弹窗）
    2. 把进度接到协议上（ctx.progress）
    3. 把输出目录从硬编码 `D:\\工作\\每周研发订单处理\\处理后数据` 变成参数

另外多做了两件 Python 线没有的事：
    · 导出后**回读自检**（末列=交期 / 交期列全空 / 边框=FF000000）—— 这是
      Tauri 线的验收门槛，结果随 done 报文一起回给前端展示。
    · rd_preview 指令：读回导出文件的前 N 行做表格预览。坚持「预览读的是真
      导出文件」，避免 Web 侧另写一套渲染导致「预览好看、导出不一样」。

★ 「按供应商拆分导出」（v2.3.1 起 Python 线就有）原实现不在 `everyweek_RD_PO.py` 里，
  而在 **工具箱外壳** `研发工具箱v2.3.7.py` 的 `export_by_supplier()`（L5447）附近，
  配套 `_find_supplier_col` / `_supplier_short_name` / `_short_date` / `_safe_sheet_name`
  / `_load_shortname_map`。这里**逐行照搬**到引擎侧（只把 `on_log` 回调换成 `ctx.log`、
  把写文件时用的目录换成参数），保证「一供一表」的文件名、sheet 名、账套顺序、
  账套间空行、列宽算法全部一致。
"""

import json
import os
import re
from datetime import date, datetime, timedelta

import pandas as pd

from loader import base_dir, data_dir, load_module, src_dir

OUTPUT_ORDER = ["上海", "仪征", "仪征委外", "合肥", "合肥委外"]

_MOD = None


def _mod():
    """惰性加载业务模块（首次调用时才 import pandas/业务源码）。"""
    global _MOD
    if _MOD is None:
        _MOD = load_module("wb_rd_po", "everyweek_RD_PO.py")
    return _MOD


# ------------------------------------------------------------------ 取数时间窗
# ★ 业务源码 `clean_table()` 里那句是写死的滚动窗口：
#       filter_by_date(df, date_col="业务日期", days=7)     # 今天-7 ~ 今天
#   起点与星期几无关。用户要的是「起点可选、默认上周一」。
#
#   做法：**不改业务源码**（保 md5，README 的「只多 21 行」对账口径不用动）——
#   `clean_table` 是按模块全局名调用 `filter_by_date` 的，模块加载后把
#   `m.filter_by_date` 重绑成下面这个同签名函数即可接管窗口。
#   `_MOD` 是常驻缓存的，所以每次 rd_clean 都要重绑一次（幂等），
#   否则上一次的窗口会漏到下一次（引擎是单任务串行，但别靠这个假设）。
_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def _parse_day(s):
    """'2026-10-12' → date；空/格式不对 → None（交给默认窗口兜底）。"""
    s = str(s or "").strip()
    if not _DATE_RE.match(s):
        return None
    try:
        return datetime.strptime(s, "%Y-%m-%d").date()
    except ValueError:
        return None


def default_window(today=None):
    """默认窗口：**上周一 ~ 今天**。

    今天=2026-10-22（周四）→ 10-12 ~ 10-22；
    今天本身就是周一 → 上周一 ~ 本周一（正好 8 天，不会空）。
    """
    today = today or date.today()
    this_monday = today - timedelta(days=today.weekday())
    return this_monday - timedelta(days=7), today


def _resolve_window(params, ctx):
    """定这次的实际窗口，并把业务模块的 filter_by_date 换成它。"""
    d_from = _parse_day(params.get("date_from"))
    d_to = _parse_day(params.get("date_to"))
    if d_from is None or d_to is None:
        d_from, d_to = default_window()
        ctx.log(f"取数范围未指定或格式不对，按默认「上周一 ~ 今天」：{d_from} ~ {d_to}", "warn")
    if d_to < d_from:
        raise ValueError(f"截止日期 {d_to} 早于起始日期 {d_from}，请检查取数范围")
    _install_window(_mod(), d_from, d_to)
    days = (d_to - d_from).days + 1
    ctx.log(f"取数范围：{d_from} ~ {d_to}（按「业务日期」筛，含首尾，共 {days} 天）", "info")
    return d_from, d_to, days


def _install_window(m, d_from, d_to):
    """重绑 `m.filter_by_date` —— 签名与源码保持一致，clean_table 无需改动。

    保留源码原有的三处行为，避免口径漂移：
      · 没有该列 → 原样返回（不过滤）
      · 日期解析用 `astype(str).str.replace(".", "-")` + `errors="coerce"`
        （ERP 导出里是 2026.10.12 这种点分隔写法）
      · 解析不出来的（NaT）两侧比较都是 False → 该行被丢弃，与源码一致
    """
    if not hasattr(m, "filter_by_date"):
        raise RuntimeError(
            "业务源码 everyweek_RD_PO.py 里找不到 filter_by_date()，"
            "取数时间窗无法接管（源码改过？请同步更新 engine/handlers_rd.py）"
        )

    def _filter_by_window(df, date_col="业务日期", days=None):
        if date_col not in df.columns:
            return df
        date_series = pd.to_datetime(
            df[date_col].astype(str).str.replace(".", "-", regex=False),
            errors="coerce",
        ).dt.date
        return df[(date_series >= d_from) & (date_series <= d_to)]

    m.filter_by_date = _filter_by_window



# ---------------------------------------------------------------- 清洗 + 导出

def handle_rd_clean(params, ctx):
    m = _mod()
    files = list(params.get("files") or [])
    out_dir = params.get("out_dir") or ""
    output_name = params.get("output_name") or None
    sheet_filter = params.get("sheets") or None  # None / [] 都表示"按文件名自动匹配"

    if not files:
        raise ValueError("没有指定源文件")
    if not out_dir:
        raise ValueError("没有指定输出目录")

    # 取数时间窗：默认「上周一 ~ 今天」，前端选其他档位时传具体起止
    win_from, win_to, win_days = _resolve_window(params, ctx)

    collected = {k: [] for k in OUTPUT_ORDER}
    total = len(files)
    skipped = []

    for idx, file_path in enumerate(files, start=1):
        name = os.path.basename(file_path)
        # ★ 安全点：取消只在这些位置生效，保证不会写坏已在导出的文件
        ctx.progress_span(0, 80, idx - 1, total, f"正在读取：{name}")
        ctx.log(f"读取 {name}", "info")

        if not os.path.exists(file_path):
            skipped.append(f"{name}（文件不存在）")
            ctx.log(f"跳过：{name} 不存在", "warn")
            continue

        file_type = m.match_table_type(name)
        try:
            xl = pd.ExcelFile(file_path)
            sheet_names = xl.sheet_names
        except Exception as e:
            skipped.append(f"{name}（{e}）")
            ctx.log(f"跳过：{name} 无法打开 —— {e}", "warn")
            continue

        for orig_sheet in sheet_names:
            ctx.check_cancel()
            sheet_type = m.match_table_type(orig_sheet)
            matched = sheet_type or file_type

            # 前端显式勾了 sheet，就以此为准（勾的仍是"表格类型"口径）
            if sheet_filter:
                if orig_sheet not in sheet_filter and matched not in sheet_filter:
                    continue
            if not matched:
                continue

            try:
                df = pd.read_excel(file_path, sheet_name=orig_sheet, skiprows=1)
            except Exception as e:
                ctx.log(f"跳过 sheet「{orig_sheet}」：{e}", "warn")
                continue
            if df.empty:
                continue

            df.columns = df.columns.astype(str).str.strip()
            cleaned = m.clean_table(df, matched)
            if not cleaned.empty:
                collected[matched].append(cleaned)
                ctx.log(f"  {orig_sheet} → [{matched}] 保留 {len(cleaned)} 行", "info")

    has_data = any(len(v) > 0 for v in collected.values())
    if not has_data:
        return {
            "ok": False,
            "reason": "empty",
            "message": "未在所选文件中提取到符合条件的有效数据",
            "skipped": skipped,
        }

    ctx.progress(85, "正在合并并格式化输出文件…")
    ctx.check_cancel()
    os.makedirs(out_dir, exist_ok=True)
    if not output_name:
        output_name = f"{datetime.now().strftime('%Y.%m.%d')}研发订单.xlsx"
    if not output_name.lower().endswith((".xlsx", ".xlsm")):
        output_name += ".xlsx"
    output_path = os.path.join(out_dir, output_name)

    written = []
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name in OUTPUT_ORDER:
            parts = collected[sheet_name]
            if not parts:
                continue
            merged = pd.concat(parts, ignore_index=True)
            merged.to_excel(writer, sheet_name=sheet_name, index=False)
            m.format_worksheet(writer.sheets[sheet_name])
            written.append(sheet_name)

    # ★ 按供应商导出要用：存各账套**合并后**的 DataFrame（对应原版外壳的
    #   `self._last_bucket = {tag: pd.concat(bucket[tag], ...)}`）。
    #   引擎是常驻进程、单任务「忙则拒绝」，所以模块级变量就是安全的作用域；
    #   下次 rd_clean 会整份替换。
    global _LAST_BUCKET
    try:
        _LAST_BUCKET = {
            tag: (pd.concat(collected[tag], ignore_index=True) if collected[tag] else None)
            for tag in OUTPUT_ORDER
        }
    except Exception as e:
        _LAST_BUCKET = None
        ctx.log(f"缓存清洗结果失败（按供应商导出将不可用）：{e}", "warn")

    sups, sup_notes = collect_suppliers(_LAST_BUCKET, ctx)

    ctx.progress(95, "正在回读校验导出结果…")
    check = _self_check(output_path, written)
    ctx.progress(100, "完成")

    return {
        "ok": True,
        "output_path": output_path,
        "output_name": output_name,
        "sheets": [
            {"name": s, "rows": sum(len(p) for p in collected[s])} for s in written
        ],
        "skipped": skipped,
        "check": check,
        # 取数时间窗（回给前端展示，事后可追溯这次到底取了哪一段）
        "window": {
            "from": win_from.isoformat(),
            "to": win_to.isoformat(),
            "days": win_days,
        },
        # 供应商清单（原版清洗完就把它们塞进多选下拉，默认全选）
        "suppliers": sups,
        "supplier_notes": sup_notes,
    }


# ------------------------------------------------------------------- 回读自检

def _self_check(path, sheets):
    """导出后回读，核 spike 的三条硬指标。口径与 verify_rd_export.py 一致。"""
    from openpyxl import load_workbook

    wb = load_workbook(path)
    items = []
    all_ok = True

    for name in sheets:
        if name not in wb.sheetnames:
            items.append({"sheet": name, "rule": "sheet 存在", "ok": False,
                          "detail": "导出文件里找不到该 sheet"})
            all_ok = False
            continue

        ws = wb[name]
        last_col = ws.max_column
        last_header = ws.cell(row=1, column=last_col).value

        # ① 末列必须是「交期」
        ok1 = (str(last_header).strip() == "交期")
        all_ok = all_ok and ok1
        items.append({
            "sheet": name, "rule": "末列为「交期」", "ok": ok1,
            "detail": f"实际末列 = {last_header!r}",
        })

        # ② 交期列必须全空（刻意的：供应商实际交期不由工具代填）
        blank_ok = True
        bad_row = None
        for r in range(2, ws.max_row + 1):
            v = ws.cell(row=r, column=last_col).value
            if v not in (None, ""):
                blank_ok = False
                bad_row = r
                break
        all_ok = all_ok and blank_ok
        items.append({
            "sheet": name, "rule": "交期列全空", "ok": blank_ok,
            "detail": "全部为空" if blank_ok else f"第 {bad_row} 行有值",
        })

        # ③ 边框色必须是 8 位 ARGB 的纯黑（6 位会被 openpyxl 补成 alpha=00）
        c = ws.cell(row=2, column=1)
        rgb = None
        try:
            rgb = c.border.left.color.rgb if c.border.left.color else None
        except Exception:
            rgb = None
        ok3 = (rgb == "FF000000")
        all_ok = all_ok and ok3
        items.append({
            "sheet": name, "rule": "边框 = FF000000", "ok": ok3,
            "detail": f"回读值 = {rgb!r}",
        })

    return {"ok": all_ok, "items": items}


# --------------------------------------------------------------------- 预览

def handle_rd_preview(params, ctx):
    """读回导出文件（或任意 xlsx）的前 N 行，供 Web 侧渲染表格。

    刻意从**磁盘上的真文件**读，而不是回放内存里的 DataFrame —— 保证
    「预览所见 = 导出所得」。
    """
    from openpyxl import load_workbook

    path = params.get("path") or ""
    sheet = params.get("sheet") or None
    limit = int(params.get("limit") or 200)
    # 成本核算的「总览」页金额是活公式，openpyxl 没有缓存值 → 需要时按公式文本读
    formulas = bool(params.get("formulas"))

    if not path or not os.path.exists(path):
        raise ValueError(f"文件不存在：{path}")

    wb = load_workbook(path, read_only=True, data_only=not formulas)
    try:
        if sheet not in wb.sheetnames:
            sheet = wb.sheetnames[0]
            if (params.get('second_overview') and sheet == '硬件'
                    and wb[sheet].max_row == 1 and '非硬件' in wb.sheetnames
                    and (wb['非硬件'].max_row or 0) > 1):
                sheet = '非硬件'
        ws = wb[sheet]
        overview = None
        if (params.get('second_overview') and not formulas and sheet == '总览'
                and {'硬件', '非硬件'} <= set(wb.sheetnames)
                and ws['B2'].value is None
                and all('__统计计入' in next(wb[name].values) for name in ('硬件', '非硬件'))):
            from second_overview import overview_values
            overview = overview_values(wb)

        if ws.max_row is None or ws.max_column is None or (ws.max_row, ws.max_column) == (1, 1):
            # Some ERP exports claim A1 even though the sheet contains data.
            ws.reset_dimensions()
            ws.calculate_dimension(force=True)
        max_row = min(ws.max_row, limit + 1)
        rows, marks = [], {}
        visible_columns = list(range(ws.max_column))
        for r, cells in enumerate(ws.iter_rows(max_row=max_row), 1):
            if r == 1:
                visible_columns = [i for i, cell in enumerate(cells)
                                   if cell.value != '__统计计入']
            row = []
            for display_column, c in enumerate(visible_columns, start=1):
                cell = cells[c]
                v = cell.value
                if params.get('second_overview') and sheet == '总览':
                    from openpyxl.utils import get_column_letter
                    if overview is not None:
                        v = overview.get(f'{get_column_letter(c + 1)}{r}', v)
                    if isinstance(v, (int, float)) and cell.number_format == '0.00%':
                        v = f'{v:.2%}'
                if v is None:
                    v = ""
                elif isinstance(v, datetime):
                    v = v.strftime("%Y-%m-%d %H:%M:%S")
                else:
                    v = str(v)
                row.append(v)
                rgb = _fill_rgb(cell)
                if rgb and rgb not in ("00000000", "FFFFFFFF"):
                    marks[f"{r},{display_column}"] = "#" + rgb[-6:]
            rows.append(row)

        return {
            "path": path,
            "sheet": sheet,
            "sheets": wb.sheetnames,
            "total_rows": ws.max_row,
            "total_cols": len(visible_columns),
            "truncated": ws.max_row > max_row,
            "rows": rows,
            # 单元格底色（黄=替代料 / 橙=待核准 / 蓝=PCBA），前端按此还原高亮
            "marks": marks,
            "legend": LEGEND_FILLS,
        }
    finally:
        try:
            wb.close()
        except Exception:
            pass


LEGEND_FILLS = [
    {"color": "#FFFF00", "text": "已取用替代料/关联标准料"},
    {"color": "#FFA500", "text": "全库未匹配价格(待核准)"},
    {"color": "#BDD7EE", "text": "PCBA 及其下级"},
    {"color": "#FF0000", "text": "无下级的 PCBA 或取委外价的无下级线束"},
]


def _fill_rgb(cell):
    """取单元格填充色的 RGB（8 位 ARGB 或 6 位，取不到返回 None）。"""
    try:
        fg = cell.fill
        if fg is None or not fg.fill_type:
            return None
        rgb = getattr(fg.fgColor, "rgb", None)
        if isinstance(rgb, str) and len(rgb) >= 6:
            return rgb
    except Exception:
        pass
    return None


def handle_list_sheets(params, ctx):
    """列出一个 xlsx 的 sheet 名（前端用于勾选）。"""
    path = params.get("path") or ""
    if not path or not os.path.exists(path):
        raise ValueError(f"文件不存在：{path}")
    xl = pd.ExcelFile(path)
    return {"path": path, "sheets": list(xl.sheet_names)}


# ============================================================== 按供应商拆分导出
# 以下函数**逐行照搬** Python 线工具箱外壳 `研发工具箱v2.3.7.py`：
#   _safe_sheet_name L5344 / _find_supplier_col L5350 / _short_date L5367
#   _load_shortname_map L5377 / _supplier_short_name L5406 / export_by_supplier L5447
#   collect_suppliers ← _render_supplier_choices L6985
# 唯一改动：`on_log` 回调换成引擎的 ctx.log；输出目录由参数给。
# ★ 不要「顺手优化」这里的命名规则与空行规则 —— 文件名（旭翊克研发订单9.18.xlsx）
#   是发给供应商的，改一个字对方就不认。

# 上次 rd_clean 的清洗结果：{账套: DataFrame 或 None}
_LAST_BUCKET = None


def _safe_sheet_name(name, maxlen=31):
    """Excel sheet 名安全化：去非法字符、截断到 31 字符、非空兜底。"""
    s = re.sub(r"[\[\]\*\?/\\:]", "_", str(name or "")).strip()
    s = s[:maxlen]
    return s or "Sheet"


def _find_supplier_col(df):
    """在清洗后的表里定位供应商列（支持多种列名）。

    优先精确匹配常见列名，再退到正则模糊匹配（含 供应商 / 供方 / 厂商 /
    vendor / supplier）。不同账套的原始导出模板不完全一样，列名可能是
    「供应商.名称」「供应商名称」「供应商」「厂商」「供方」等任意一种。
    """
    for name in ("供应商.名称", "供应商名称", "供应商",
                 "供方", "厂商", "厂商名称", "供货商"):
        if name in df.columns:
            return name
    for c in df.columns:
        if re.search(r"供应商|供方|厂商|供货商|vendor|supplier", str(c), re.IGNORECASE):
            return c
    return None


def _short_date():
    """形如 9.15 的短日期（月.日，不补零）。"""
    d = datetime.now()
    return "%d.%d" % (d.month, d.day)


_SHORTNAME_CACHE = {"mtime": None, "data": {}}


def _shortname_candidates():
    """找 `supplier_shortnames.json` 的位置（按优先级）。

    原版是「外壳同目录」。本线的一个文件都没有固定的「外壳目录」，所以按
    ① 配置目录（可写，用户放这里最稳）→ ② 程序目录（engine.exe 同级）
    ③ 工具源码目录 的顺序找，取第一个存在的。
    """
    out = []
    for d in (data_dir(), base_dir(), src_dir()):
        try:
            out.append(os.path.join(str(d), "supplier_shortnames.json"))
        except Exception:
            pass
    return out


def _load_shortname_map():
    """同目录若有 supplier_shortnames.json，用它做「全名 -> 缩写」的覆盖。

    文件格式（示例）：
        {
          "昆山旭翊克电子有限公司": "旭翊克",
          "深圳市华富洋供应链有限公司": "华富洋"
        }
    匹配规则：key 等于全名，或 key 是全名的子串。
    """
    path = None
    for c in _shortname_candidates():
        if os.path.exists(c):
            path = c
            break
    if path is None:
        return {}
    try:
        m = os.path.getmtime(path)
    except OSError:
        return {}
    if _SHORTNAME_CACHE["mtime"] == m:
        return _SHORTNAME_CACHE["data"]
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            data = {}
    except Exception:
        data = {}
    _SHORTNAME_CACHE["mtime"] = m
    _SHORTNAME_CACHE["data"] = data
    return data


def _supplier_short_name(name):
    """从公司全名提取简短标识（"缩写"）。

    例：
      '昆山旭翊克电子有限公司'          -> '旭翊克'
      '深圳市华富洋供应链有限公司'      -> '华富洋'
      '苏州东山精密制造股份有限公司'    -> '东山精密'
    """
    if not name:
        return ""
    raw = str(name).strip()
    mapping = _load_shortname_map()
    for k, v in mapping.items():
        if k == raw or (k and k in raw):
            return str(v).strip() or raw
    s = re.sub(r"[（(][^）)]*[）)]", "", raw).strip()
    for suf in ("股份有限责任公司", "股份有限公司", "有限责任公司",
                "集团有限公司", "有限公司", "公司", "集团", "厂"):
        if s.endswith(suf):
            s = s[:-len(suf)]
            break
    for pre in ("深圳", "苏州", "昆山", "上海", "广州", "东莞", "宁波", "杭州",
                "南京", "无锡", "常州", "天津", "北京", "合肥", "仪征", "珠海",
                "中山", "佛山", "厦门", "青岛", "武汉", "成都", "重庆"):
        if s.startswith(pre) and len(s) > len(pre) + 1:
            s = s[len(pre):]
            break
    for kw in ("供应链管理", "供应链", "精密制造", "精密", "电子科技", "电子",
               "科技", "制造", "实业", "贸易", "机电", "自动化", "电气",
               "仪器", "仪表", "材料", "新材"):
        if s.endswith(kw) and len(s) > len(kw) + 1:
            s = s[:-len(kw)]
            break
    s = s.strip()
    if not s:
        s = raw[:6]
    if len(s) > 6:
        s = s[:6]
    return s


def collect_suppliers(bucket, ctx=None):
    """清洗完成后：把所有账套里出现过的供应商汇总（对应原版 _render_supplier_choices）。

    返回 (供应商列表, 说明列表)。说明里的「账套 / 行数 / 供应商数 / 列名」会原样
    写进运行日志 —— 找不到供应商列时必须能一眼看出来是哪个账套、列名是什么。
    """
    sups = set()
    notes = []
    for tag in OUTPUT_ORDER:
        df = (bucket or {}).get(tag)
        if df is None or df.empty:
            continue
        col = _find_supplier_col(df)
        if col is None:
            notes.append("  ⚠ 账套「%s」里没有找到供应商列（列名：%s）"
                         % (tag, "、".join(map(str, list(df.columns)[:8]))))
            continue
        n_sup = 0
        for v in df[col].astype(str).str.strip().unique():
            if v and v.lower() not in ("nan", "none", ""):
                sups.add(v)
                n_sup += 1
        notes.append("  · 账套「%s」：%d 行，%d 个供应商（列名：%s）"
                     % (tag, len(df), n_sup, col))
    for n in notes:
        if ctx is not None:
            ctx.log(n)
    return sorted(sups), notes


def export_by_supplier(bucket, out_dir, suppliers, on_log=None):
    """按供应商拆分导出（★ 每个供应商单独一个 xlsx）。

    每个供应商：
      · 一个独立文件，命名 = <供应商缩写>研发订单<短日期>.xlsx（例：旭翊克研发订单9.18）
      · 文件内一个 sheet，同名；
      · sheet 内按账套顺序（上海 → 仪征 → 仪征委外 → 合肥 → 合肥委外）拼接，
        账套之间空一行；某供应商在某账套无订单 → 该段直接跳过；
      · 不再有【账套】标记，只在账套之间留一个空行。

    返回：写出的文件路径列表。
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    ORDER = OUTPUT_ORDER
    header_font = Font(name="微软雅黑", size=10, bold=True, color="1F2937")
    header_fill = PatternFill(start_color="EAEEF3", end_color="EAEEF3", fill_type="solid")
    data_font = Font(name="微软雅黑", size=10, color="1F2937")
    # 【v2.3.7 追加】导出表边框改**黑色**（原来是 #D1D5DB 浅灰，打印偏淡）；
    #   与 everyweek_RD_PO.format_worksheet() 保持一致。
    #   ★ 8 位 ARGB：6 位会被 openpyxl 补成 "00xxxxxx"（alpha=00）。
    thin = Side(style="thin", color="FF000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    left_a = Alignment(horizontal="left", vertical="center")

    date_tag = _short_date()
    tail = "研发订单%s" % date_tag                    # 例：研发订单9.18

    def _build_sheet_name(sup, used):
        """生成唯一的 sheet 名（也是单文件时的文件名主体）。"""
        short = _supplier_short_name(sup) or "未命名"
        max_short = 31 - len(tail)
        if len(short) > max_short:
            short = short[:max(max_short, 2)]
        base = _safe_sheet_name("%s%s" % (short, tail))
        name = base
        n = 1
        while name in used:
            n += 1
            suffix = "_%d" % n
            name = base[:31 - len(suffix)] + suffix
        used.add(name)
        return name

    os.makedirs(out_dir, exist_ok=True)
    out_files = []
    used_names = set()
    for sup in suppliers:
        name = _build_sheet_name(sup, used_names)

        # 收集该供应商在各账套里的订单（保留账套顺序）
        segments = []
        for tag in ORDER:
            df = bucket.get(tag)
            if df is None or df.empty:
                continue
            sup_col = _find_supplier_col(df)
            if sup_col is None:
                if on_log:
                    try:
                        on_log("  ⚠ 账套「%s」里找不到供应商列，跳过" % tag)
                    except Exception:
                        pass
                continue
            try:
                mask = df[sup_col].astype(str).str.strip() == str(sup).strip()
                sub = df[mask]
            except Exception:
                continue
            if not sub.empty:
                segments.append((tag, sub))

        # 每个供应商一个工作簿（单 sheet）
        wb = Workbook()
        ws = wb.active
        ws.title = name

        if not segments:
            ws.cell(row=1, column=1, value="（该供应商在本周数据中无订单）")
        else:
            row = 1
            max_cols = 0
            for seg_i, (tag, sub) in enumerate(segments):
                max_cols = max(max_cols, len(sub.columns))
                if seg_i > 0:
                    row += 1                          # ★ 账套之间的空行
                # 表头
                for i, col_name in enumerate(sub.columns, 1):
                    c = ws.cell(row=row, column=i, value=str(col_name))
                    c.font, c.fill, c.alignment, c.border = (
                        header_font, header_fill, center, border)
                row += 1
                # 数据
                for _, data_row in sub.iterrows():
                    for i, val in enumerate(data_row, 1):
                        if pd.isna(val):
                            val = ""
                        c = ws.cell(row=row, column=i, value=val)
                        c.font, c.alignment, c.border = data_font, left_a, border
                    row += 1

            # 列宽
            for col_i in range(1, max_cols + 1):
                max_len = 0
                for r_i in range(1, ws.max_row + 1):
                    v = ws.cell(row=r_i, column=col_i).value
                    if v is None:
                        continue
                    w = sum(2 if ord(ch) > 127 else 1 for ch in str(v))
                    if w > max_len:
                        max_len = w
                ws.column_dimensions[get_column_letter(col_i)].width = min(
                    max(max_len + 4, 12), 60)

        # 文件名 = <sheet 名>.xlsx
        fp = os.path.join(out_dir, "%s.xlsx" % name)
        n2 = 1
        while os.path.exists(fp):
            n2 += 1
            fp = os.path.join(out_dir, "%s(%d).xlsx" % (name, n2))
        try:
            wb.save(fp)
        except Exception as e:
            if on_log:
                try:
                    on_log("  ✗ 写出「%s」失败：%r" % (name, e))
                except Exception:
                    pass
            continue
        out_files.append(fp)

        if on_log:
            try:
                on_log("  · 已生成「%s.xlsx」：%d 个账套，共 %d 行" % (
                    name, len(segments), sum(len(s) for _, s in segments)))
            except Exception:
                pass

    if not out_files:
        raise RuntimeError("没有可导出的供应商数据")
    return out_files


# ---------------------------------------------------------------- 对外指令

def handle_rd_export_supplier(params, ctx):
    """按供应商拆分导出（用上次 rd_clean 的清洗结果，不重新读文件）。

    params:
        suppliers: 要导出的供应商全名列表（原版是下拉里勾中的那些）
        out_dir:   输出目录（省略 = 用上次 rd_clean 的目录）
    """
    global _LAST_BUCKET
    bucket = params.get("_bucket", _LAST_BUCKET)
    if not bucket or not any(v is not None and not v.empty for v in bucket.values()):
        raise ValueError("请先点「开始清洗」生成清洗结果，再按供应商导出")

    suppliers = [str(s).strip() for s in (params.get("suppliers") or []) if str(s).strip()]
    if not suppliers:
        raise ValueError("请至少选择一个供应商")

    out_dir = params.get("out_dir") or ""
    if not out_dir:
        raise ValueError("请先指定输出目录")

    ctx.log("按供应商导出 %d 个：%s" % (
        len(suppliers), "、".join(suppliers[:8]) + ("…" if len(suppliers) > 8 else "")))
    ctx.progress(20, "正在按供应商拆分…")
    files = export_by_supplier(bucket, out_dir, suppliers, on_log=ctx.log)
    ctx.progress(100, "完成")
    return {"ok": True, "files": files, "count": len(files), "out_dir": out_dir}


def handle_rd_list_excel(params, ctx):
    """把「文件 / 目录」摊平成 xlsx 列表（复刻原版 po_add_dir / _po_add 的口径）。

    ★ 两个刻意的口径，别改成「递归 + 更多后缀」：
      ① **不递归**（原版是 `os.listdir`）。`D://工作//每周研发订单处理//原始数据`
         下面按周分子目录（260826 / 260831 …），递归会把往期数据一起捞进来。
      ② 只认 `.xlsx / .xls`、跳过 `~$` 开头的临时文件（同原版）。
      显式传进来的**单个文件**不按后缀过滤（文件对话框已经筛过，
      拖进来的路径原版也是照收）。
    """
    out, seen = [], set()
    for p in params.get("paths") or []:
        p = str(p or "")
        if not p:
            continue
        if os.path.isdir(p):
            try:
                names = sorted(os.listdir(p))
            except Exception as e:
                ctx.log(f"读取目录失败：{p} —— {e}", "warn")
                continue
            cand = [os.path.join(p, n) for n in names]
            only_ok_ext = True
        else:
            cand = [p]
            only_ok_ext = False
        for f in cand:
            if not os.path.isfile(f):
                continue
            base = os.path.basename(f)
            if base.startswith("~$"):
                continue
            if only_ok_ext and not base.lower().endswith((".xlsx", ".xls")):
                continue
            key = os.path.normcase(os.path.abspath(f))
            if key in seen:
                continue
            seen.add(key)
            out.append(f)
    return {"files": out, "count": len(out)}


# ---------------------------------------------------------------- 设置持久化
# 对应原版外壳的 `self.po_files` / `self.var_po_out`（存 toolbox_config.json）：
#   启动时把上次选过的文件列表读回来（**只保留还在磁盘上的**），输出目录也记住。
# 键名沿用原版的 `po_files` / `po_out_dir`，方便用户从 Python 线迁移配置。

SETTINGS_NAME = "rd_source_config.json"

DEFAULT_RD_SETTINGS = {"po_files": [], "input_roots": {}, "po_out_dir": ""}


def _settings_path():
    return str(data_dir() / SETTINGS_NAME)


def handle_rd_settings(params, ctx):
    """研发订单清洗页的设置读写（action: load / save）。"""
    action = (params.get("action") or "load").lower()
    path = _settings_path()

    if action == "load":
        data = dict(DEFAULT_RD_SETTINGS)
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    saved = json.load(f)
                data.update({k: v for k, v in saved.items() if k in DEFAULT_RD_SETTINGS})
            except Exception as e:
                ctx.log(f"设置读取失败（用默认值）：{e}", "warn")
        # 原版口径：只把**还在磁盘上**的文件带回来，消失的静默丢掉
        kept = [p for p in (data.get("po_files") or []) if isinstance(p, str) and os.path.isfile(p)]
        dropped = len(data.get("po_files") or []) - len(kept)
        if dropped:
            ctx.log(f"上次选择的文件里有 {dropped} 个已不在磁盘上，已忽略")
        data["po_files"] = kept
        return {"settings": data, "path": path}

    if action == "save":
        incoming = params.get("settings") or {}
        cur = dict(DEFAULT_RD_SETTINGS)
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    cur.update(json.load(f))
            except Exception:
                pass
        for k in ("po_files", "po_out_dir", "input_roots"):
            if k in incoming:
                cur[k] = incoming[k]
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, "w", encoding="utf-8") as f:
                json.dump(cur, f, ensure_ascii=False, indent=2)
        except Exception as e:
            raise RuntimeError(f"设置保存失败：{e}") from e
        return {"ok": True, "path": path}

    raise ValueError(f"未知的 action：{action}")
