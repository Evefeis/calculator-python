# -*- coding: utf-8 -*-
"""BOM 成本核算 —— 引擎侧实现（对应 Python 线 `account_v2.9.3.py` 的 GUI 编排）。

业务算法**一行不改**，全部来自 `工具源码/account_v2.9.3.py`（单一真源）：
    inspect_excel_all_sheets() / load_multi_price_dicts()
    process_excel_auto()  → 内部再调 clean_sheet_system_bom / clean_sheet_manual_bom
                            / flatten_if_indented / build_overview_sheet

本文件只做四件事：
    1. 拆掉 GUI（文件对话框 / 进度条 / 结果弹窗 / 列映射下拉）
    2. 把 `_LOG_CALLBACK['fn']` 接到协议日志上
    3. 把「取消」接进来（文件粒度安全点；单文件内部靠 Rust 侧超时强杀兜底）
    4. 把 GUI 里那段编排逻辑（`_worker_process` L4631-4671）按原样复现

★ USD 折算的两条口径**原样保留、绝不合并**（v2.9.3 定稿，见模块 docstring）：
    · BOM 表「币种=USD」的行：数值本就是人民币 → 只 ×1.13（补税）
    · 价格参考库里带 USD/$ 的价：是美元原价 → ×汇率 ×1.13
  两者都写死在业务源码里，引擎侧不参与、也没有开关。

配色口径（Excel 里真实写入的，Web 预览要还原）：
    #FFFF00 已取用替代料/关联标准料   #FFA500 全库未匹配价格(待核准)
    #BDD7EE PCBA 及其下级            #FFFFFF 已补价/原价保留(不标绿)
"""

from collections import OrderedDict
from datetime import datetime, timedelta, timezone
import os
import re

from loader import load_module
from protocol import ensure_workbook, jsonable

CURRENCY_MOD = None

LEGEND = [
    {"color": "#FFFF00", "text": "已取用替代料/关联标准料"},
    {"color": "#FFA500", "text": "全库未匹配价格(待核准)"},
    {"color": "#BDD7EE", "text": "PCBA 及其下级"},
    {"color": "#FF0000", "text": "无下级的 PCBA 或取委外价的无下级线束"},
    {"color": "#FFFFFF", "text": "已补价/原价保留(不标绿)"},
]

_OPTION_RE = re.compile(r"^\[([A-Z]+)\]\s*(.*)$")

INSPECT_MAX_COLS = 80          # 探表时最多看多少列（防宽表拖慢探表）
BOM_CHECK_ROW = 38             # 与业务源码一致：第 38 行含「子项类型」即系统 BOM


def _mod():
    """惰性加载成本核算模块（首次调用时才 import openpyxl/PIL 等）。"""
    global CURRENCY_MOD
    if CURRENCY_MOD is None:
        CURRENCY_MOD = load_module("wb_cost", "account_v2.9.3.py")
    return CURRENCY_MOD


def _inspect_sheets(m, path, max_rows=25, bom_check_row=BOM_CHECK_ROW):
    """自建探表（**不用 read_only**）。

    ⚠️ 为什么不用模块自带的 `inspect_excel_all_sheets`：
        它走 `read_only=True`，而 ERP 导出的 BOM / 采购单这批工作簿的
        **dimension 元数据是坏的**（声明成 A1）。openpyxl 的只读模式按声明范围读，
        于是拿回来一张 1×1 的空表 —— 列识别、手工 BOM 预览全部落空
        （Python 线 GUI 对这些文件是同样表现，用户只能全部手填列字母）。
        这里改成非只读加载，再套用模块**同一套**算法（`_build_sheet_info`），
        列识别才真的可用。业务口径没有任何改动，改的只是"怎么看表"。
    """
    import openpyxl

    result = {"sheet_order": [], "sheets": {}}
    if not path or not os.path.exists(path):
        return result

    read_until = max(int(max_rows), int(bom_check_row))
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        for sn in wb.sheetnames:
            result["sheet_order"].append(sn)
            try:
                ws = wb[sn]
                ncol = min(int(ws.max_column or 0), INSPECT_MAX_COLS)
                raw_rows, cell_objects = [], []
                for r in range(1, min(int(ws.max_row or 0), read_until) + 1):
                    cells = [ws.cell(row=r, column=c) for c in range(1, ncol + 1)]
                    cell_objects.append(cells)
                    raw_rows.append([c.value for c in cells])
                result["sheets"][sn] = m._build_sheet_info(
                    raw_rows, cell_objects, bom_check_row)
            except Exception as e:
                result["sheets"][sn] = {
                    "col_letters": [], "raw_rows": [], "dropdown_options": [],
                    "auto_code": "", "auto_price": "", "auto_amount": "",
                    "code_col": "", "price_col": "", "amount_col": "",
                    "bom_type": "manual", "error": str(e),
                }
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return result


def _labels_from_options(options):
    """把 `[A] 料品编码` 这种下拉项解析成 {'A': '料品编码'}。"""
    out = {}
    for opt in options or []:
        m = _OPTION_RE.match(str(opt))
        if m:
            out[m.group(1)] = m.group(2)
    return out


def _sheet_payload(name, info):
    labels = _labels_from_options(info.get("dropdown_options"))
    cols = []
    for let in info.get("col_letters") or []:
        cols.append({"let": let, "label": labels.get(let, "")})
    return {
        "name": name,
        "bom_type": info.get("bom_type") or "manual",
        "cols": cols,
        # ★ 必须过一遍 jsonable：raw_rows 是 openpyxl 的**原始**单元格值，系统 BOM
        #   里带「日期」列时是 datetime，直接回传会让协议层序列化当场失败
        #   （前端只看到「探表失败」）。二供 / RD 早就是这么做的，成本页这里原来漏了。
        "rows": [[jsonable(v) for v in row] for row in (info.get("raw_rows") or [])],
        "code_let": info.get("code_col") or "",
        "price_let": info.get("price_col") or "",
        "amount_let": info.get("amount_col") or "",
        "options": info.get("dropdown_options") or [],
    }


# ------------------------------------------------------------------ 探表

def handle_cost_inspect(params, ctx):
    """探一份 BOM：每个 sheet 的类型 / 列映射 / 手工 BOM 预览（表头 + 7 行）。

    对应 GUI 的 `_preview_sheet_impl` + `_load_bom_files_worker`。
    """
    m = _mod()
    path = params.get("path") or ""
    ensure_workbook(path)          # 中文提示：文件不存在 / .xls / csv 之类

    ctx.log(f"探表：{os.path.basename(path)}")
    insp = _inspect_sheets(m, path, max_rows=25, bom_check_row=BOM_CHECK_ROW)

    sheets = []
    for sn in insp.get("sheet_order") or []:
        info = (insp.get("sheets") or {}).get(sn)
        if not info:
            continue
        sheets.append(_sheet_payload(sn, info))

    return {"path": path, "name": os.path.basename(path), "sheets": sheets}


def handle_cost_prices(params, ctx):
    """仅流式读取选中工作表的样本行，保留原列识别规则。"""
    import openpyxl

    m = _mod()
    path = params.get("path") or ""
    ensure_workbook(path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        order = wb.sheetnames
        active = wb.active.title if wb.active is not None else ""
        want = params.get("sheet") or active or order[0]
        if want not in order:
            raise ValueError(f"找不到工作表「{want}」")
        ws = wb[want]
        # ERP exports can carry an incorrect A1 dimension. Reading to explicit
        # sample bounds avoids an extra scan of the entire worksheet.
        ws.reset_dimensions()
        cells = list(ws.iter_rows(max_row=BOM_CHECK_ROW, max_col=INSPECT_MAX_COLS))
        info = m._build_sheet_info([[cell.value for cell in row] for row in cells],
                                   cells, BOM_CHECK_ROW)
    finally:
        wb.close()
    labels = _labels_from_options(info.get("dropdown_options"))
    cols = [{"let": L, "label": labels.get(L, "")} for L in (info.get("col_letters") or [])]
    headers = [column["label"] for column in cols]
    code_index = m._price_field_column(headers, (
        "料号编码", "料品编码", "物料编码", "U9", "料号", "物料编号", "料品编号",
        "物料代码", "物料号", "存货编码",
    ))
    auto_code = info.get("code_col") or ""
    if code_index is not None:
        auto_code = cols[code_index]["let"]

    return {
        "path": path,
        "name": os.path.basename(path),
        "sheet": want,
        "sheets": order,
        "active": active,
        "cols": cols,
        # 价格库里也可能有日期列（生效日期 / 报价日期），同 _sheet_payload 的道理
        "rows": [[jsonable(v) for v in row] for row in (info.get("raw_rows") or [])],
        # 对应 GUI add_price_db 里的 auto_c / auto_p 默认值
        "auto_code": auto_code,
        "auto_price": info.get("price_col") or "",
        "options": info.get("dropdown_options") or [],
    }


# ------------------------------------------------------------------ 核算

def _collect_excel_paths(paths):
    """把「文件 / 文件夹」混合列表摊平成 xlsx 列表（复刻 GUI `_collect_excel_paths`）。"""
    out = []
    exts = (".xlsx", ".xlsm", ".xls")
    for p in paths or []:
        if not p:
            continue
        if os.path.isdir(p):
            for root, _dirs, files in os.walk(p):
                for f in sorted(files):
                    if f.lower().endswith(exts) and not f.startswith("~$"):
                        out.append(os.path.join(root, f))
        elif os.path.isfile(p):
            out.append(p)
    # 去重且保持顺序
    seen, uniq = set(), []
    for p in out:
        k = os.path.normcase(os.path.abspath(p))
        if k not in seen:
            seen.add(k)
            uniq.append(p)
    return uniq


def handle_cost_list_excel(params, ctx):
    """把「文件 / 文件夹」混合列表摊平成 xlsx 列表（前端添加文件夹时用）。

    复刻 Python 线 `_collect_excel_paths`：目录递归收 xlsx/xls/xlsm，忽略 ~$ 临时文件。
    """
    files = _collect_excel_paths(params.get("paths"))
    return {"files": files, "count": len(files)}


# Per-engine memory cache. The source workbook remains authoritative.
_PRICE_CACHE = OrderedDict()
_PRICE_CACHE_LIMIT = 8


def _price_file_stamp(path):
    stat = os.stat(path)
    return (stat.st_size, stat.st_mtime_ns, stat.st_ctime_ns, stat.st_ino)


def _load_price_libraries(m, configs, usd_rate, ctx):
    libraries = []
    for i, config in enumerate(configs):
        ctx.check_cancel()
        path = config.get("path") or ""
        name = os.path.basename(path)
        ctx.progress_span(2, 15, i, len(configs), f"正在加载价格库：{name}")
        code = m.parse_col_letter(config.get("code_col", ""))
        price = m.parse_col_letter(config.get("price_col", ""))
        if not code or not price or code == price:
            ctx.log(f"⚠ {name}：料号列和价格列未配置或相同，本次跳过该参考库", "warn")
            continue
        try:
            stamp = _price_file_stamp(path)
        except OSError:
            ctx.log(f"⚠ {name}：找不到或无法访问价格库", "warn")
            continue
        key = (_path_key(path), config.get("sheet") or "", code, price, usd_rate, stamp)
        entry = _PRICE_CACHE.get(key)
        reused = entry is not None
        if reused:
            _PRICE_CACHE.move_to_end(key)
        else:
            m._LOG_CALLBACK["fn"] = ctx.log_cb()
            try:
                loaded = m.load_multi_price_dicts([config], usd_rate=usd_rate)
            finally:
                m._LOG_CALLBACK["fn"] = None
            if not loaded:
                ctx.log(f"⚠ {name}：参考库读取失败，本次跳过", "warn")
                continue
            entry = loaded[0]
            try:
                unchanged = _price_file_stamp(path) == stamp
            except OSError:
                unchanged = False
            if not unchanged:
                ctx.log(f"⚠ {name}：读取期间文件发生变化，请保存后重试", "warn")
                continue
        count = len(entry["map"])
        if not count:
            ctx.log(f"⚠ {name} · {entry['sheet']}：{code} / {price} 列没有可用的料号和价格，请检查映射", "warn")
            continue
        if not reused:
            _PRICE_CACHE[key] = entry
            while len(_PRICE_CACHE) > _PRICE_CACHE_LIMIT:
                _PRICE_CACHE.popitem(last=False)
        libraries.append(entry)
        ctx.log(f"  · {name} · {entry['sheet']} → {count} 条料号" + ("（复用已读取数据）" if reused else ""))
    return libraries


def handle_cost_half_products(params, ctx):
    import openpyxl

    m = _mod()
    sheets = params.get("sheets") or {}
    col_map = params.get("col_map") or {}
    col_map_by_file = params.get("col_map_by_file") or {}
    result = []
    for path, selected in sheets.items():
        if not selected:
            continue
        ctx.check_cancel()
        ensure_workbook(path)
        wb = openpyxl.load_workbook(path)
        try:
            for sheet in selected:
                ctx.check_cancel()
                groups = m.inspect_half_products(wb[sheet], col_map_by_file.get(path, col_map).get(sheet, {}))
                if groups:
                    result.append({"path": path, "name": os.path.basename(path), "sheet": sheet, "groups": groups})
        finally:
            wb.close()
    return {"worksheets": result}


def handle_cost_clean(params, ctx):
    """成本核算主流程。


    params:
        files:        [BOM 文件或目录]（支持多份，逐文件独立核算）
        out_dir:      输出目录（缺失则报错）
        price_dbs:    [{"path","code_col","price_col"}] 按优先级从上到下
        usd_rate:     美元汇率（默认 7.20）
        keep_all_prices / keep_lowest / make_summary:  三个处理选项
        sheets:       {BOM路径: [sheet名,...]}  未勾选的文件会被跳过（与 GUI 一致）
        col_map:      {sheet名: {"code_let","price_let","amount_let"}}（手工 BOM 列映射）
        names:        {BOM路径: 显示名}（可选）
    """
    m = _mod()
    files = _collect_excel_paths(params.get("files"))
    out_dir = params.get("out_dir") or ""
    price_dbs = params.get("price_db_list") or []
    usd_rate = float(params.get("usd_rate") or 7.20)
    keep_all_prices = bool(params.get("keep_all_prices"))
    keep_lowest = bool(params.get("keep_lowest"))
    make_summary = bool(params.get("make_summary"))
    # 输出「品类」列（默认关）。关掉时在核算完成后把自动新建的那一列摘掉 ——
    # 见 `_drop_category_col`：不动源算法，源脚本仍与 Python 线逐字节一致。
    output_category = bool(params.get("output_category"))
    source_info = bool(params.get("source_info"))
    source_time = bool(params.get("source_time"))
    alternate_price = bool(params.get("alternate_price"))
    export_sources = bool(params.get("export_sources"))
    bom_date_prefix = bool(params.get("bom_date_prefix"))
    source_date_prefix = bool(params.get("source_date_prefix"))
    date_prefix = datetime.now(timezone(timedelta(hours=8))).strftime("%y%m%d-")
    sheets_of = params.get("sheets") or {}
    half_product_choices = params.get("half_product_choices")
    col_map = params.get("col_map") or {}
    col_map_by_file = params.get("col_map_by_file") or {}

    if not files:
        raise ValueError("没有指定 BOM 文件（或目录里没有 Excel）")
    if not out_dir:
        raise ValueError("没有指定输出目录")

    # ---- 1) 价格参考库：一次性加载，所有 BOM 复用（同 GUI L4633）----
    ctx.progress(2, "正在加载价格参考库…")
    ctx.check_cancel()
    if price_dbs:
        ctx.log(f"价格参考库 {len(price_dbs)} 份，按列表顺序优先匹配")
    else:
        ctx.log("⚠ 未挂价格参考库：所有标准行都会标橙（待核准），成本列不会补价", "warn")

    multi_dbs = _load_price_libraries(m, price_dbs, usd_rate, ctx)
    if price_dbs and not multi_dbs:
        ctx.log("⚠ 本次没有可用的价格参考库，请查看上面的工作表和列映射提示", "warn")

    from cost_substitutes import load_lookup_map
    sub_lookup, sub_meta = load_lookup_map()
    if sub_lookup:
        ctx.log(f"已载入本地电子料替代料库：{sub_meta['source']}（{sub_meta['group_count']} 组 · {sub_meta['code_count']} 个料号）")

    # ---- 2) 逐文件核算（同 GUI L4646-4682）----
    os.makedirs(out_dir, exist_ok=True)
    total = len(files)
    results, errors, skipped = [], [], []
    input_paths = {_path_key(path) for path in files}
    input_paths.update(_path_key(db["path"]) for db in price_dbs if db.get("path"))
    from output_policy import staged_name
    reserved_names = set()
    output_names = {}
    for path in files:
        name = _dated_name(os.path.basename(path), date_prefix, bom_date_prefix)
        output_names[path] = staged_name(os.path.join(params["_folder_for"](path), name), reserved_names)
    protected_paths = input_paths | {_path_key(name)
                                     for name in output_names.values()}
    written_paths = set()
    t0 = ctx.elapsed()

    for idx, file_path in enumerate(files, start=1):
        name = os.path.basename(file_path)
        ctx.progress_span(15, 98, idx - 1, total, f"正在核算：{name}")
        ctx.check_cancel()

        own_sheets = sheets_of.get(file_path) or []
        if not own_sheets:
            skipped.append(f"{name}（未勾选任何 Sheet）")
            ctx.log(f"⚠ 跳过（未勾选任何 Sheet）：{name}", "warn")
            continue

        output_path = output_names[file_path]
        output_name = os.path.basename(output_path)
        output_key = _path_key(output_path)
        if output_key in input_paths or output_key in written_paths:
            skipped.append(f"{name}（输出名与输入文件或本批结果冲突）")
            ctx.log(f"⚠ 跳过：输出名会覆盖输入文件或本批结果 —— {output_name}", "warn")
            continue

        ctx.log(f"[{idx}/{total}] {name} → 核算 {len(own_sheets)} 张 sheet")

        # 把业务模块的日志钩到协议上（模块内部从工作线程调用，Emitter 自带锁）
        m._LOG_CALLBACK["fn"] = ctx.log_cb()
        try:
            file_trace = m.process_excel_auto(
                file_path, output_path,
                list(own_sheets), multi_dbs, col_map_by_file.get(file_path, col_map),
                keep_all_prices, keep_lowest, make_summary,
                source_info=source_info, source_time=source_time, alternate_price=alternate_price,
                export_sources=export_sources,
                half_product_choices=None if half_product_choices is None else half_product_choices.get(file_path, {}),
            )
        except PermissionError as e:
            errors.append(f"{name}：文件被 Excel/WPS 占用（{e}）")
            ctx.log(f"✗ {name} 被占用，跳过 —— 请关闭该文件后重试", "warn")
            continue
        except Exception as e:
            errors.append(f"{name}：{e}")
            ctx.log(f"✗ {name} 核算失败 —— {e}", "warn")
            continue
        finally:
            m._LOG_CALLBACK["fn"] = None

        # 电子料（料号 1 开头）标橙无价行：用本地替代料库按组内顺序兜底查价，填价后保持橙底
        if sub_lookup and multi_dbs:
            _apply_electronic_substitutes(
                m, output_path, own_sheets, multi_dbs, sub_lookup,
                file_trace, ctx,
            )

        # 不要把「品类」列带出去（默认行为，用户要求）
        if not output_category and not make_summary:
            _drop_category_col(output_path, own_sheets, file_path, ctx)
        elif not output_category and make_summary:
            ctx.log("  · 已生成「总览」，品类列保留（总览金额按它 SUMIF 汇总）", "info")

        written_paths.add(output_key)
        price_trace = None
        if file_trace is not None:
            try:
                source_name = _dated_name(name, date_prefix, source_date_prefix)
                trace_path = _write_price_trace(output_path, source_name, file_trace, protected_paths)
                price_trace = {"output_path": trace_path, "sheets": ["核价来源明细"]}
                ctx.log(f"  ✓ {name} 来源信息（{len(file_trace)} 条）→ {trace_path}")
            except Exception as e:
                errors.append(f"{name} 来源信息导出失败：{e}")
                ctx.log(f"✗ {name} 来源信息导出失败：{e}", "warn")
        out_sheets = _read_out_sheets(m, output_path)
        results.append({
            "input": file_path,
            "input_name": name,
            "output_path": output_path,
            "output_name": output_name,
            "price_trace": price_trace,
            "sheets": out_sheets,
            "has_summary": any(str(s).startswith("总览") for s in out_sheets),
        })
        ctx.log(f"  ✓ {name} 完成 → {output_path}")

    ctx.progress(100, "完成")
    return {
        "ok": bool(results),
        "files": results,
        "errors": errors,
        "skipped": skipped,
        "price_dbs": [db.get("name") for db in multi_dbs],
        "usd_rate": usd_rate,
        "options": {
            "keep_all_prices": keep_all_prices,
            "keep_lowest": keep_lowest,
            "make_summary": make_summary,
            "output_category": output_category,
            "source_info": source_info,
            "source_time": source_time,
            "alternate_price": alternate_price,
            "export_sources": export_sources,
            "bom_date_prefix": bom_date_prefix,
            "source_date_prefix": source_date_prefix,
        },
        "seconds": round(ctx.elapsed() - t0, 2),
        "legend": LEGEND,
    }


def _path_key(path):
    return os.path.normcase(os.path.realpath(path))


def _dated_name(name, date_prefix, enabled):
    return date_prefix + name if enabled and not name.startswith(date_prefix) else name


def _write_price_trace(bom_path, source_name, rows, protected_paths):
    from tempfile import NamedTemporaryFile
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    fields = (
        ("code", "料号", 21), ("role", "价格角色", 12), ("source", "价格来源", 40),
        ("order_id", "订单号", 22), ("order_date", "下单时间", 22),
        ("quantity", "采购数量", 14), ("unit", "单位", 12), ("supplier", "供应商", 32),
        ("buyer", "业务员/采购员", 20),
        ("price", "含税单价（元）", 18), ("request_id", "请购单号", 22), ("request_date", "请购时间", 22),
        ("sheet", "来源工作表", 22), ("row", "来源行号", 12),
        ("raw_price", "来源原价", 18), ("currency", "原币种", 12),
        ("bom", "核价结果文件", 46), ("bom_sheet", "结果工作表", 22), ("bom_row", "结果行号", 12),
    )
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "核价来源明细"
    ws.append([label for _, label, _ in fields])
    for i, (_, _, width) in enumerate(fields, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
        ws.cell(1, i).font = Font(bold=True, color="FFFFFF")
        ws.cell(1, i).fill = PatternFill("solid", fgColor="315879")
    date_format = _mod()._price_date_format
    out_dir, bom_name = os.path.split(bom_path)
    stem = os.path.splitext(source_name)[0]
    for row_number, row in enumerate(rows, 2):
        ws.append([bom_name if key == "bom" else row.get(key) for key, _, _ in fields])
        for col, (key, _, _) in enumerate(fields, 1):
            cell = ws.cell(row_number, col)
            if isinstance(cell.value, str):
                cell.data_type = "s"
            if key in ("order_date", "request_date"):
                cell.number_format = date_format(cell.value)
            if key == "price" and isinstance(cell.value, (int, float)):
                cell.number_format = "0.0000"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    # Windows rename will fail rather than replace a previously exported report.
    with NamedTemporaryFile(dir=out_dir, suffix=".xlsx", delete=False) as temp:
        temporary_path = temp.name
    try:
        wb.save(temporary_path)
        suffix = 1
        while True:
            report_stem = stem if suffix == 1 else f"{stem}（{suffix}）"
            output_path = os.path.join(out_dir, f"{report_stem}-来源信息.xlsx")
            if _path_key(output_path) in protected_paths or os.path.exists(output_path):
                suffix += 1
                continue
            try:
                os.rename(temporary_path, output_path)
                return output_path
            except FileExistsError:
                suffix += 1
    finally:
        wb.close()
        if os.path.exists(temporary_path):
            os.unlink(temporary_path)


def _apply_electronic_substitutes(m, output_path, sheet_names, multi_dbs, sub_lookup, file_trace, ctx):
    """成本核算收尾兜底：标橙且无价的电子料（料号 1 开头），按替代组从上到下依次查订单库补价，保留橙底。"""
    from copy import copy
    import openpyxl
    from openpyxl.styles import PatternFill
    from openpyxl.utils import get_column_letter

    orange_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

    # 为每个价格库准备大写索引兜底，兼容大小写差异
    upper_keys = []
    for db in multi_dbs:
        mp = db.get("map") or {}
        upper_keys.append({str(k).strip().upper(): k for k in mp.keys()})

    def lookup_any_case(code_upper):
        price, idx = m._lookup_reference_price(multi_dbs, code_upper)
        if price is not None:
            return price, idx, code_upper
        for idx, umap in enumerate(upper_keys):
            raw_key = umap.get(code_upper)
            if raw_key is not None:
                p = (multi_dbs[idx].get("map") or {}).get(raw_key)
                if p is not None:
                    return p, idx, raw_key
        return None, None, None

    def is_orange(cell):
        fill = cell.fill
        if not fill or fill.fill_type != "solid" or not fill.fgColor:
            return False
        if fill.fgColor.type != "rgb":
            return False
        return str(fill.fgColor.rgb or "").upper().endswith("FFA500")

    def is_numeric(val):
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            return True
        if isinstance(val, str):
            try:
                float(val.strip())
                return True
            except ValueError:
                return False
        return False

    wb = openpyxl.load_workbook(output_path)
    filled_total = 0
    still_missing = 0
    try:
        target_sheets = [sn for sn in (sheet_names or wb.sheetnames) if sn in wb.sheetnames]
        for sn in target_sheets:
            ws = wb[sn]
            if ws.max_row < 2:
                continue
            header_row = m.find_actual_header_row(ws)
            if not header_row or header_row >= ws.max_row:
                continue
            headers = {c: str(ws.cell(header_row, c).value or "").strip() for c in range(1, ws.max_column + 1)}
            by_name = {v: c for c, v in headers.items() if v}

            code_col = m.find_code_column_by_rules(ws, header_row=header_row)
            if not code_col:
                for kw in ("物料编码", "料品编码", "子项编码", "存货编码", "料号", "物料代码"):
                    code_col = next((c for c, h in headers.items() if "替代" not in h and kw in h), None)
                    if code_col:
                        break
            price_col = by_name.get("含税单价") or by_name.get("原币含税单价") or by_name.get("单价")
            amount_col = by_name.get("价税合计") or by_name.get("原币价税合计") or by_name.get("金额")
            if not code_col or not price_col:
                continue

            qty_col = None
            for qk in ("实际用量", "单机用量", "单套用量", "用量", "数量", "标准用量"):
                if qk in by_name:
                    qty_col = by_name[qk]
                    break
            paths, _ = m._cost_paths(ws, header_row, ws.max_row, code_col, qty_col)

            src_col = by_name.get("价格来源")
            buyer_col = by_name.get(getattr(m, "PRICE_BUYER_HEADER", "业务员/采购员"))
            date_col = by_name.get(getattr(m, "PRICE_SOURCE_DATE_HEADER", "价格来源下单时间"))
            alt_price_col = by_name.get("备选含税单价")
            alt_src_col = by_name.get("备选价格来源")
            alt_date_col = by_name.get("备选价格来源下单时间")
            alt_diff_col = by_name.get("价差（采用−备选）")

            for r in range(header_row + 1, ws.max_row + 1):
                price_cell = ws.cell(r, price_col)
                if m.has_value(price_cell.value, None) or not is_orange(price_cell):
                    continue
                code = str(ws.cell(r, code_col).value or "").strip().upper()
                if not code.startswith("1"):
                    continue
                candidates = sub_lookup.get(code)
                if not candidates:
                    still_missing += 1
                    continue

                hit = None
                for cand in candidates:
                    if cand == code:
                        continue
                    p, db_idx, matched_key = lookup_any_case(cand)
                    if p is not None:
                        hit = (cand, p, db_idx, matched_key)
                        break

                if not hit:
                    still_missing += 1
                    continue

                sub_code, sub_price, db_idx, matched_key = hit
                db = multi_dbs[db_idx]
                record = (db.get("records") or {}).get(matched_key) or {
                    "price": sub_price,
                    "order_date": (db.get("order_dates") or {}).get(matched_key),
                }
                sub_source = f"替代料({sub_code}) · {db['name']}"

                # 填入替代料价格并保持橙底
                price_cell.value = sub_price
                price_cell.fill = copy(orange_fill)

                if amount_col:
                    amt_cell = ws.cell(r, amount_col)
                    if is_orange(amt_cell):
                        amt_cell.value = m._cost_formula(ws, r, qty_col, price_col, paths)
                        amt_cell.fill = copy(orange_fill)

                # 若勾选了来源 / 备选价输出列，一并回填
                date_fmt = m._price_date_format
                if src_col:
                    ws.cell(r, src_col).value = sub_source
                if buyer_col and record.get("buyer") is not None:
                    bcell = ws.cell(r, buyer_col)
                    bcell.value = record.get("buyer")
                    if isinstance(bcell.value, str):
                        bcell.data_type = "s"
                if date_col and record.get("order_date") is not None:
                    dcell = ws.cell(r, date_col)
                    dcell.value = record.get("order_date")
                    dcell.number_format = date_fmt(dcell.value)

                alternate = None
                if any((alt_price_col, alt_src_col, alt_date_col, alt_diff_col)) or file_trace is not None:
                    alternate = m._next_reference_price(multi_dbs, db_idx, matched_key, record)
                if alternate:
                    if alt_price_col:
                        c = ws.cell(r, alt_price_col)
                        c.value = alternate["price"]
                        c.number_format = "0.0000"
                    if alt_src_col:
                        ws.cell(r, alt_src_col).value = f"替代料({sub_code}) · {alternate['source']}"
                    if alt_date_col and alternate.get("order_date") is not None:
                        c = ws.cell(r, alt_date_col)
                        c.value = alternate.get("order_date")
                        c.number_format = date_fmt(c.value)
                    if alt_diff_col:
                        c = ws.cell(r, alt_diff_col)
                        c.value = round(sub_price - alternate["price"], 4)
                        c.number_format = "+0.0000;-0.0000;0.0000"

                if file_trace is not None:
                    ctx_row = {"code": code, "bom_sheet": sn, "bom_row": r}
                    file_trace.append({**ctx_row, "role": "替代料采用价", **record, "source": sub_source})
                    if alternate:
                        file_trace.append({
                            **ctx_row, "role": "替代料备选价", **alternate,
                            "source": f"替代料({sub_code}) · {alternate['source']}",
                        })

                filled_total += 1

        if filled_total:
            wb.save(output_path)
    finally:
        wb.close()

    if filled_total or still_missing:
        ctx.log(f"  · 电子料替代料兜底：成功补价 {filled_total} 行（保留橙底），仍无价 {still_missing} 行")


def handle_cost_substitutes(params, ctx):
    """本地电子料替代料库管理：status / import / clear。"""
    from cost_substitutes import clear_substitutes, get_status, import_substitutes

    action = (params.get("action") or "status").lower()
    if action == "status":
        return get_status()
    if action == "import":
        path = params.get("path") or ""
        sheet = params.get("sheet") or None
        if not path:
            raise ValueError("请选择替代料 Excel 文件")
        ctx.progress(15, "正在解析电子料替代料库…")
        meta = import_substitutes(path, sheet)
        ctx.progress(100, "导入完成")
        ctx.log(
            f"电子料替代料库已更新：{meta['source']} · {meta['sheet']} · "
            f"{meta['group_count']} 组（{meta['code_count']} 个料号，跳过删除线 {meta['skipped_strike']} 条）"
        )
        return meta
    if action == "clear":
        meta = clear_substitutes()
        ctx.log("已清空本地电子料替代料库")
        return meta
    raise ValueError(f"未知 action：{action!r}")


def _drop_category_col(path, sheet_names, src_path, ctx):
    """把源脚本自动新建的「品类」列摘掉 —— **不动源算法**。

    `account_v2.9.3.py` 第 10.95 步会无条件给每个处理过的数据表补一列「品类」
    （末尾新建 + 11 类下拉）。用户不需要这列时，在导出后删掉，比改源脚本干净 ——
    改源脚本就和 Python 线对不上了（README 的对账表按 md5 卡着）。

    只删「源表本来没有」的 sheet：源表自带品类列时那是用户自己的数据，不动。
    表头口径照抄源脚本：一般第 1 行，系统 BOM 在第 38 行。
    """
    import openpyxl

    has_in_src = {}
    try:
        swb = openpyxl.load_workbook(src_path, data_only=True)
        try:
            for sn in swb.sheetnames:
                ws = swb[sn]
                r1 = [str(c.value or "").strip() for c in ws[1]]
                has = "品类" in r1
                if not has and ws.max_row >= 38:
                    r38 = [str(c.value or "").strip() for c in ws[38]]
                    has = "品类" in r38
                has_in_src[sn] = has
        finally:
            swb.close()
    except Exception as e:
        ctx.log(f"  · 探测源表品类列失败（本次保留品类列）：{e}", "warn")
        return

    dropped = []
    wb = openpyxl.load_workbook(path)
    try:
        for sn in (sheet_names or wb.sheetnames):
            if sn not in wb.sheetnames or has_in_src.get(sn):
                continue
            ws = wb[sn]
            last = ws.max_column
            if last < 2:
                continue
            if str(ws.cell(row=1, column=last).value or "").strip() != "品类":
                continue
            # 下拉验证指着这一列，先整片摘掉，免得留下悬空引用
            try:
                dvs = ws.data_validations.dataValidation
                for dv in list(dvs):
                    dvs.remove(dv)
            except Exception:
                pass
            ws.delete_cols(last)
            dropped.append(sn)
        if dropped:
            wb.save(path)
    finally:
        wb.close()

    if dropped:
        ctx.log(f"  · 已去掉自动新建的「品类」列（{len(dropped)} 张 sheet）")


def _read_out_sheets(m, path):
    """回读输出文件的 sheet 名（前端做切换预览用）；读不到就返回空。"""
    try:
        import openpyxl

        wb = openpyxl.load_workbook(path, read_only=True)
        try:
            return list(wb.sheetnames)
        finally:
            wb.close()
    except Exception:
        return []


# ------------------------------------------------------------ 设置 / 老配置迁移

SETTINGS_NAME = "toolbox_cost.json"

# Python 线 cleaner_config.json 的键 → 本线设置键
_LEGACY_MAP = {
    "last_bom_input_dir": "bom_dir",
    "last_price_db_dir": "price_dir",
    "last_output_dir": "out_dir",
    "usd_exchange_rate": "usd_rate",
    "price_db_list": "price_dbs",
    "keep_all_prices": "keep_all_prices",
    "keep_lowest_price": "keep_lowest",
    "make_summary": "make_summary",
}

DEFAULT_SETTINGS = {
    "bom_dir": "",
    "price_dir": "",
    "out_dir": "",
    "usd_rate": "7.20",
    "price_dbs": [],
    "keep_all_prices": False,
    "keep_lowest": False,
    "make_summary": False,
    "source_info": False,
    "source_time": False,
    "alternate_price": False,
    "export_sources": False,
    "bom_date_prefix": False,
    "source_date_prefix": False,
}


def _settings_path():
    from loader import data_dir

    return os.path.join(str(data_dir()), SETTINGS_NAME)


def _legacy_candidates():
    """老配置（Python 线 cleaner_config.json）可能在哪 —— 顺序即优先级。"""
    from loader import base_dir, data_dir, src_dir

    cands = [
        os.path.join(str(data_dir()), "cleaner_config.json"),        # 本线实际落盘处
        os.path.join(str(base_dir()), "cleaner_config.json"),        # exe 同级
        os.path.join(str(src_dir()), "cleaner_config.json"),         # 工具源码/
        r"D:\calculator_python\pythonProject1\cleaner_config.json",  # Python 线所在
        os.path.join(os.path.expanduser("~"), "cleaner_config.json"),
    ]
    seen, out = set(), []
    for p in cands:
        k = os.path.normcase(os.path.abspath(p))
        if k not in seen:
            seen.add(k)
            out.append(p)
    return [p for p in out if os.path.exists(p)]


def handle_cost_settings(params, ctx):
    """设置读写 + 老配置迁移。

    action:
        load    → 读本线设置（不存在则返回默认值）
        save    → 写本线设置（只接受已知键）
        import  → 读 Python 线 cleaner_config.json 并映射成本线设置
                  （path 省略时按 _legacy_candidates 顺序找）
    """
    import json

    action = (params.get("action") or "load").lower()
    path = _settings_path()

    if action == "import_databases":
        from legacy_databases import import_databases
        return import_databases(params, _legacy_candidates(), path,
                                ("price_db_list", "price_dbs"), "price_dbs")

    if action == "load":
        data = dict(DEFAULT_SETTINGS)
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    saved = json.load(f)
                data.update({k: v for k, v in saved.items() if k in DEFAULT_SETTINGS})
            except Exception as e:
                ctx.log(f"设置读取失败（用默认值）：{e}", "warn")
        return {"settings": data, "path": path}

    if action == "save":
        incoming = params.get("settings") or {}
        cur = dict(DEFAULT_SETTINGS)
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    cur.update(json.load(f))
            except Exception:
                pass
        cur.update({k: v for k, v in incoming.items() if k in DEFAULT_SETTINGS})
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, "w", encoding="utf-8") as f:
                json.dump(cur, f, ensure_ascii=False, indent=2)
        except Exception as e:
            raise RuntimeError(f"设置保存失败：{e}") from e
        return {"settings": cur, "path": path}

    if action == "import":
        target = params.get("path") or ""
        if not target:
            cands = _legacy_candidates()
            if not cands:
                return {"ok": False, "message": "没找到 cleaner_config.json（可手动指定）"}
            target = cands[0]
        if not os.path.exists(target):
            return {"ok": False, "message": f"文件不存在：{target}"}
        try:
            with open(target, "r", encoding="utf-8") as f:
                legacy = json.load(f)
        except Exception as e:
            return {"ok": False, "message": f"读取失败：{e}"}

        mapped = {}
        for lk, nk in _LEGACY_MAP.items():
            if lk in legacy and legacy[lk] not in (None, ""):
                mapped[nk] = legacy[lk]
        if not mapped:
            return {"ok": False, "message": "该文件里没有可识别的成本核算配置", "path": target}

        ctx.log(f"已从旧配置导入 {len(mapped)} 项：{target}")
        return {"ok": True, "path": target, "settings": mapped,
                "note": "旧配置里的目录/参考库/选项已映射；汇率与选项可再改"}

    raise ValueError(f"未知 action：{action!r}")
