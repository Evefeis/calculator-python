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

import os
import re

from loader import load_module
from protocol import ensure_workbook, jsonable

CURRENCY_MOD = None

LEGEND = [
    {"color": "#FFFF00", "text": "已取用替代料/关联标准料"},
    {"color": "#FFA500", "text": "全库未匹配价格(待核准)"},
    {"color": "#BDD7EE", "text": "PCBA 及其下级"},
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
    """探一份价格参考库：列候选 + 样本数据（对应 GUI 的「表格样本数据透视」）。

    ★ 注意：`load_multi_price_dicts` 读的是 **wb.active（首个工作表）**，
    所以这里默认也落在这个 sheet 上；但允许 params.sheet 指定另一张 ——
    用户要核对「料号列/价格列」到底该填哪个字母时，得能看到真正有数据的那张表。
    """
    import openpyxl

    m = _mod()
    path = params.get("path") or ""
    ensure_workbook(path)          # 中文提示：文件不存在 / .xls / csv 之类

    insp = _inspect_sheets(m, path, max_rows=25)
    order = insp.get("sheet_order") or []
    if not order:
        return {"path": path, "name": os.path.basename(path), "sheet": "",
                "sheets": [], "active": "", "cols": [], "rows": [],
                "auto_code": "", "auto_price": "", "options": []}

    active = ""
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        try:
            active = wb.active.title if wb.active is not None else ""
        finally:
            wb.close()
    except Exception:
        active = ""

    want = params.get("sheet") or active or order[0]
    if want not in order:
        want = order[0]
    info = (insp.get("sheets") or {}).get(want) or {}
    labels = _labels_from_options(info.get("dropdown_options"))
    cols = [{"let": L, "label": labels.get(L, "")} for L in (info.get("col_letters") or [])]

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
        "auto_code": info.get("code_col") or "",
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
    sheets_of = params.get("sheets") or {}
    col_map = params.get("col_map") or {}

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

    try:
        multi_dbs = m.load_multi_price_dicts(price_dbs, usd_rate=usd_rate) if price_dbs else []
    except Exception as e:
        raise RuntimeError(f"价格参考库加载失败：{e}") from e

    for db in multi_dbs:
        ctx.log(f"  · 参考库 {db.get('name')} → 命中 {len(db.get('map') or {})} 条料号")
    if price_dbs and not multi_dbs:
        ctx.log("⚠ 参考库一份都没加载成功（检查料号列/价格列是否指对）", "warn")

    # ---- 2) 逐文件核算（同 GUI L4646-4682）----
    os.makedirs(out_dir, exist_ok=True)
    total = len(files)
    results, errors, skipped = [], [], []
    t0 = ctx.elapsed()

    for idx, file_path in enumerate(files, start=1):
        name = os.path.basename(file_path)
        ctx.progress_span(3, 98, idx - 1, total, f"正在核算：{name}")
        ctx.check_cancel()

        own_sheets = sheets_of.get(file_path) or []
        if not own_sheets:
            skipped.append(f"{name}（未勾选任何 Sheet）")
            ctx.log(f"⚠ 跳过（未勾选任何 Sheet）：{name}", "warn")
            continue

        output_path = os.path.join(out_dir, name)     # 同 GUI：原名直出，无前缀/日期
        if os.path.normcase(output_path) == os.path.normcase(file_path):
            skipped.append(f"{name}（输出目录与源目录相同，跳过以免覆盖源文件）")
            ctx.log(f"⚠ 跳过：输出目录与源文件相同，会覆盖源表 —— {name}", "warn")
            continue

        ctx.log(f"[{idx}/{total}] {name} → 核算 {len(own_sheets)} 张 sheet")

        # 把业务模块的日志钩到协议上（模块内部从工作线程调用，Emitter 自带锁）
        m._LOG_CALLBACK["fn"] = ctx.log_cb()
        try:
            m.process_excel_auto(
                file_path, output_path,
                list(own_sheets), multi_dbs, col_map,
                keep_all_prices, keep_lowest, make_summary,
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

        # 不要把「品类」列带出去（默认行为，用户要求）
        if not output_category and not make_summary:
            _drop_category_col(output_path, own_sheets, file_path, ctx)
        elif not output_category and make_summary:
            ctx.log("  · 已生成「总览」，品类列保留（总览金额按它 SUMIF 汇总）", "info")

        out_sheets = _read_out_sheets(m, output_path)
        results.append({
            "input": file_path,
            "input_name": name,
            "output_path": output_path,
            "output_name": name,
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
        },
        "seconds": round(ctx.elapsed() - t0, 2),
        "legend": LEGEND,
    }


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
