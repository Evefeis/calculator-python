# -*- coding: utf-8 -*-
"""BOM 二供识别 —— 引擎侧实现（对应 Python 线 `BOM二供识别工具.py` 的 `App.on_start`）。

业务算法**一行不改**，全部来自 `工具源码/BOM二供识别工具.py`（单一真源）：
    build_supplier_index() / process_bom() / add_overview_sheet()
    check_bom_columns() / parse_version()
    find_actual_header_row() / scan_header_col() / col_letter_to_index() 等纯函数

本文件只做四件事：
    1. 拆掉 GUI（Listbox / Treeview / 文件对话框 / 进度条 / 结果弹窗）
    2. **复刻** `run_task()` 的编排（业务源码 L1861-1925）—— 因为要在「每份 BOM」
       这个粒度插取消点；它是编排不是算法，算法仍是上面那些函数
    3. 把进度 / 日志接到协议上
    4. 配置落到 `loader.base_dir()`。业务模块的 `CONFIG_FILE` 指向 `BASE_DIR`
       （冻结后是 `_MEIPASS`，只读临时目录），存进去重启就没了 —— 不能直接用

配色口径（Excel 里真实写入的，Web 预览要还原）：
    #FFF3CD 硬件 sheet：判定「否」的行标黄   #DDEBF7 表头   #E2EFDA 总览统计行
    非硬件 sheet **不着色** —— 结论看「备注 / 供应商2」两列
"""

import os

from loader import load_module
from protocol import ensure_workbook
from protocol import jsonable as _jsonable

_MOD = None

INSPECT_MAX_COLS = 80        # 探表最多看多少列（与成本核算同一口径）
LEGEND = [
    {"color": "#FFF3CD", "text": "硬件 sheet：判定「否」的行标黄"},
    {"color": "#DDEBF7", "text": "行标题（表头）底色"},
    {"color": "#E2EFDA", "text": "总览 sheet 统计行"},
    {"color": "#FFFFFF", "text": "非硬件 sheet 不着色：看「备注 / 供应商2」列"},
]


def _mod():
    """惰性加载业务模块（首次调用时才 import openpyxl/业务源码）。"""
    global _MOD
    if _MOD is None:
        _MOD = load_module("wb_second", "BOM二供识别工具.py")
    return _MOD


def _clean_po_list(rows):
    """把前端传来的订单库矩阵整成业务源码要的形态。

    对应 GUI 的 `po_list`：一项 = {'path','code_col','supplier_col','date_col'}。
    """
    out = []
    for d in rows or []:
        if not isinstance(d, dict):
            continue
        p = str(d.get("path") or "").strip()
        if not p:
            continue
        out.append({
            "path": p,
            "code_col": str(d.get("code_col") or "").strip().upper(),
            "supplier_col": str(d.get("supplier_col") or "").strip().upper(),
            "date_col": str(d.get("date_col") or "").strip().upper(),
        })
    return out


# ------------------------------------------------------- 探表（订单表样本透视）
#
# 单元格值 → JSON 的转换统一走 `protocol.jsonable`（单一实现）：
# 这里原先有一份本地 `_jsonable`，与协议层那份口径会漂移，已合并。
# 现在 `_jsonable` 只是个别名，调用点不用改。


def _read_head(path, max_rows, max_cols):
    """读表头区前 N 行（探表用）。

    ★ 先走 `read_only=True`（快）；**只有**拿回「1×1 空表」时才退回非只读。
    ERP 导出的**一部分**工作簿 dimension 元数据是坏的（声明成 A1），openpyxl
    只读模式按声明范围读，就只剩一格 —— 列识别、样本透视全落空（Python 线 GUI
    对这些文件同样表现，用户只能全手填列字母）。但非只读要解析整本（28MB 的
    订单表要十几秒），绝不能默认走。所以：先快后准，按需回退。

    返回 (padded 二维表, 是否走了非只读回退)。
    """
    import openpyxl

    padded = []
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.active
            if ws is not None and (ws.max_row or 0) > 1:
                ncol = min(int(ws.max_column or 0), max_cols)
                nrow = min(int(ws.max_row or 0), max_rows)
                for row in ws.iter_rows(min_row=1, max_row=nrow, max_col=ncol,
                                        values_only=True):
                    r = list(row)[:ncol]
                    r += [None] * (ncol - len(r))
                    padded.append(r)
        finally:
            try:
                wb.close()
            except Exception:
                pass
    except Exception:
        padded = []

    if padded and any(v not in (None, "") for row in padded for v in row):
        return padded, False

    # 回退：非只读（慢，但 dimension 坏的表只有这样才能读到真数据）
    padded = []
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = wb.active
        ncol = min(int(ws.max_column or 0), max_cols)
        nrow = min(int(ws.max_row or 0), max_rows)
        for r in range(1, nrow + 1):
            padded.append([ws.cell(row=r, column=c).value
                           for c in range(1, ncol + 1)])
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return padded, True


def _inspect_excel(m, path, max_rows=25):
    """探一份采购订单表：列候选 + 样本透视 + 自动识别的三列。

    复刻业务模块 `fast_inspect_excel()` 的口径（表头找法与下拉项文案都照抄），
    **只改两处**：表的读法走 `_read_head`（先快后准）；样本行做 JSON 安全化。
    """
    import openpyxl  # noqa: F401  (保留：模块内其它处也会用到)
    from openpyxl.utils import get_column_letter

    empty = {"cols": [], "options": [], "rows": [], "header_row": 0,
             "auto_code": "", "auto_sup": "", "auto_date": ""}
    if not path or not os.path.exists(path):
        return empty

    padded, used_fallback = _read_head(path, max_rows, INSPECT_MAX_COLS)
    if not padded:
        return empty
    ncol = max(len(r) for r in padded)

    # —— 以下与 fast_inspect_excel 逐行一致（只把 raw_rows 的来源换成上面）——
    col_letters = [get_column_letter(i) for i in range(1, ncol + 1)]

    h_idx, best = 0, -1
    for r_i, r_data in enumerate(padded[:min(5, len(padded))]):
        score = sum(1 for v in r_data
                    if v and any(k in str(v) for k in m.HEADER_KEYWORDS))
        if score > best:
            best, h_idx = score, r_i
    header = padded[h_idx]
    sample = padded[h_idx + 1] if len(padded) > h_idx + 1 else [None] * ncol

    dropdown = []
    for idx, let in enumerate(col_letters):
        h_val = str(header[idx] or "").strip()
        s_val = str(sample[idx] or "").strip()
        if len(s_val) > 12:
            s_val = s_val[:12] + ".."
        label = "[%s]" % let
        label += (" " + h_val) if h_val else ((" (例:%s)" % s_val) if s_val else "")
        dropdown.append(label)

    code = (m.scan_header_col(header, m.CODE_STRONG_KEYS, m.CODE_EXCLUDE_KEYS)
            or m.scan_header_col(header, m.CODE_HEADER_KEYS, m.CODE_EXCLUDE_KEYS))
    sup = m.scan_header_col(header, m.SUPPLIER_HEADER_KEYS, m.CODE_LIKE_KEYS)
    dt = m.scan_header_col(header, m.DATE_HEADER_KEYS)

    return {
        "cols": col_letters,
        "options": dropdown,
        # 表头 + 最多 7 行样本（对齐 GUI `_render_preview` 的 8 行）
        "rows": [[_jsonable(v) for v in row] for row in padded[h_idx:h_idx + 8]],
        "header_row": h_idx + 1,
        "auto_code": code,
        "auto_sup": sup,
        "auto_date": dt,
        "fallback": used_fallback,
    }


def handle_second_inspect(params, ctx):
    """探一份采购订单表（前端「表格样本数据透视」+ 列映射下拉用）。"""
    m = _mod()
    path = params.get("path") or ""
    ensure_workbook(path)          # 中文提示：文件不存在 / .xls / csv 之类

    ctx.log(f"探表：{os.path.basename(path)}")
    info = _inspect_excel(m, path, max_rows=int(params.get("max_rows") or 25))
    return {"path": path, "name": os.path.basename(path), **info}


def _fallback_columns(m, db_list, ctx):
    """给「没识别出料号列/供应商列」的订单库兜底（同 GUI on_start L2654-2663）。

    GUI 那里是再调一次 `detect_po_columns()`，最后硬编码落到 E/D/B。这里先用
    自建探表（非只读，见 `_inspect_excel` 的说明）拿自动列，拿不到再落到 E/D/B。
    """
    for d in db_list:
        if d.get("code_col") and d.get("supplier_col"):
            continue
        try:
            info = _inspect_excel(m, d["path"])
            c, s, dt = info.get("auto_code") or "", info.get("auto_sup") or "", \
                info.get("auto_date") or ""
        except Exception:
            c = s = dt = ""
        d["code_col"] = d.get("code_col") or c or "E"
        d["supplier_col"] = d.get("supplier_col") or s or "D"
        d["date_col"] = d.get("date_col") or dt or "B"
        ctx.log(f"  列映射兜底：{os.path.basename(d['path'])} → "
                f"料号={d['code_col']} 供应商={d['supplier_col']} 日期={d['date_col']}", "warn")


# ------------------------------------------------------------------ 主流程

OUTPUT_STAGES = ("TR4", "TR5", "转产", "TR6")


def second_output_name(filename, stage, add_suffix=True):
    stem = os.path.splitext(os.path.basename(filename))[0]
    if not add_suffix:
        return f"{stem}.xlsx"
    if stage not in OUTPUT_STAGES:
        raise ValueError("阶段请选择 TR4、TR5、转产或 TR6")
    return f"{stem}-{stage}-二供情况核实.xlsx"

def handle_second_verified(params, ctx):
    from second_verified import clear_verified, import_verified, status_verified

    action = params.get("action", "status")
    if action == "import":
        return import_verified(params.get("paths"), _mod(), ctx)
    if action in ("status", "load"):
        return status_verified()
    if action == "clear":
        return clear_verified()
    raise ValueError("不支持的清单操作")


def handle_second_clean(params, ctx):
    """二供识别主流程。

    params:
        boms:          [BOM 文件或目录]（目录递归收 xlsx/xlsm）
        po_db_list:    [{"path","code_col","supplier_col","date_col"}] 顺序即优先级
        out_dir:       输出目录
        stage:         TR4 / TR5 / 转产 / TR6，文件名追加「-阶段-二供情况核实.xlsx」
        remark_two_supplier: 覆盖「有二供」时的默认备注文案（可选）
    """
    m = _mod()

    boms = _collect_excel_paths(params.get("boms"))
    out_dir = params.get("out_dir") or ""
    db_list = _clean_po_list(params.get("po_db_list"))
    supplier_only = bool(params.get("supplier_only", True))
    ctx.log("非硬件判定 · " + ("仅按同料号不同供应商" if supplier_only else "沿用二供或替代料规则"))
    add_suffix = bool(params.get("add_suffix", True))
    stage = params.get("stage") or "TR4"
    if add_suffix and stage not in OUTPUT_STAGES:
        raise ValueError("阶段请选择 TR4、TR5、转产或 TR6")

    if not boms:
        raise ValueError("没有指定 BOM 文件（或目录里没有 Excel）")
    if not out_dir:
        raise ValueError("没有指定输出目录")
    if not db_list:
        raise ValueError("没有指定采购订单表")

    from second_verified import apply_verified_fallback, load_verified

    verified_records = load_verified()
    cfg = {
        "verified_materials": {}, "supplier_only": supplier_only,
        "remark_two_supplier": (params.get("remark_two_supplier")
                                or m.DEFAULT_TWO_SUPPLIER_REMARK),
    }

    total = len(boms) + 1          # 同业务源码：索引占 1 格
    ctx.progress(1, "准备中…")
    ctx.log(f"采购订单库 {len(db_list)} 个，BOM {len(boms)} 个")
    ctx.log(f"输出目录：{out_dir}")
    for d in db_list:
        ctx.log("  [订单库] %s  料号=%s 供应商=%s 日期=%s" % (
            os.path.basename(d.get("path", "")), d.get("code_col") or "?",
            d.get("supplier_col") or "?", d.get("date_col") or "?"))

    _fallback_columns(m, db_list, ctx)

    # ---- 1) 建供应商索引（同 run_task；这段内部没有安全点，只能整段等）----
    ctx.progress(2, "正在建立供应商索引（首次约十余秒）…")
    ctx.log("正在建立供应商索引（首次约十余秒）...")
    ctx.check_cancel()
    supplier_cache = {}
    index = m.build_supplier_index(db_list, log=lambda s: ctx.log(str(s)))
    ctx.log("  ✓ 索引料号数：%d" % len(index))
    ctx.check_cancel()

    # ---- 2) 逐 BOM 处理（每份是一个安全点）----
    os.makedirs(out_dir, exist_ok=True)
    results = []
    from output_policy import staged_name
    reserved_names = set()
    out_paths = []

    for i, bom in enumerate(boms, start=2):
        ctx.progress_span(2, 96, i - 1, total, f"正在识别：{os.path.basename(bom)}")
        ctx.check_cancel()

        name = os.path.basename(bom)
        ctx.log("\n[BOM] %s" % name)

        missing = m.check_bom_columns(bom)
        if missing:
            ctx.log("  ⚠ 缺少必需列 %s，已跳过" % missing, "warn")
            ctx.progress_span(2, 96, i, total)
            continue

        try:
            from second_statistics import plan_statistics, mark_statistics
            policy = plan_statistics(bom, m)
            nwb, stats, run_st = m.process_bom(bom, index, {**cfg, 'row_statistics_policy': policy})
            mark_statistics(nwb, policy)
            apply_verified_fallback(nwb, stats, run_st, verified_records, m, ctx, supplier_only=supplier_only)
            if supplier_only:
                from second_categories import apply_policy, write_order_coverage
                default_rows = apply_policy(nwb, params.get("category_rules"), m, stats, run_st, ctx)
                write_order_coverage(nwb, index, supplier_cache, m, ctx, default_rows)
            stats["use_flags"] = supplier_only
        except Exception as e:
            ctx.log("  ⚠ 处理失败，已跳过：%s" % e, "warn")
            ctx.progress_span(2, 96, i, total)
            continue

        stats["version"] = m.parse_version(bom)
        dst = os.path.join(params["_folder_for"](bom), second_output_name(name, stage, add_suffix=add_suffix))
        if os.path.normcase(os.path.abspath(dst)) == os.path.normcase(os.path.abspath(bom)):
            stem = os.path.splitext(os.path.basename(name))[0]
            dst = os.path.join(out_dir, f"{stem}-二供识别.xlsx")
            ctx.log(f"  ⚠ 输出目录与原 BOM 同目录，为防止覆盖源文件已改存为：{os.path.basename(dst)}", "warn")
        results.append((nwb, staged_name(dst, reserved_names), stats))

        ctx.log("  硬件行=%d（PCBA/pcb=%d，有替代=%d）" % (
            run_st["硬件行"], run_st["硬件PCBA/pcb"], run_st["硬件有替代"]))
        ctx.log("  非硬件行=%d（是=%d，否=%d，无记录=%d）" % (
            run_st["非硬件行"], run_st["有二供(是)"], run_st["否"], run_st["无采购记录"]))
        ctx.log("  跳过=%d｜已验证=%d｜备注(供应商表)=%d｜备注(料号表)=%d｜知识库命中=%d" % (
            run_st["跳过行"], run_st["已验证"], run_st["备注_供应商表"],
            run_st["备注_料号表"], run_st["知识库命中"]))
        ctx.progress_span(2, 96, i, total)

    if not results:
        ctx.progress(100, "完成")
        return {
            "ok": False,
            "reason": "empty",
            "message": "没有可处理的 BOM（检查必需列「料品编码 / 展开级别」）",
            "files": [], "seconds": round(ctx.elapsed(), 2), "legend": LEGEND,
        }

    # ---- 3) 总览 + 保存（同 run_task：总览只汇总「本文件」自己的识别结果）----
    for k, (nwb, dst, st) in enumerate(results, start=1):
        ctx.check_cancel()
        ctx.progress_span(96, 100, k - 1, len(results), f"正在保存：{os.path.basename(dst)}")
        from second_overview import link_nonhardware_overview, save_with_overview_cache
        link_nonhardware_overview(nwb, st.get('version', ''), st['use_flags'], multi=params.get('rate_mode') == 'multi')
        try:
            nwb.calculation.fullCalcOnLoad = True
        except Exception:
            pass
        if nwb['硬件'].max_row <= 1 and nwb['非硬件'].max_row > 1:
            nwb.active = nwb.sheetnames.index('非硬件')
        save_with_overview_cache(nwb, dst, st['use_flags'])
        out_paths.append(dst)
        ctx.log("  ✓ 已保存：%s（硬件 / 非硬件 / 总览）" % os.path.basename(dst))

    ctx.progress(100, "完成")
    return {
        "ok": True,
        "files": [{"output_path": p, "output_name": os.path.basename(p),
                   "sheets": _read_out_sheets(p)} for p in out_paths],
        "outputs": out_paths,
        "count": len(out_paths),
        "seconds": round(ctx.elapsed(), 2),
        "legend": LEGEND,
    }


def _collect_excel_paths(paths):
    """把「文件 / 文件夹」混合列表摊平成 xlsx 列表（与成本核算同一口径）。"""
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
    seen, uniq = set(), []
    for p in out:
        k = os.path.normcase(os.path.abspath(p))
        if k not in seen:
            seen.add(k)
            uniq.append(p)
    return uniq


def handle_second_list_excel(params, ctx):
    """把「文件 / 文件夹」混合列表摊平成 xlsx 列表（前端「添加目录」用）。"""
    files = _collect_excel_paths(params.get("paths"))
    return {"files": files, "count": len(files)}


def _read_out_sheets(path):
    """回读输出文件的 sheet 名（前端切换预览用）；读不到就返回空。"""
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

SETTINGS_NAME = "second_source_config.json"

# Python 线 second_source_config.json 的键 → 本线设置键
_LEGACY_MAP = {
    "last_bom_input_dir": "bom_dir",
    "last_output_dir": "out_dir",
    "bom_files": "bom_files",
    "po_db_list": "po_db_list",
    "add_suffix": "add_suffix",
    "remark_two_supplier": "remark_two_supplier",
}

DEFAULT_SETTINGS = {
    "stage": "TR4",
    "bom_dir": "",
    "out_dir": "",
    "bom_files": [],
    "bom_paths": None, "input_roots": {},
    "po_db_list": [],
    "add_suffix": True,
    "category_rules": {},
    "supplier_only": True, "rate_mode": "sole",
    "remark_two_supplier": "",
}


def _settings_path():
    from loader import data_dir

    return os.path.join(str(data_dir()), SETTINGS_NAME)


def _legacy_candidates():
    """老配置（Python 线 second_source_config.json）可能在哪 —— 顺序即优先级。"""
    from loader import base_dir, data_dir, src_dir

    cands = [
        os.path.join(str(data_dir()), SETTINGS_NAME),          # 本线实际落盘处
        os.path.join(str(base_dir()), SETTINGS_NAME),          # exe 同级
        os.path.join(str(src_dir()), SETTINGS_NAME),           # 工具源码/
        r"D:\calculator_python\研发工具箱\v2.3.7\工具源码\second_source_config.json",
        r"D:\calculator_python\pythonProject1\second_source_config.json",
        os.path.join(os.path.expanduser("~"), SETTINGS_NAME),
    ]
    seen, out = set(), []
    for p in cands:
        k = os.path.normcase(os.path.abspath(p))
        if k not in seen:
            seen.add(k)
            out.append(p)
    return [p for p in out if os.path.exists(p)]


def handle_second_settings(params, ctx):
    """设置读写 + 老配置迁移。

    action:
        load    → 读本线设置（不存在则默认值）
        save    → 写本线设置（只接受已知键）
        import  → 读 Python 线 second_source_config.json 并映射；找不到就报「无」
    """
    import json

    action = (params.get("action") or "load").lower()
    path = _settings_path()

    if action == "import_databases":
        from legacy_databases import import_databases
        return import_databases(params, _legacy_candidates(), path,
                                ("po_db_list",), "po_db_list")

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
            os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
            with open(path, "w", encoding="utf-8") as f:
                json.dump(cur, f, ensure_ascii=False, indent=2)
        except Exception as e:
            raise RuntimeError(f"设置保存失败：{e}") from e
        return {"settings": cur, "path": path}

    if action == "import":
        target = params.get("path") or ""
        if not target:
            cands = [p for p in _legacy_candidates() if p != path]
            if not cands:
                return {"ok": False, "message": "没找到 second_source_config.json（可手动指定）"}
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
            return {"ok": False, "message": "该文件里没有可识别的二供识别配置", "path": target}

        note = "旧配置里的目录 / BOM 清单 / 订单库已映射"
        if "only_target" in legacy:
            note += "（旧版 only_target 已废弃，未迁移）"
        ctx.log(f"已从旧配置导入 {len(mapped)} 项：{target}")
        return {"ok": True, "path": target, "settings": mapped, "note": note}

    raise ValueError(f"未知 action：{action!r}")
