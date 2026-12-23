# -*- coding: utf-8 -*-
"""已验证二供参考库：导入修改后的二供核实表或手工清单，并在识别收尾阶段兜底更新。"""

import json
import os
from datetime import datetime
from tempfile import NamedTemporaryFile

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

from loader import data_dir
from protocol import ensure_workbook

_DEFAULT_REMARKS = ("已验证", "已验证（手工清单）", "已验证（参考库）")
_NEGATIVE_REMARK_TOKENS = ("未验证", "未购买", "无二供", "无采购记录")
_POSITIVE_STATUSES = ("已验证", "有二供", "已有二供", "是", "通过")
_NEGATIVE_STATUSES = ("否", "未验证", "无二供")


def _path():
    return data_dir() / "second_verified_materials.json"


def _now_str():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _is_negative_remark(text):
    rm = str(text or "").strip()
    return bool(rm and any(tok in rm for tok in _NEGATIVE_REMARK_TOKENS))


def _is_custom_remark(text):
    rm = str(text or "").strip()
    return bool(rm and rm not in _DEFAULT_REMARKS and not _is_negative_remark(rm))


def _clean_suppliers(items, module):
    out = []
    seen = set()
    for raw in items or ():
        s = str(raw or "").strip()
        if not s or s in (module.NO_PO_TEXT, module.NO_SECOND_TEXT):
            continue
        ident = module.supplier_identity(s)
        if not ident or ident in seen:
            continue
        seen.add(ident)
        out.append(s)
        if len(out) >= 2:
            break
    return out


def _empty_store():
    return {
        "meta": {
            "sources": [],
            "updated": "",
            "verified_count": 0,
            "remark_count": 0,
            "total_count": 0,
        },
        "records": {},
    }


def _recount_meta(store):
    recs = store.get("records") or {}
    meta = store.setdefault("meta", {})
    v_cnt = sum(1 for r in recs.values() if r.get("status") == "是")
    r_cnt = sum(1 for r in recs.values() if _is_custom_remark(r.get("remark")))
    meta["verified_count"] = v_cnt
    meta["remark_count"] = r_cnt
    meta["total_count"] = len(recs)
    return store


def _normalize_store(raw, mtime_str=""):
    store = _empty_store()
    if not isinstance(raw, dict):
        return store

    if "records" in raw and isinstance(raw.get("records"), dict):
        meta = raw.get("meta") if isinstance(raw.get("meta"), dict) else {}
        sources = [str(s).strip() for s in (meta.get("sources") or []) if str(s or "").strip()]
        store["meta"]["sources"] = sources
        store["meta"]["updated"] = str(meta.get("updated") or mtime_str or "")
        for code, rec in raw["records"].items():
            if not code or not isinstance(rec, dict):
                continue
            status = str(rec.get("status") or "").strip()
            remark = str(rec.get("remark") or "").strip()
            sups = [str(s or "").strip() for s in (rec.get("suppliers") or []) if str(s or "").strip()][:2]
            store["records"][str(code)] = {
                "status": status if status in ("是", "否", "") else "",
                "remark": remark,
                "suppliers": sups,
            }
        return _recount_meta(store)

    # 兼容旧版扁平结构：{norm_code: [s1, s2]}
    for code, sups in raw.items():
        if not code:
            continue
        arr = sups if isinstance(sups, list) else []
        cleaned = [str(s or "").strip() for s in arr if str(s or "").strip()][:2]
        store["records"][str(code)] = {
            "status": "是",
            "remark": "",
            "suppliers": cleaned,
        }
    if store["records"]:
        store["meta"]["sources"] = ["历史导入清单"]
        store["meta"]["updated"] = mtime_str
    return _recount_meta(store)


def load_verified_store():
    path = _path()
    if not path.exists():
        return _empty_store()
    mtime_str = ""
    try:
        mtime_str = datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        pass
    try:
        with path.open(encoding="utf-8") as file:
            raw = json.load(file)
    except Exception:
        return _empty_store()
    return _normalize_store(raw, mtime_str=mtime_str)


def load_verified():
    return load_verified_store()["records"]


def _write_store(store):
    _recount_meta(store)
    path = _path()
    path.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent, delete=False) as file:
        temporary = file.name
        try:
            json.dump(store, file, ensure_ascii=False, indent=2)
            file.close()
            os.replace(temporary, path)
        finally:
            if os.path.exists(temporary):
                os.unlink(temporary)


def status_verified():
    store = load_verified_store()
    _recount_meta(store)
    meta = store["meta"]
    total = int(meta.get("total_count") or 0)
    return {
        "loaded": total > 0,
        "total": total,
        "verified_count": int(meta.get("verified_count") or 0),
        "remark_count": int(meta.get("remark_count") or 0),
        "sources": list(meta.get("sources") or []),
        "updated": str(meta.get("updated") or ""),
    }


def clear_verified():
    path = _path()
    if path.exists():
        path.unlink()
    return status_verified()


def _merge_record(existing, new_rec, module):
    """同料号多行合并，或跨参考库追加合并；保障 status='是' 不被 '否' 覆盖。"""
    if existing is None:
        return {
            "status": new_rec["status"],
            "remark": new_rec["remark"],
            "suppliers": list(new_rec["suppliers"]),
        }
    st_old = existing.get("status") or ""
    st_new = new_rec.get("status") or ""
    if st_new == "是":
        status = "是"
    elif st_old == "是":
        status = "是"
    elif st_new == "否" or st_old == "否":
        status = st_new or st_old
    else:
        status = ""

    rm_old = (existing.get("remark") or "").strip()
    rm_new = (new_rec.get("remark") or "").strip()
    if _is_custom_remark(rm_new):
        remark = rm_new
    elif _is_custom_remark(rm_old):
        remark = rm_old
    else:
        remark = rm_new or rm_old

    # 若新表明确为「是」，新表的供应商排前面；否则原有优先补充
    ordered = (new_rec.get("suppliers") or []) + (existing.get("suppliers") or [])
    if st_old == "是" and st_new != "是":
        ordered = (existing.get("suppliers") or []) + (new_rec.get("suppliers") or [])
    suppliers = _clean_suppliers(ordered, module)
    return {"status": status, "remark": remark, "suppliers": suppliers}


def import_verified(paths, module, ctx):
    if not paths:
        raise ValueError("请选择 Excel 清单")

    incoming = {}
    new_sources = []
    for path in paths:
        ensure_workbook(path)
        new_sources.append(os.path.basename(path))
        workbook = load_workbook(path, read_only=True, data_only=True)
        matched_sheet = False
        try:
            for sheet in workbook.worksheets:
                sheet.reset_dimensions()
                rows_iter = sheet.values
                columns = {}
                code_col = None
                for _, row in zip(range(60), rows_iter):
                    columns = {str(value or "").strip(): index for index, value in enumerate(row)}
                    code_col = next(
                        (columns[name] for name in ("料品编码", "料号编码", "物料编码", "料号", "物料编号") if name in columns),
                        None,
                    )
                    if code_col is not None:
                        break
                if code_col is None:
                    continue

                matched_sheet = True
                status_col = next(
                    (columns[name] for name in ("二供状态", "是否已验证", "是否有二供", "本项目是否有二供/替代料") if name in columns),
                    None,
                )
                remark_col = columns.get("备注")
                type_col = columns.get("子项类型")
                s1_col = columns.get("供应商1")
                s2_col = columns.get("供应商2")
                is_exported_hw_sheet = (
                    status_col == columns.get("本项目是否有二供/替代料")
                    and remark_col is None
                    and sheet.title == "硬件"
                )

                body_rows = list(rows_iter)

                def _cell(row, idx):
                    return str(row[idx] or "").strip() if idx is not None and idx < len(row) else ""

                # 识别当前导出的 BOM 中「仅靠紧跟替代料行才标是」的料号（无两家订单供应商且备注未标已验证）
                alt_backed_codes = set()
                if type_col is not None and status_col is not None:
                    for idx_r, row in enumerate(body_rows):
                        if idx_r % 500 == 0:
                            ctx.check_cancel()
                        code = module.norm_part_code(_cell(row, code_col))
                        if not code:
                            continue
                        st_val = _cell(row, status_col)
                        note_val = _cell(row, remark_col)
                        sups = _clean_suppliers((_cell(row, s1_col), _cell(row, s2_col)), module)
                        has_next_alt = (
                            idx_r + 1 < len(body_rows)
                            and _cell(body_rows[idx_r + 1], type_col) == "替代"
                        )
                        if st_val in _POSITIVE_STATUSES and has_next_alt and len(sups) < 2 and "已验证" not in note_val:
                            alt_backed_codes.add(code)

                for idx_r, row in enumerate(body_rows):
                    if idx_r % 500 == 0:
                        ctx.check_cancel()
                    code = module.norm_part_code(_cell(row, code_col))
                    if not code or code in ("合计", "总计"):
                        continue
                    if type_col is not None and _cell(row, type_col) == "替代":
                        continue
                    if is_exported_hw_sheet and not module.is_pcb_board(code):
                        continue

                    st_val = _cell(row, status_col)
                    note = _cell(row, remark_col)
                    sups = _clean_suppliers((_cell(row, s1_col), _cell(row, s2_col)), module)

                    if note == "默认二供" or any(note.endswith(t) and note[:-len(t)].isdigit() for t in ("家供应商", "家供应商供货")):
                        continue  # 订单覆盖率输出不可当成人工确认
                    if note.startswith(("默认二供（", "强制独供（")):
                        continue
                    if _is_negative_remark(note):
                        continue

                    if status_col is None:
                        # 纯手工二供清单（无状态列）：只要非负备注均视为已验证
                        rec = {"status": "是", "remark": note, "suppliers": sups}
                    elif st_val in _POSITIVE_STATUSES:
                        has_next_alt = (
                            type_col is not None
                            and idx_r + 1 < len(body_rows)
                            and _cell(body_rows[idx_r + 1], type_col) == "替代"
                        )
                        if code in alt_backed_codes and len(sups) < 2 and "已验证" not in note and has_next_alt:
                            # 仅靠 BOM 局部替代行标「是」的行：不作为全局「是」入库，但保留自定义备注（如 选型前置）
                            if _is_custom_remark(note):
                                rec = {"status": "", "remark": note, "suppliers": sups}
                            else:
                                continue
                        else:
                            rec = {"status": "是", "remark": note, "suppliers": sups}
                    elif st_val in _NEGATIVE_STATUSES or st_val == "":
                        # 「否」或空状态行：只要用户写了自定义备注（如 开模件、转产前可不验证...）即收进备注兜底库
                        if _is_custom_remark(note):
                            rec = {"status": "否" if st_val in _NEGATIVE_STATUSES else "", "remark": note, "suppliers": sups}
                        else:
                            continue
                    else:
                        continue

                    incoming[code] = _merge_record(incoming.get(code), rec, module)
        finally:
            workbook.close()
        if not matched_sheet:
            raise ValueError(f"{os.path.basename(path)} 未找到料品编码或料号列")

    if not incoming:
        raise ValueError("清单里没有可导入的已验证物料或有效人工备注")

    store = load_verified_store()
    records = store["records"]
    updated = 0
    added = 0
    for code, rec in incoming.items():
        if code in records:
            updated += 1
        else:
            added += 1
        records[code] = _merge_record(records.get(code), rec, module)

    sources = store["meta"].setdefault("sources", [])
    for src in new_sources:
        if src and src not in sources:
            sources.append(src)
    store["meta"]["updated"] = _now_str()
    _write_store(store)

    info = status_verified()
    info["added"] = added
    info["updated"] = updated
    return info


def apply_verified_fallback(nwb, stats, run_st, records, module, ctx, supplier_only=False):
    """在原有订单库与 BOM 识别完成后，用本地参考库做收尾兜底更新。"""
    if not records:
        return {"status_upgraded": 0, "remark_updated": 0}

    status_upgraded = 0
    remark_updated = 0
    clear_fill = PatternFill(fill_type=None)

    for sheet_name in ("非硬件", "硬件"):
        if sheet_name not in nwb.sheetnames:
            continue
        ws = nwb[sheet_name]
        hdr = {str(ws.cell(1, c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
        code_c = hdr.get("料品编码")
        has_c = hdr.get(module.COL_HAS)
        rem_c = hdr.get(module.COL_REMARK)
        s1_c = hdr.get(module.COL_F1)
        s2_c = hdr.get(module.COL_F2)
        stat_c = hdr.get("__统计计入")
        if not code_c or not has_c:
            continue

        is_hw = sheet_name == "硬件"
        max_style_col = max((c for c in (code_c, has_c, rem_c, s1_c, s2_c) if c), default=ws.max_column)
        if stat_c and stat_c == max_style_col:
            max_style_col = stat_c - 1
        elif stat_c:
            max_style_col = min(ws.max_column, stat_c - 1)
        else:
            max_style_col = ws.max_column

        for r in range(2, ws.max_row + 1):
            cur_has = str(ws.cell(r, has_c).value or "").strip()
            if cur_has not in ("是", "否"):
                continue
            code = module.norm_part_code(ws.cell(r, code_c).value)
            if not code or code not in records:
                continue
            if is_hw and not module.is_pcb_board(code):
                continue
            rec = records[code]
            rec_st = rec.get("status") or ""
            rec_rm = (rec.get("remark") or "").strip()
            rec_sups = rec.get("suppliers") or []

            cur_s1 = str(ws.cell(r, s1_c).value or "").strip() if s1_c else ""
            cur_s2 = str(ws.cell(r, s2_c).value or "").strip() if s2_c else ""
            cur_rm = str(ws.cell(r, rem_c).value or "").strip() if rem_c else ""
            is_counted = (ws.cell(r, stat_c).value == 1) if stat_c else True

            order_verified = bool(cur_s2 and cur_s2 not in (module.NO_PO_TEXT, module.NO_SECOND_TEXT))

            if supplier_only and not is_hw:
                order_verified = len(_clean_suppliers([cur_s1, cur_s2], module)) == 2
                if order_verified:
                    continue
                merged = _clean_suppliers([cur_s1, cur_s2, *rec_sups], module)
                if merged:
                    ws.cell(r, s1_c, merged[0])
                rec_st = "是" if len(merged) == 2 else "否"
                rec_sups = merged
                if rec_st == "否" and "已验证" in rec_rm:
                    rec_rm = ""
                if rec_st == "是" and is_counted:
                    run_st["已验证"] = run_st.get("已验证", 0) + 1
            # 规则 1：当前订单已明确查出两家供应商 —— 绝不降级，只在非硬件默认备注时同步人工自定义备注
            if order_verified:
                if (not is_hw) and rem_c and rec_st == "是" and _is_custom_remark(rec_rm):
                    if (not cur_rm) or (cur_rm in _DEFAULT_REMARKS):
                        ws.cell(r, rem_c, rec_rm)
                        remark_updated += 1
                continue

            # 规则 2：参考库确认为「是」（且当前订单未查出两家供应商）
            if rec_st == "是":
                if cur_has != "是":
                    ws.cell(r, has_c, "是")
                    status_upgraded += 1
                    if is_counted:
                        if is_hw:
                            stats["hardware"]["sole"] = max(0, stats["hardware"]["sole"] - 1)
                        else:
                            stats["structure"]["sole"] = max(0, stats["structure"]["sole"] - 1)
                            run_st["有二供(是)"] = run_st.get("有二供(是)", 0) + 1
                            run_st["否"] = max(0, run_st.get("否", 0) - 1)
                    if is_hw:
                        for c_i in range(1, max_style_col + 1):
                            cell = ws.cell(r, c_i)
                            fg = getattr(getattr(cell.fill, "fgColor", None), "rgb", None) or ""
                            if str(fg).upper().endswith("FFF3CD") or cell.fill.fill_type == "solid":
                                cell.fill = clear_fill

                # 补充参考库里的供应商信息
                merged_sups = _clean_suppliers(list(rec_sups) + ([cur_s1] if cur_s1 else []), module)
                if merged_sups:
                    if s1_c and (not is_hw or not cur_s1):
                        ws.cell(r, s1_c, merged_sups[0])
                    if s2_c and len(merged_sups) > 1:
                        ws.cell(r, s2_c, merged_sups[1])

                # 同步非硬件表备注
                if (not is_hw) and rem_c:
                    target_rm = rec_rm if (rec_rm and not _is_negative_remark(rec_rm)) else "已验证（参考库）"
                    if _is_negative_remark(cur_rm) or not cur_rm or (_is_custom_remark(rec_rm) and cur_rm in _DEFAULT_REMARKS):
                        if cur_rm != target_rm:
                            ws.cell(r, rem_c, target_rm)
                            remark_updated += 1
                    elif target_rm == "已验证（参考库）" and cur_rm not in _DEFAULT_REMARKS and not _is_custom_remark(cur_rm):
                        ws.cell(r, rem_c, target_rm)
                        remark_updated += 1
                continue

            # 规则 3：当前为「否」，参考库记录了人工有效备注（如 开模件 / 选型前置 / 转产前可不验证...）
            if cur_has == "否" and (not is_hw) and rem_c and _is_custom_remark(rec_rm):
                if (not cur_rm) or _is_negative_remark(cur_rm):
                    if cur_rm != rec_rm:
                        ws.cell(r, rem_c, rec_rm)
                        remark_updated += 1

    if status_upgraded or remark_updated:
        ctx.log(f"  参考库兜底更新：二供改「是」 {status_upgraded} 行，备注同步 {remark_updated} 行")
    return {"status_upgraded": status_upgraded, "remark_updated": remark_updated}
