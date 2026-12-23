# -*- coding: utf-8 -*-
"""Local electronic material substitute group library for BOM cost calculation.

Reads merged Column A (主料号) + Column B (U9料号) groups from Excel (default sheet
「电子料档案」), skips struck-through candidates in Column B, and caches parsed
groups in `<data_dir>/cost_substitutes.json` for instant lookup during cost runs.
"""

from datetime import datetime
import json
import os

import openpyxl

from loader import data_dir
from protocol import ensure_workbook

STORE_NAME = "cost_substitutes.json"


def store_path():
    return os.path.join(str(data_dir()), STORE_NAME)


def _norm_code(value):
    if value is None:
        return ""
    return str(value).strip().upper()


def _is_struck(cell):
    return bool(cell is not None and cell.font is not None and cell.font.strike)


def _pick_sheet(wb, sheet_name=None):
    if sheet_name:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"找不到工作表：{sheet_name}")
        return wb[sheet_name]
    if "电子料档案" in wb.sheetnames:
        return wb["电子料档案"]
    for name in wb.sheetnames:
        ws = wb[name]
        headers = [str(ws.cell(1, c).value or "").strip() for c in range(1, min(ws.max_column, 12) + 1)]
        if any("料号" in h for h in headers) and any("U9" in h.upper() for h in headers):
            return ws
    return wb.active


def _find_columns(ws):
    header_row = 1
    code_a = 1
    code_b = 2
    for r in range(1, min(ws.max_row, 10) + 1):
        vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, min(ws.max_column, 15) + 1)]
        if any("U9" in v.upper() for v in vals):
            header_row = r
            for idx, v in enumerate(vals, 1):
                if v == "料号":
                    code_a = idx
                elif "U9" in v.upper() and "料号" in v:
                    code_b = idx
            break
    return header_row, code_a, code_b


def import_substitutes(path, sheet_name=None):
    """Parse an Excel substitute table and persist to local JSON store."""
    ensure_workbook(path)
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = _pick_sheet(wb, sheet_name)
        header_row, col_a, col_b = _find_columns(ws)

        # Map each row inside a Column-A merged block to (min_row, max_row)
        merge_by_row = {}
        for rng in ws.merged_cells.ranges:
            if rng.min_col <= col_a <= rng.max_col and rng.max_row > header_row:
                start = max(rng.min_row, header_row + 1)
                for r in range(start, rng.max_row + 1):
                    merge_by_row[r] = (start, rng.max_row)

        groups = []
        skipped_strike = 0
        seen_blocks = set()
        r = header_row + 1
        max_row = ws.max_row
        while r <= max_row:
            block = merge_by_row.get(r, (r, r))
            if block in seen_blocks:
                r = block[1] + 1
                continue
            seen_blocks.add(block)
            r_start, r_end = block

            main_cell = ws.cell(r_start, col_a)
            main_code = _norm_code(main_cell.value)
            keys = []
            candidates = []
            if main_code:
                keys.append(main_code)

            for row_i in range(r_start, r_end + 1):
                b_cell = ws.cell(row_i, col_b)
                b_code = _norm_code(b_cell.value)
                if not b_code:
                    continue
                if b_code not in keys:
                    keys.append(b_code)
                if _is_struck(b_cell):
                    skipped_strike += 1
                    continue
                if b_code not in candidates:
                    candidates.append(b_code)

            # A useful substitute group must have at least 1 candidate and either
            # multiple candidates or a key that maps to another valid candidate.
            if candidates and (len(candidates) >= 2 or any(k not in candidates for k in keys)):
                groups.append({
                    "main": main_code or candidates[0],
                    "keys": keys,
                    "candidates": candidates,
                })
            r = r_end + 1

        unique_codes = {code for g in groups for code in g["keys"]}
        payload = {
            "source": os.path.basename(path),
            "source_path": path,
            "sheet": ws.title,
            "updated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "group_count": len(groups),
            "code_count": len(unique_codes),
            "skipped_strike": skipped_strike,
            "groups": groups,
        }
    finally:
        wb.close()

    out = store_path()
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    return _meta(payload)


def _read_raw():
    path = store_path()
    if not os.path.exists(path):
        return None
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else None
    except Exception:
        return None


def _meta(data):
    if not data:
        return {
            "loaded": False,
            "source": "",
            "sheet": "",
            "updated": "",
            "group_count": 0,
            "code_count": 0,
            "skipped_strike": 0,
        }
    return {
        "loaded": bool(data.get("groups")),
        "source": data.get("source") or "",
        "sheet": data.get("sheet") or "",
        "updated": data.get("updated") or "",
        "group_count": int(data.get("group_count") or len(data.get("groups") or [])),
        "code_count": int(data.get("code_count") or 0),
        "skipped_strike": int(data.get("skipped_strike") or 0),
    }


def get_status():
    return _meta(_read_raw())


def clear_substitutes():
    path = store_path()
    if os.path.exists(path):
        os.unlink(path)
    return _meta(None)


def load_lookup_map():
    """Return (dict[upper_code -> ordered_candidates_list], meta)."""
    data = _read_raw()
    if not data or not data.get("groups"):
        return {}, _meta(data)
    lookup = {}
    for g in data["groups"]:
        cands = [c for c in (g.get("candidates") or []) if c]
        if not cands:
            continue
        for k in (g.get("keys") or cands):
            ku = _norm_code(k)
            if not ku:
                continue
            existing = lookup.get(ku)
            if existing is None:
                lookup[ku] = list(cands)
            else:
                for c in cands:
                    if c not in existing:
                        existing.append(c)
    return lookup, _meta(data)
