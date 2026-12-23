# -*- coding: utf-8 -*-
"""负责项目表导出。只处理被用户标记的行，输出保持原表四列结构。"""

import os
import sys
from copy import copy

from openpyxl import load_workbook
from openpyxl.styles import Border


HEADERS = ["产品线", "项目名称", "节点（已通过）", "采购需关注事项"]


def _template_path():
    if getattr(sys, "frozen", False):
        root = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    else:
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(root, "resources", "project-template.xlsx")


def handle_project_export(params, ctx):
    projects = params.get("projects") or []
    output_path = os.path.abspath(str(params.get("output_path") or "").strip())
    if not output_path or not output_path.lower().endswith(".xlsx"):
        raise ValueError("请选择 .xlsx 格式的导出文件")
    if not projects:
        raise ValueError("没有标记需要导出的项目")
    if not os.path.isdir(os.path.dirname(output_path)):
        raise ValueError("导出目录不存在")

    template = _template_path()
    if not os.path.isfile(template):
        raise FileNotFoundError("找不到内置项目表样式模板，建议重新安装或修复程序")
    wb = load_workbook(template)
    ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.active
    source_styles = {
        row: [copy(ws.cell(row=row, column=col)._style) for col in range(1, 5)]
        for row in range(2, ws.max_row + 1)
    }
    source_heights = {row: ws.row_dimensions[row].height for row in range(2, ws.max_row + 1)}
    source_borders = {row: copy(ws.cell(row=row, column=1).border) for row in source_styles}
    source_group_bounds = {row: (row, row) for row in source_styles}
    for merged in list(ws.merged_cells.ranges):
        if merged.min_col == merged.max_col == 1 and merged.min_row >= 2:
            for row in range(merged.min_row, merged.max_row + 1):
                source_group_bounds[row] = (merged.min_row, merged.max_row)

    normalized = []
    for item in projects:
        product_line = str(item.get("product_line") or "").strip()
        project_name = str(item.get("project_name") or "").strip()
        if not product_line or not project_name:
            raise ValueError("产品线和项目名称不能为空")
        normalized.append((
            product_line,
            project_name,
            str(item.get("stage") or "").strip(),
            str(item.get("procurement_notes") or "").strip(),
        ))

    for merged in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merged))
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    for row in list(ws.row_dimensions):
        if row >= 2:
            del ws.row_dimensions[row]

    for row_index, (item, values) in enumerate(zip(projects, normalized), 2):
        source_row = item.get("source_row")
        try:
            source_row = int(source_row)
        except (TypeError, ValueError):
            source_row = 2
        if source_row not in source_styles:
            source_row = 2
        ws.row_dimensions[row_index].height = source_heights.get(source_row)
        for col_index, value in enumerate(values, 1):
            cell = ws.cell(row=row_index, column=col_index, value=value)
            cell.data_type = "s"
            cell._style = copy(source_styles[source_row][col_index - 1])

    # 与源表一致：同一产品线连续项合并 A 列；若只导出部分项目，按导出后的相邻行合并。
    group_start = 2
    for idx in range(1, len(normalized) + 1):
        end_group = idx == len(normalized) or normalized[idx][0] != normalized[group_start - 2][0]
        if not end_group:
            continue

        group_end = idx + 1
        source_item = projects[group_start - 2]
        try:
            source_row = int(source_item.get("source_row"))
        except (TypeError, ValueError):
            source_row = 2
        if source_row not in source_group_bounds:
            source_row = 2
        source_top, source_bottom = source_group_bounds[source_row]
        ws.cell(group_start, 1)._style = copy(source_styles[source_top][0])
        ws.cell(group_end, 1)._style = copy(source_styles[source_bottom][0])
        if group_end > group_start:
            ws.merge_cells(start_row=group_start, start_column=1, end_row=group_end, end_column=1)
        else:
            # 单行导出时无法合并，组合原合并区的上下边框，保持表格外框完整。
            top_border = source_borders[source_top]
            bottom_border = source_borders[source_bottom]
            ws.cell(group_start, 1).border = Border(
                left=top_border.left, right=top_border.right,
                top=top_border.top, bottom=bottom_border.bottom,
                diagonal=top_border.diagonal,
                diagonal_direction=top_border.diagonal_direction,
                diagonalUp=top_border.diagonalUp,
                diagonalDown=top_border.diagonalDown,
                outline=top_border.outline,
                vertical=top_border.vertical,
                horizontal=top_border.horizontal,
            )
        group_start = idx + 2

    ws.auto_filter.ref = f"A1:D{len(normalized) + 1}"

    ctx.check_cancel()
    wb.save(output_path)
    return {"path": output_path, "count": len(normalized), "sheet": ws.title}
