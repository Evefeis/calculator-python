# -*- coding: utf-8 -*-
"""BOM procurement lead-time workflow, separate from the cost calculator."""
from collections import defaultdict
import os
import shutil
import tempfile
import time

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter

from handlers_cost import _collect_excel_paths, _mod
from leadtime_values import parse_week_values
from protocol import Cancelled, ensure_workbook, jsonable
from leadtime_library import import_reference, read_library, export_library, export_original

ORANGE = PatternFill('solid', fgColor='FFA500')
YELLOW = PatternFill('solid', fgColor='FFFF00')
NO_FILL = PatternFill(fill_type=None)
CYCLE_HEADER = '采购周期（周/w）'
DETAIL_HEADERS = (
    {'品名', '料品名称', '物料名称', '子项名称', '存货名称', '物料描述'},
    {'规格', '规格型号', '物料规格', '料品规格', '规格型号/描述'},
    {'品牌', '原厂品牌', '制造商', '厂牌'},
    {'MPN', 'mpn', '原厂料号', '原厂型号', '厂商型号', '制造商料号'},
)
LEGEND = [{'color': '#FFA500', 'text': '未识别采购周期'},
          {'color': '#FFFF00', 'text': '同料号存在不同采购周期'}]


def _header(ws):
    best = (0, 1)
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 30), max_col=min(ws.max_column, 100)):
        values = [str(c.value or '').strip() for c in row]
        code = any(any(k in v for k in ('料号', '物料编码', '料品编码', '存货编码', 'U9')) for v in values)
        cycle = any('周期' in v or '交期' in v for v in values)
        score = int(code) * 3 + int(cycle) * 2
        if score > best[0]:
            best = (score, row[0].row)
    return best[1]


def _reference_defaults(ws, header_row):
    headers = [str(ws.cell(header_row, c).value or '').strip() for c in range(1, ws.max_column + 1)]
    code = next((i for i, v in enumerate(headers, 1) if any(k in v for k in ('U9料号', '料号编码', '料品编码', '物料编码', '存货编码', '料号'))), 0)
    cycle = next((i for i, v in enumerate(headers, 1) if '采购周期' in v), 0)
    if not cycle:
        cycle = next((i for i, v in enumerate(headers, 1) if '周期' in v), 0)
    # 用户指定的电子料表，实际采购周期在 N 列，N1 本身为空。
    if len(headers) >= 14 and headers[0] == 'U9料号' and '采购周期（原）' in headers and '采购周期-0330更新' in headers:
        cycle = 14
    return headers, code, cycle


def handle_lead_reference(params, ctx):
    path = params.get('path') or ''
    ensure_workbook(path)
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        name = params.get('sheet') or wb.active.title
        if name not in wb.sheetnames:
            raise ValueError('参考库工作表不存在：' + str(name))
        ws = wb[name]
        hr = _header(ws)
        headers, code, cycle = _reference_defaults(ws, hr)
        supplier = next((i for i, v in enumerate(headers, 1) if '供应商' in v), 0)
        model = next((i for i, v in enumerate(headers, 1) if v.upper() == 'MPN' or v in ('型号', '厂商型号', '原厂型号')), 0)
        columns = []
        for i, title in enumerate(headers, 1):
            sample = next((str(ws.cell(r, i).value)[:35] for r in range(hr + 1, min(ws.max_row, hr + 15) + 1) if ws.cell(r, i).value is not None), '')
            if title or sample:
                columns.append({'letter': get_column_letter(i), 'label': title or ('无表头 · 示例：' + sample)})
        rows = [[jsonable(ws.cell(r, c).value) for c in range(1, min(ws.max_column, 30) + 1)]
                for r in range(hr, min(ws.max_row, hr + 7) + 1)]
        return {'path': path, 'name': os.path.basename(path), 'sheets': wb.sheetnames,
                'sheet': name, 'header_row': hr, 'columns': columns, 'rows': rows,
                'code_col': get_column_letter(code) if code else '',
                'cycle_col': get_column_letter(cycle) if cycle else '',
                'supplier_col': get_column_letter(supplier) if supplier else '',
                'model_col': get_column_letter(model) if model else ''}
    finally:
        wb.close()


def _load_references(configs, ctx):
    observations = defaultdict(list)
    unknown = defaultdict(list)
    for cfg in configs:
        path = cfg.get('path') or ''
        ensure_workbook(path)
        try:
            code_col = column_index_from_string(str(cfg.get('code_col') or '').strip().upper())
            cycle_col = column_index_from_string(str(cfg.get('cycle_col') or '').strip().upper())
        except ValueError as e:
            raise ValueError('参考库需选择料号列和采购周期列：' + os.path.basename(path)) from e
        wb = openpyxl.load_workbook(path, data_only=True)
        try:
            name = cfg.get('sheet') or wb.active.title
            if name not in wb.sheetnames:
                raise ValueError('参考库工作表不存在：' + str(name))
            ws = wb[name]
            start = _header(ws) + 1
            count = 0
            for row in ws.iter_rows(min_row=start, max_col=max(code_col, cycle_col), values_only=True):
                raw_code = row[code_col - 1]
                if raw_code is None or not str(raw_code).strip():
                    continue
                code = str(raw_code).strip().upper()
                parsed, unread = parse_week_values(row[cycle_col - 1])
                observations[code].extend(parsed)
                unknown[code].extend(unread)
                count += len(parsed)
            ctx.log(f'参考库 {os.path.basename(path)} · {name} · {get_column_letter(cycle_col)} 列：识别 {count} 条交期')
        finally:
            wb.close()
    return observations, unknown


def _result(values):
    unique = {}
    for item in values:
        unique.setdefault((item.low, item.high), item)
    distinct = list(unique.values())
    if not distinct:
        return '', 'missing'
    if len(distinct) == 1:
        return distinct[0].text, 'ok'
    longest = max(distinct, key=lambda v: (v.high, v.low))
    return longest.text, 'difference'


def _col(ws, hr, names):
    for c in range(1, ws.max_column + 1):
        if str(ws.cell(hr, c).value or '').strip() in names:
            return c
    return None


def _find_code_col(ws, hr, module):
    guessed = module.find_code_column_by_rules(ws, header_row=hr)
    if guessed:
        return guessed
    for c in range(1, ws.max_column + 1):
        label = str(ws.cell(hr, c).value or '').strip()
        if '替代' not in label and any(term in label for term in ('物料编码', '料品编码', '子项编码', '存货编码', '料号', '物料代码')):
            return c
    return None


def _prepare_markers(ws, hr, module, observations, mapping):
    code_col = None
    if mapping.get('code_let'):
        try:
            code_col = column_index_from_string(mapping['code_let'])
        except ValueError:
            pass
    code_col = code_col or _find_code_col(ws, hr, module)
    if not code_col:
        raise ValueError('BOM 未识别到料号列，请核对表头或手动选择料号列')
    price_col = _col(ws, hr, {'含税单价', '原币含税单价', '单价', '价格', '最终价'})
    amount_col = _col(ws, hr, {'价税合计', '原币价税合计', '金额', '总价', '总金额'})
    if not price_col or not amount_col:
        last_content = module._last_content_column(ws)
        last_merged = max((area.max_col for area in ws.merged_cells.ranges), default=0)
        next_col = max(last_content, last_merged, price_col or 0, amount_col or 0) + 1
    if not price_col:
        price_col = next_col
        ws.cell(hr, price_col, '含税单价')
        next_col += 1
    if not amount_col:
        amount_col = next_col
        ws.cell(hr, amount_col, '价税合计')
    for r in range(hr + 1, ws.max_row + 1):
        code = str(ws.cell(r, code_col).value or '').strip().upper()
        for col, value in ((price_col, 1 if observations.get(code) else None), (amount_col, None)):
            cell = ws.cell(r, col)
            if isinstance(cell, openpyxl.cell.cell.MergedCell):
                continue
            cell.value = value
    return code_col, price_col, amount_col


def _write_cycles(ws, hr, module, observations, unknown, stats, missing, source, selected_header=None):
    code_col = _col(ws, hr, {selected_header}) if selected_header else None
    code_col = code_col or _find_code_col(ws, hr, module)
    price_col = _col(ws, hr, {'含税单价'})
    amount_col = _col(ws, hr, {'价税合计'})
    type_col = _col(ws, hr, {'子项类型'})
    detail_cols = [_col(ws, hr, aliases) for aliases in DETAIL_HEADERS]
    if not code_col or not price_col or not amount_col:
        raise ValueError('整理后的 BOM 无法定位料号和输出列')
    for r in range(hr + 1, ws.max_row + 1):
        code = str(ws.cell(r, code_col).value or '').strip().upper()
        price = ws.cell(r, price_col)
        if not code or isinstance(price, openpyxl.cell.cell.MergedCell):
            continue
        fill_color = str(price.fill.fgColor.rgb or '') if price.fill.fgColor.type == 'rgb' else ''
        # 清洗算法留下的取用行、以及无值的标准行参与交期输出。
        is_alternative = type_col and str(ws.cell(r, type_col).value or '').strip().startswith('替代')
        eligible = is_alternative or price.value is not None or fill_color.upper().endswith('FFA500')
        if not eligible:
            price.value = None
            price.fill = NO_FILL
            continue
        text, state = _result(observations.get(code, []))
        price.value = text or None
        price.number_format = '@'
        price.fill = ORANGE if state == 'missing' else YELLOW if state == 'difference' else NO_FILL
        stats[state] += 1
        if state == 'missing':
            details = tuple(str(ws.cell(r, col).value or '').strip() if col else ''
                            for col in detail_cols)
            _, sources = missing.setdefault((code, details[2], details[3]), (details, {}))
            sources[source] = None
        if unknown.get(code):
            stats['unknown'] += 1
    ws.cell(hr, price_col).value = CYCLE_HEADER
    ws.delete_cols(amount_col, 1)


def _save_missing_report(out_dir, materials):
    stem = '未识别采购交期清单'
    path = os.path.join(out_dir, stem + '.xlsx')
    n = 2
    while os.path.exists(path):
        path = os.path.join(out_dir, f'{stem} ({n}).xlsx')
        n += 1
    with tempfile.NamedTemporaryFile(suffix='.xlsx', prefix='.lead-', dir=out_dir, delete=False) as tmp:
        temp_path = tmp.name
    workbook = openpyxl.Workbook()
    try:
        sheet = workbook.active
        sheet.title = '未识别采购交期'
        sheet.append(['序号', '料号', '品名', '规格', '品牌', 'MPN', CYCLE_HEADER, '来源'])
        for cell in sheet[1]:
            cell.font = Font(bold=True)
        for n, ((code, _, _), (details, sources)) in enumerate(materials.items(), 1):
            sheet.append([n, code, *details, None, '\n'.join(sources)])
            for cell in sheet[n + 1][1:6]:
                cell.data_type = 's'
            sheet.cell(n + 1, 7).number_format = '@'
            source_cell = sheet.cell(n + 1, 8)
            source_cell.data_type = 's'
            source_cell.alignment = Alignment(wrap_text=True, vertical='top')
        sheet.freeze_panes = 'C2'
        sheet.auto_filter.ref = sheet.dimensions
        for index, width in enumerate((8, 22, 25, 60, 22, 34, 22, 75), 1):
            sheet.column_dimensions[get_column_letter(index)].width = width
        workbook.save(temp_path)
        os.rename(temp_path, path)
    finally:
        workbook.close()
        if os.path.exists(temp_path):
            os.unlink(temp_path)
    return {'output_path': path, 'output_name': os.path.basename(path), 'sheets': [sheet.title]}


def _read_backfill_list(path, ctx):
    ensure_workbook(path)
    records = defaultdict(list)
    invalid = 0
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for sheet in workbook.worksheets:
            rows = sheet.values
            header = [str(value or '').strip() for value in next(rows, ())]
            if '料号' not in header or CYCLE_HEADER not in header:
                continue
            code_col = header.index('料号')
            cycle_col = header.index(CYCLE_HEADER)
            for row in rows:
                ctx.check_cancel()
                code = str(row[code_col] or '').strip().upper()
                if not code or row[cycle_col] is None or not str(row[cycle_col]).strip():
                    continue
                values, unread = parse_week_values(row[cycle_col])
                if not values or unread:
                    invalid += 1
                    continue
                records[code].extend(values)
    finally:
        workbook.close()
    if not records:
        raise ValueError('清单中没有可回填的交期，请检查料号和采购周期列')
    return {code: _result(values) for code, values in records.items()}, invalid


def _backfill_workbook(workbook, records, ctx, module):
    count = 0
    normalized = 0
    format_issues = 0
    examples = []
    recognized = False
    for ws in workbook.worksheets:
        header_row, cycle_col = next(
            ((cell.row, cell.column)
             for row in ws.iter_rows(max_row=min(ws.max_row, 60))
             for cell in row if cell.value == CYCLE_HEADER), (0, 0)
        )
        if not cycle_col:
            continue
        code_col = _find_code_col(ws, header_row, module)
        if not code_col:
            continue
        recognized = True
        for cells in ws.iter_rows(min_row=header_row + 1, max_col=max(code_col, cycle_col)):
            ctx.check_cancel()
            target = cells[cycle_col - 1]
            if target.value is not None and str(target.value).strip():
                values, unread = parse_week_values(target.value)
                if unread or not values:
                    format_issues += 1
                    if len(examples) < 10:
                        examples.append(f'{ws.title}!{target.coordinate}')
                    continue
                value, _ = _result(values)
                if target.value != value:
                    target.value = value
                    target.number_format = '@'
                    normalized += 1
                continue
            if (target.fill.fgColor.type != 'rgb'
                    or not str(target.fill.fgColor.rgb).endswith('FFA500')):
                continue
            code = str(cells[code_col - 1].value or '').strip().upper()
            if code in records:
                value, state = records[code]
                target.value = value
                target.number_format = '@'
                target.fill = YELLOW if state == 'difference' else NO_FILL
                count += 1
    return (count, normalized, format_issues, examples) if recognized else None


def handle_lead_backfill(params, ctx):
    report = params.get('report') or ''
    out_dir = params.get('out_dir') or ''
    files = _collect_excel_paths(params.get('files') or [])
    if not report or not files or not out_dir:
        raise ValueError('请选择已填交期清单、待回填的 BOM 和输出目录')
    records, invalid = _read_backfill_list(report, ctx)
    os.makedirs(out_dir, exist_ok=True)
    results, skipped, errors = [], [], []
    total = 0
    normalized_total = 0
    format_issues_total = 0
    include_unchanged = bool(params.get('include_unchanged'))
    module = _mod()
    for index, path in enumerate(files):
        ctx.check_cancel()
        filename = os.path.basename(path)
        ctx.progress_span(5, 95, index, len(files), '正在回填：' + filename)
        out_dir = params['_folder_for'](path)
        candidate = os.path.join(out_dir, filename)
        stem, ext = os.path.splitext(filename)
        n = 2
        while os.path.lexists(candidate):
            candidate = os.path.join(out_dir, f'{stem} ({n}){ext}')
            n += 1
        workbook = None
        temp_path = None
        try:
            ensure_workbook(path)
            extension = os.path.splitext(filename)[1]
            workbook = openpyxl.load_workbook(path, keep_vba=extension.lower() == '.xlsm')
            check = _backfill_workbook(workbook, records, ctx, module)
            if check is None:
                skipped.append(f'{filename}：找不到采购周期或料号列，请选择之前导出的采购周期 BOM')
                continue
            count, normalized, format_issues, examples = check
            if not count and not normalized and not include_unchanged:
                skipped.append(f'{filename}：无匹配的橙色缺项')
                continue
            with tempfile.NamedTemporaryFile(suffix=extension, prefix='.lead-backfill-', dir=out_dir, delete=False) as temp:
                temp_path = temp.name
            if count or normalized:
                workbook.save(temp_path)
            else:
                shutil.copyfile(path, temp_path)
            ctx.check_cancel()
            try:
                os.rename(temp_path, candidate)
            except FileExistsError:
                skipped.append(f'{filename}：输出目录已有同名文件，请选择其他输出目录')
                continue
            total += count
            normalized_total += normalized
            format_issues_total += format_issues
            results.append({'output_path': candidate, 'sheets': workbook.sheetnames,
                            'filled': count, 'normalized': normalized, 'format_issues': format_issues})
            ctx.log(f'{filename}：回填 {count} 行，校正格式 {normalized} 处')
            if format_issues:
                ctx.log(f'{filename}：{format_issues} 处交期格式待确认，保留原值。位置：' + '、'.join(examples), 'warn')
        except Cancelled:
            raise
        except Exception as error:
            errors.append(f'{filename}：{error}')
        finally:
            if workbook:
                workbook.close()
            if temp_path and os.path.exists(temp_path):
                os.unlink(temp_path)
    ctx.progress(100, '回填完成')
    return {'files': results, 'filled': total, 'skipped': skipped, 'errors': errors, 'invalid': invalid,
            'normalized': normalized_total, 'format_issues': format_issues_total}


def handle_lead_clean(params, ctx):
    files = _collect_excel_paths(params.get('files') or [])
    out_dir = params.get('out_dir') or ''
    configs = params.get('references') or []
    sheets = params.get('sheets') or {}
    maps = params.get('col_map') or {}
    use_library = bool(params.get('use_library'))
    if not files or not out_dir or (not configs and not use_library):
        raise ValueError('请先选择 BOM、参考库和输出目录')
    module = _mod()
    if use_library:
        observations, meta = read_library()
        unknown = {}
        if not any(observations.values()):
            raise ValueError('本地参考库没有可识别的交期，请核对导入的周期列')
        ctx.log(f'已载入本地参考库：{meta["material_count"]} 个料号、{meta["record_count"]} 条记录')
    else:
        observations, unknown = _load_references(configs, ctx)
    os.makedirs(out_dir, exist_ok=True)
    results, errors, skipped = [], [], []
    missing = {}
    started = time.monotonic()
    for i, path in enumerate(files):
        ctx.check_cancel()
        ctx.progress_span(5, 95, i, len(files), '正在处理：' + os.path.basename(path))
        selected = sheets.get(path) or []
        if not selected:
            skipped.append(os.path.basename(path) + '（未勾选 Sheet）')
            continue
        wb = None
        temp_path = None
        try:
            has_vba = path.lower().endswith('.xlsm')
            wb = openpyxl.load_workbook(path, keep_vba=has_vba)
            stats = defaultdict(int)
            file_missing = {}
            for name in selected:
                ctx.check_cancel()
                if name not in wb.sheetnames:
                    raise ValueError('找不到工作表：' + name)
                ws = wb[name]
                original_has_category = any(str(ws.cell(row, c).value or '').strip() == '品类'
                    for row in (1, 38) if row <= ws.max_row for c in range(1, ws.max_column + 1))
                is_system = ws.max_row >= 38 and any(str(c.value or '').strip() == '子项类型' for c in ws[38]) and not any(str(c.value or '').strip() == '子项类型' for c in ws[1])
                file_maps = maps.get(path, maps)
                mapping = dict(file_maps.get(name) or {})
                if is_system:
                    hr = 38
                else:
                    flattened, _ = module.flatten_if_indented(ws, name)
                    if flattened:
                        mapping = {}
                    hr = module.find_actual_header_row(ws, max_scan_rows=5)
                code_col, price_col, amount_col = _prepare_markers(ws, hr, module, observations, mapping)
                original_code_header = None
                selected_header = None
                if not is_system and mapping.get('code_let'):
                    original_code_header = ws.cell(hr, code_col).value
                    selected_header = '__交期指定料号列__'
                    ws.cell(hr, code_col).value = selected_header
                module._LOG_CALLBACK['fn'] = lambda _msg: None
                if is_system:
                    module.clean_sheet_system_bom(ws, [], False, False)
                    hr = 1
                else:
                    # 手工 BOM 核算在读取映射前会删除重复的标准用量列，映射需随之左移。
                    headers = [str(ws.cell(hr, c).value or '').strip() for c in range(1, ws.max_column + 1)]
                    removed = headers.index('标准用量') + 1 if '标准用量' in headers and '实际用量' in headers else 0
                    adjusted = lambda index: index - int(bool(removed) and removed < index)
                    mapping.update({'code_let': get_column_letter(adjusted(code_col)),
                                    'price_let': get_column_letter(adjusted(price_col)),
                                    'amount_let': get_column_letter(adjusted(amount_col))})
                    module.clean_sheet_manual_bom(ws, [], mapping, False, False)
                    hr = module.find_actual_header_row(ws, max_scan_rows=5)
                source = f'{os.path.basename(path)} / {name}'
                _write_cycles(ws, hr, module, observations, unknown, stats, file_missing, source, selected_header)
                if selected_header:
                    selected_col = _col(ws, hr, {selected_header})
                    if not selected_col:
                        raise ValueError('无法恢复手工指定的料号列')
                    ws.cell(hr, selected_col).value = original_code_header
                if not original_has_category:
                    category_col = _col(ws, hr, {'品类'})
                    if category_col:
                        ws.delete_cols(category_col, 1)
                for col in range(ws.max_column, 0, -1):
                    if str(ws.cell(hr, col).value or '').strip() == '币种':
                        ws.delete_cols(col, 1)
            out_dir = params['_folder_for'](path)
            stem = os.path.splitext(os.path.basename(path))[0] + '-采购周期'
            extension = '.xlsm' if has_vba else '.xlsx'
            candidate = os.path.join(out_dir, stem + extension)
            n = 2
            while os.path.exists(candidate):
                candidate = os.path.join(out_dir, stem + f' ({n})' + extension)
                n += 1
            with tempfile.NamedTemporaryFile(suffix=extension, prefix='.lead-', dir=out_dir, delete=False) as temp:
                temp_path = temp.name
            wb.save(temp_path)
            wb.close()
            wb = None
            os.replace(temp_path, candidate)
            temp_path = None
            result_wb = openpyxl.load_workbook(candidate, read_only=True)
            try:
                result_sheets = result_wb.sheetnames
            finally:
                result_wb.close()
            results.append({'input': path, 'input_name': os.path.basename(path), 'output_path': candidate,
                            'output_name': os.path.basename(candidate), 'sheets': result_sheets})
            for key, (details, file_sources) in file_missing.items():
                _, sources = missing.setdefault(out_dir, {}).setdefault(key, (details, {}))
                sources.update(file_sources)
            ctx.log(f'{os.path.basename(path)}：成功 {stats["ok"]}，不同交期 {stats["difference"]}，未识别 {stats["missing"]}，含无法识别内容 {stats["unknown"]}')
        except Cancelled:
            raise
        except Exception as e:
            errors.append(os.path.basename(path) + '：' + str(e))
            ctx.log(errors[-1], 'warn')
        finally:
            module._LOG_CALLBACK['fn'] = None
            if wb:
                wb.close()
            if temp_path and os.path.exists(temp_path):
                os.unlink(temp_path)
    reports = []
    for folder, materials in missing.items():
        ctx.check_cancel()
        try:
            report = _save_missing_report(folder, materials)
            reports.append(report)
            ctx.log(f'已导出未识别采购交期清单：{len(materials)} 条 · {report["output_name"]}')
        except Exception as e:
            errors.append('未识别采购交期清单：' + str(e))
    ctx.progress(100, '完成')
    return {'ok': bool(results), 'files': results, 'errors': errors, 'skipped': skipped,
            'missing_reports': reports, 'seconds': round(time.monotonic()-started, 2), 'legend': LEGEND}


def handle_lead_library(params, ctx):
    action = params.get('action') or 'status'
    if action == 'status':
        _, info = read_library()
        return info
    if action == 'import':
        path = params.get('path') or ''
        ensure_workbook(path)
        info = handle_lead_reference({'path': path, 'sheet': params.get('sheet')}, ctx)
        result = import_reference(path, info['sheet'], info['header_row'], params.get('code_col'),
                                  params.get('cycle_col'), params.get('supplier_col'), params.get('model_col'))
        ctx.log(f'参考库已更新：新增 {result["added"]} 组，更新 {result["updated"]} 组，未识别 {result["invalid_rows"]} 行')
        return result
    if action == 'export':
        path = params.get('path') or ''
        if not path:
            raise ValueError('请选择导出位置')
        return export_library(path)
    if action == 'export_original':
        path = params.get('path') or ''
        if not path or not params.get('id'):
            raise ValueError('请选择导出位置和原始参考库')
        return export_original(params['id'], path)
    raise ValueError('未知参考库操作：' + str(action))
