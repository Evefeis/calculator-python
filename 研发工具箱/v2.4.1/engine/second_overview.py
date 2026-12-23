"""Compact, automatically recalculated second-source overview."""
import os
import re
from tempfile import NamedTemporaryFile
from zipfile import ZipFile

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from second_statistics import FLAG_HEADER


def overview_values(workbook, supplier_only=False):
    multi = workbook['总览']['D1'].value == '多供覆盖率'
    values = {}
    for row, name in ((2, '非硬件'), (3, '硬件')):
        records = iter(workbook[name].values)
        columns = {title: i for i, title in enumerate(next(records))}
        code, flag = columns['料品编码'], columns[FLAG_HEADER]
        field = columns['备注' if row == 2 and not supplier_only and not multi else '本项目是否有二供/替代料']
        total = sole = 0
        for record in records:
            if record[flag] != 1 or record[code] in ('', None):
                continue
            total += 1
            remark = str(record[field] or '')
            sole += ('未验证' in remark) if row == 2 and not supplier_only and not multi else remark == ('是' if multi else '否')
        values.update({f'F{row}': total, f'G{row}': sole, f'H{row}': sole / total if total else 0})
    rate_sum = values['H2'] + values['H3']
    for row in (2, 3):
        values[f'I{row}'] = values[f'H{row}'] / rate_sum if rate_sum else 0
    values['B2'] = values['F2'] + values['F3']
    values['C2'] = values['G2'] + values['G3']
    values['D2'] = values['C2'] / values['B2'] if values['B2'] else 0
    if multi:
        for row in (2, 3):
            values[f'I{row}'] = values[f'G{row}'] / values['C2'] if values['C2'] else 0
    return values


def save_with_overview_cache(workbook, destination, supplier_only=False):
    """Keep live Excel formulas and seed their values for read-only previews."""
    values = overview_values(workbook, supplier_only)
    sheet_number = workbook.sheetnames.index('总览') + 1
    member = f'xl/worksheets/sheet{sheet_number}.xml'
    folder = os.path.dirname(os.path.abspath(destination))
    with NamedTemporaryFile(dir=folder) as original:
        workbook.save(original)
        original.seek(0)
        with NamedTemporaryFile(dir=folder, delete=False) as temp:
            name = temp.name
            try:
                with ZipFile(original) as source, ZipFile(temp, 'w') as result:
                    for entry in source.infolist():
                        payload = source.read(entry)
                        if entry.filename == member:
                            xml = payload.decode('utf-8')
                            for address, value in values.items():
                                pattern = rf'(<c\b[^>]*\br="{address}"[^>]*><f>[^<]*</f>)(?:<v></v>|<v\s*/>)'
                                xml, count = re.subn(pattern, lambda m: f'{m[1]}<v>{value}</v>', xml)
                                if count != 1:
                                    raise ValueError(f'无法写入总览公式缓存 {address}')
                            payload = xml.encode('utf-8')
                        result.writestr(entry, payload)
                temp.close()
                os.replace(name, destination)
            finally:
                temp.close()
                if os.path.exists(name):
                    os.unlink(name)


def link_nonhardware_overview(workbook, version='', supplier_only=False, multi=False):
    if '总览' in workbook.sheetnames:
        del workbook['总览']
    overview = workbook.create_sheet('总览')
    if multi:
        overview.append(['', '品类总数', '多供品类总数', '多供覆盖率', '品类', '总数', '多供总数', '多供覆盖率', '多供占比'])
    else:
        overview.append(['', '品类总数', '独供品类总数', '独供率', '品类', '总数', '独供总数', '独供率', '独供占比'])
    for row, name in ((2, '非硬件'), (3, '硬件')):
        columns = {str(cell.value or '').strip(): get_column_letter(cell.column) for cell in workbook[name][1]}
        code, flag = columns['料品编码'], columns[FLAG_HEADER]
        base = f"'{name}'!${flag}:${flag},1,'{name}'!${code}:${code},\"<>\""
        overview.cell(row, 5, '结构' if row == 2 else '硬件')
        overview.cell(row, 6, f'=COUNTIFS({base})')
        field = '备注' if row == 2 and not supplier_only and not multi else '本项目是否有二供/替代料'
        match = '*未验证*' if row == 2 and not supplier_only and not multi else ('是' if multi else '否')
        column = columns[field]
        overview.cell(row, 7, f'=COUNTIFS({base},\'{name}\'!${column}:${column},"{match}")')
        overview.cell(row, 8, f'=IFERROR(G{row}/F{row},0)')
        overview.cell(row, 9, f'=IFERROR(G{row}/$C$2,0)' if multi else f'=IFERROR(H{row}/(H2+H3),0)')
    overview['A2'] = version
    overview['B2'] = '=F2+F3'
    overview['C2'] = '=G2+G3'
    overview['D2'] = '=IFERROR(C2/B2,0)'
    thin = Side(style='thin', color='000000')
    for cells in overview.iter_rows(min_row=1, max_row=3, max_col=9):
        for cell in cells:
            cell.font = Font(name='宋体', size=12)
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            if cell.row == 1:
                cell.fill = PatternFill('solid', fgColor='D9D9D9')
    for column in 'ABCD':
        overview.merge_cells(f'{column}2:{column}3')
    for address in ('D2', 'H2', 'H3'):
        overview[address].fill = PatternFill('solid', fgColor='FFFF00')
    for address in ('D2', 'H2', 'H3', 'I2', 'I3'):
        overview[address].number_format = '0.00%'
    for column, width in zip('ABCDEFGHI', (32, 15, 19, 14, 12, 12, 15, 14, 14)):
        overview.column_dimensions[column].width = width
    for row in range(1, 4):
        overview.row_dimensions[row].height = 26
    overview.sheet_view.showGridLines = False
    workbook.calculation.calcMode = 'auto'
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
