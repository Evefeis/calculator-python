"""BOM row eligibility shared by identification and the exported overview."""
import re
from openpyxl import load_workbook

FLAG_HEADER = '__统计计入'


def plan_statistics(path, module):
    workbook = load_workbook(path)
    try:
        sheet = workbook.worksheets[0]
        header = module.find_actual_header_row(sheet, max_scan_rows=60)
        columns = {str(cell.value or '').strip(): cell.column for cell in sheet[header]}
        code_col, level_col = columns['料品编码'], columns['展开级别']
        hardware = module.compute_hardware_rows(sheet, header, code_col, level_col)
        rows = []
        for number in range(header + 1, sheet.max_row + 1):
            def text(key):
                return str(sheet.cell(number, columns[key]).value or '').strip() if key in columns else ''
            rows.append({'row': number, 'code': text('料品编码'), 'name': text('料品名称'),
                         'type': text('子项类型'), 'level': module.to_float(sheet.cell(number, level_col).value)})
        # End of each subtree is the next row at the same or a shallower level.
        ends, stack = [len(rows)] * len(rows), []
        for index, row in enumerate(rows):
            if row['level'] is None:
                continue
            while stack and row['level'] <= rows[stack[-1]]['level']:
                ends[stack.pop()] = index
            stack.append(index)
        prefix = [0]
        for row in rows:
            prefix.append(prefix[-1] + bool(row['code']))
        difference = [0] * (len(rows) + 1)
        batteries = set()
        battery_modules = set()
        for index, row in enumerate(rows):
            has_children = row['level'] is not None and prefix[ends[index]] > prefix[index + 1]
            # 替代项及其整棵子树不计入。先在原始行序判断，再拆分硬件和非硬件。
            if row['type'] == '替代' and has_children:
                difference[index + 1] += 1
                difference[ends[index]] -= 1
                continue
            starts_four = row['code'].startswith('4')
            named_battery = any(word in row['name'] for word in ('电池', '电芯'))
            name = ''.join(row['name'].split())
            is_battery_module = '电池模组' in name or (starts_four and '模组' in name)
            if has_children and is_battery_module and row['row'] not in hardware:
                battery_modules.add(row['row'])
                continue  # 只排除模组父行，不排除下级子树
            if starts_four and named_battery:
                batteries.add(row['row'])
                if has_children:
                    difference[index + 1] += 1
                    difference[ends[index]] -= 1
        excluded, depth = set(), 0
        order = {'硬件': [], '非硬件': []}
        for index, row in enumerate(rows):
            depth += difference[index]
            if not module.norm_part_code(row['code']):
                continue
            is_hardware = row['row'] in hardware
            skip = depth > 0 or row['type'] == '替代'
            if not is_hardware:
                skip |= row['row'] in battery_modules
                skip |= bool(re.match(r'[A-Za-z]', row['code'])) or len(row['code']) > 13
                has_children = row['level'] is not None and prefix[ends[index]] > prefix[index + 1]
                code_prefix = re.split(r'[-－]', row['code'], maxsplit=1)[0].strip()
                is_module = '模组' in row['name'] and has_children and len(code_prefix) > 7
                skip |= '半成品' in row['name'] or is_module
            if skip:
                excluded.add(row['row'])
            order['硬件' if is_hardware else '非硬件'].append((row['row'], not skip))
        return {'excluded': excluded, 'batteries': batteries, 'order': order}
    finally:
        workbook.close()


def mark_statistics(workbook, plan):
    for name, entries in plan['order'].items():
        sheet = workbook[name]
        if sheet.max_row - 1 != len(entries):
            raise ValueError(f'{name}明细行与统计规则不一致，已中止导出')
        column = sheet.max_column + 1
        sheet.cell(1, column, FLAG_HEADER)
        for number, (_, include) in enumerate(entries, start=2):
            sheet.cell(number, column, int(include))
        from openpyxl.utils import get_column_letter
        sheet.column_dimensions[get_column_letter(column)].hidden = True
