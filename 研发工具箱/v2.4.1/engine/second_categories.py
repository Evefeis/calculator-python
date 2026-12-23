"""Apply purchasing policy only to counted non-hardware rows after merging suppliers."""
import re
from second_verified import _clean_suppliers

BUILTINS = ('钣金件', '铜排/铝排', '钢扎带', '紧固件', '线束', '扎线带',
            '包装材料', '标签类', '印刷品', '干燥剂', '泡棉类', '绝缘片', '胶带类')
# Other categories require explicit opt-in. Match both the family and the item.
FAMILIES = {
    '钢扎带': (('5STPT01',), '钢扎带|钢制扎带'),
    '紧固件': (('5STFA01','5STFA02','5STFA03','5STFA07','5STFA08'),
             '螺丝|螺钉|螺栓|自攻钉|螺母|螺帽|垫圈|平垫|弹垫|铆钉'),
    '扎线带': (('5STAS01',), '扎线带|扎带|束线带'),
    '包装材料': (('5PMPA04','5PMPA09','5PMPA10'), '纸箱|纸盒|方底袋|包装袋|纸板|纸护角|纸隔板'),
    '标签类': (('5PMPA07',), '标签|标贴|LABEL'),
    '印刷品': (('5PMPA06','5PMPA08'), '质保卡|保修卡|说明书|手册|指南|MANUAL|GUIDE'),
    '干燥剂': (('5PMAS02',), '干燥剂'),
    '泡棉类': (('5STAS08',), '泡棉|泡绵'),
    '绝缘片': (('5STAS05',), '绝缘片'),
    '胶带类': (('5PMAS03',), '胶带'),
    '连接器': (('1PACN01','1PACN02'), r'\bCON\b|连接器|插头|插座'),
    '防水盖': (('5STAS12','5STPT02'), '防水盖|防水罩'),
    '脚轮': (('5STPT03',), '脚轮|福马轮|万向轮'),
}


def category(code, name, spec, groups):
    text = name + ' ' + spec
    for rule in groups:
        if not rule.get('enabled', True):
            continue
        kind = rule['name']
        prefix = rule.get('prefix', '').upper().replace('-', '')
        keyword = rule.get('keyword', '').upper()
        if prefix or keyword:
            if code.startswith(prefix) and keyword in name:
                return kind
            continue
        if kind in FAMILIES:
            prefixes, pattern = FAMILIES[kind]
            if code.startswith(prefixes) and re.search(pattern, name):
                return kind
        elif kind == '钣金件':
            if re.search('压铸|ADC12|注塑|塑胶|开模件|钢扎带|钢制扎带', text):
                continue
            if ('钣金' in name or (code.startswith('5STMD02') and '钣金' in spec)
                    or (code.startswith('5STPT01') and re.search(
                        r'钣金|D[XＣC]\s*5[1-7]\s*D|ZAM|SGCC|SPCC|SECC|SUS30|AL5052|冷轧|镀锌板|钢板|铝板|补强板|压板|压条|折弯', text))):
                return kind
        elif kind == '线束':
            if code.startswith('5WRWM') or re.search('线束夹|线束卡|线束固定|线束支架|线束护|线束标签|线束扎带|线束附件|线束保护|线束胶|线束套|线束端子|CCS组件|集成母排', name):
                continue
            if code.startswith('5WRPY') or '线束' in name:
                return kind
        elif kind in ('铜排/铝排','铜排'):
            if re.search('铜铝|[铜铝]排(支架|固定|保护|绝缘|护|盖|套|附件)', name):
                continue
            if re.search('[铜铝]排', name) or (code.startswith('5STPT04') and re.search('铜|T2(?:[^0-9]|$)', text)):
                return kind
        elif kind in ('塑胶件','硅胶件') and code.startswith(('5STPT02','5STPA02')):
            if re.search('防水盖|防水罩', name):
                continue
            if '硅胶' in text or '硅橡胶' in text:
                if kind == '硅胶件':
                    return kind
            elif kind == '塑胶件' and re.search(r'塑料|塑胶|注塑|ABS|PC|PA[0-9]|PBT|尼龙|把手|极耳支架', text):
                return kind
    return ''


def apply_policy(book, config, module, stats, counts, ctx):
    config = config or {}
    groups = config.get('groups', [{'name': k} for k in BUILTINS]) if config.get('enabled', True) else []
    forced = {module.norm_part_code(c) for c in config.get('force', [])}
    defaults = {module.norm_part_code(c) for c in config.get('defaults', [])}
    if not groups and not forced and not defaults:
        return set()
    ws = book['非硬件']
    col = {cell.value: cell.column for cell in ws[1]}
    default_rows = set()
    exceptions = sole = total = 0
    for row in range(2, ws.max_row + 1):
        if row % 500 == 0:
            ctx.check_cancel()
        def cell(key):
            return ws.cell(row, col[key])
        if cell('__统计计入').value != 1:
            continue
        code = module.norm_part_code(cell('料品编码').value)
        flag, note = cell(module.COL_HAS), cell(module.COL_REMARK)
        if not code or flag.value not in ('是','否'):
            continue
        total += 1
        suppliers = _clean_suppliers([cell(module.COL_F1).value, cell(module.COL_F2).value], module)
        if code in forced:
            flag.value, note.value = '否', '强制独供（料号例外）'
            exceptions += 1
        elif len(suppliers) < 2:
            kind = category(code, str(cell('料品名称').value or '').upper(),
                            str(cell('规格').value or '').upper(), groups)
            if code in defaults or kind:
                flag.value = '是'
                default_rows.add(row)
        sole += flag.value == '否'
    stats['structure']['sole'] = counts['否'] = sole
    counts['有二供(是)'] = total - sole
    ctx.log(f'  非硬件默认二供 {len(default_rows)} 行，强制独供 {exceptions} 行')
    return default_rows


def write_order_coverage(book, index, cache, module, ctx, default_rows):
    """Only purchase orders contribute to the visible count and names."""
    ws = book['非硬件']
    col = {cell.value: cell.column for cell in ws[1]}
    for row in range(2, ws.max_row + 1):
        if row % 500 == 0:
            ctx.check_cancel()
        if ws.cell(row, col['__统计计入']).value != 1:
            continue
        code = module.norm_part_code(ws.cell(row, col['料品编码']).value)
        if code not in cache:
            identities = set()
            newest = []
            for _, name in index.get(code, ()):
                key = module.supplier_identity(name)
                if not key or key in identities or name in (module.NO_PO_TEXT, module.NO_SECOND_TEXT):
                    continue
                identities.add(key)
                if len(newest) < 2:
                    newest.append(name)
            cache[code] = (len(identities), (newest + [None, None])[:2])
        count, names = cache[code]
        ws.cell(row, col[module.COL_REMARK]).value = '默认二供' if row in default_rows else f'{count}家供应商'
        ws.cell(row, col[module.COL_F1]).value = names[0]
        ws.cell(row, col[module.COL_F2]).value = names[1]
