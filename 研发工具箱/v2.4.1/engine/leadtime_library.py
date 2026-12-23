# -*- coding: utf-8 -*-
"""Local procurement lead-time records, updated transactionally from Excel."""
from collections import defaultdict
import os
from pathlib import Path
import sqlite3
from datetime import datetime

import openpyxl
from openpyxl.utils import column_index_from_string

from leadtime_values import parse_week_values


def library_path():
    from loader import data_dir
    directory = Path(data_dir())
    # 源码工程内的 dist、Release 和并行版本共用同一个参考库；安装版仍使用自己的数据目录。
    for candidate in (directory, *list(directory.parents)[:3]):
        if (candidate / 'ui' / 'page_lead.js').is_file() and (candidate / 'engine' / 'engine_main.py').is_file():
            directory = candidate
            break
    return directory / 'leadtime_library.sqlite3'


def _connect(path):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(str(path))
    db.execute('CREATE TABLE IF NOT EXISTS leadtime_records (code TEXT NOT NULL, supplier TEXT NOT NULL, model TEXT NOT NULL, value TEXT NOT NULL, source TEXT NOT NULL, updated TEXT NOT NULL, PRIMARY KEY(code,supplier,model,value))')
    db.execute('CREATE INDEX IF NOT EXISTS leadtime_by_code ON leadtime_records(code)')
    db.execute('CREATE TABLE IF NOT EXISTS imports (id INTEGER PRIMARY KEY, source TEXT NOT NULL, sheet TEXT NOT NULL, count INTEGER NOT NULL, updated TEXT NOT NULL)')
    import_columns = {r[1] for r in db.execute('PRAGMA table_info(imports)')}
    if 'original_blob' not in import_columns:
        db.execute('ALTER TABLE imports ADD COLUMN original_blob BLOB')
    if 'source_path' not in import_columns:
        db.execute('ALTER TABLE imports ADD COLUMN source_path TEXT')
    db.commit()
    return db


def _safe_key(value):
    if value is None:
        return ''
    text = ' '.join(str(value).split()).strip()
    return '' if text in ('', '0', '0.0', '-', '无', 'None') else text.upper()


def _optional_col(value):
    return column_index_from_string(str(value).strip().upper()) if value else None


def import_reference(path, sheet, header_row, code_col, cycle_col, supplier_col=None, model_col=None, db_path=None):
    """Replace only keys represented by valid new records; keep other records.

    Identity is (material code, supplier, model). If both supplier and model are
    absent, all unidentified entries for that material form one update group.
    When a source provides only an invalid/blank cycle, it must not erase prior
    valid data. The entire import commits or rolls back as one transaction.
    """
    code_i = _optional_col(code_col)
    cycle_i = _optional_col(cycle_col)
    supplier_i = _optional_col(supplier_col)
    model_i = _optional_col(model_col)
    if not code_i or not cycle_i:
        raise ValueError('请选择料号列和采购周期列')
    source_bytes = Path(path).read_bytes()
    wb = openpyxl.load_workbook(path, data_only=True)
    groups = defaultdict(set)
    unresolved = defaultdict(set)
    invalid = 0
    try:
        if sheet not in wb.sheetnames:
            raise ValueError('参考库工作表不存在：' + str(sheet))
        ws = wb[sheet]
        max_col = max(filter(None, (code_i, cycle_i, supplier_i, model_i)))
        for row in ws.iter_rows(min_row=int(header_row) + 1, max_col=max_col, values_only=True):
            code = _safe_key(row[code_i - 1])
            if not code:
                continue
            raw = row[cycle_i - 1]
            parsed, unknown = parse_week_values(raw)
            if unknown:
                invalid += 1
            supplier = _safe_key(row[supplier_i - 1]) if supplier_i else ''
            model = _safe_key(row[model_i - 1]) if model_i else ''
            key = (code, supplier, model)
            if not parsed:
                unresolved[key].add('' if raw is None else str(raw).strip())
                continue
            for value in parsed:
                groups[key].add(value.text)
            unresolved[key].update(unknown)
    finally:
        wb.close()
    if not groups and not unresolved:
        raise ValueError('没有识别到任何料号，请核对工作表和列设置')

    target = Path(db_path) if db_path else library_path()
    db = _connect(target)
    updated = datetime.now().isoformat(timespec='seconds')
    source = os.path.basename(path)
    try:
        # 每次更新前保留数据库快照，避免误导入后无法恢复。
        if db.execute('SELECT 1 FROM leadtime_records LIMIT 1').fetchone():
            backup_dir = target.parent / 'leadtime_backups'
            backup_dir.mkdir(parents=True, exist_ok=True)
            backup_path = backup_dir / ('leadtime_' + datetime.now().strftime('%Y%m%d_%H%M%S_%f') + '.sqlite3')
            with sqlite3.connect(str(backup_path)) as backup:
                db.backup(backup)
        existing = 0
        kept_prior = 0
        with db:
            for (code, supplier, model), values in groups.items():
                existing += int(db.execute('SELECT 1 FROM leadtime_records WHERE code=? AND supplier=? AND model=? LIMIT 1', (code, supplier, model)).fetchone() is not None)
                db.execute('DELETE FROM leadtime_records WHERE code=? AND supplier=? AND model=?', (code, supplier, model))
                all_values = values | unresolved.get((code, supplier, model), set())
                db.executemany('INSERT INTO leadtime_records VALUES (?,?,?,?,?,?)',
                               [(code, supplier, model, value, source, updated) for value in sorted(all_values)])
            # 无可识别周期的新增物料仍保存原文；已有有效数据时不拿空值覆盖。
            for (code, supplier, model), values in unresolved.items():
                if (code, supplier, model) in groups:
                    continue
                prior = db.execute('SELECT value FROM leadtime_records WHERE code=? AND supplier=? AND model=?', (code, supplier, model)).fetchall()
                if any(parse_week_values(row[0])[0] for row in prior):
                    kept_prior += 1
                    continue
                if prior:
                    existing += 1
                db.execute('DELETE FROM leadtime_records WHERE code=? AND supplier=? AND model=?', (code, supplier, model))
                db.executemany('INSERT INTO leadtime_records VALUES (?,?,?,?,?,?)',
                               [(code, supplier, model, value, source, updated) for value in sorted(values)])
            key_count = len(set(groups) | set(unresolved))
            db.execute('INSERT INTO imports(source,sheet,count,updated,original_blob,source_path) VALUES (?,?,?,?,?,?)',
                       (source, sheet, key_count, updated, sqlite3.Binary(source_bytes), os.path.abspath(path)))
        total = db.execute('SELECT COUNT(DISTINCT code) FROM leadtime_records').fetchone()[0]
        return {'added': max(0, key_count-existing-kept_prior), 'updated': existing, 'kept_prior': kept_prior, 'material_count': total,
                'invalid_rows': invalid, 'path': str(target), 'source': source}
    finally:
        db.close()


def export_library(output_path, db_path=None):
    """Export the saved records as an Excel file that can be imported again."""
    target = Path(db_path) if db_path else library_path()
    if not target.exists():
        raise ValueError('参考库为空，请先导入 Excel')
    db = _connect(target)
    try:
        rows = list(db.execute('SELECT code,supplier,model,value,source,updated FROM leadtime_records ORDER BY code,supplier,model,value'))
    finally:
        db.close()
    if not rows:
        raise ValueError('参考库为空，请先导入 Excel')
    dest = Path(output_path)
    if dest.suffix.lower() != '.xlsx':
        raise ValueError('参考库请保存为 .xlsx 文件')
    if os.path.normcase(os.path.abspath(dest)) == os.path.normcase(os.path.abspath(target)):
        raise ValueError('导出位置不能覆盖本地数据库')
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '采购周期参考库'
    ws.append(['料号编码', '供应商', '型号', '采购周期（周/w）', '来源文件', '更新时间'])
    for row in rows:
        ws.append(row)
        for cell in ws[ws.max_row]:
            if isinstance(cell.value, str) and cell.value.startswith('='):
                cell.data_type = 's'
    ws.freeze_panes = 'B2'
    ws.auto_filter.ref = ws.dimensions
    for col, width in zip('ABCDEF', (25, 26, 28, 22, 36, 22)):
        ws.column_dimensions[col].width = width
    # 用临时文件完成写入，再替换所选路径，避免中途失败破坏文件。
    import tempfile
    with tempfile.NamedTemporaryFile(suffix='.xlsx', prefix='.lead-library-', dir=str(dest.parent), delete=False) as f:
        tmp = f.name
    try:
        wb.save(tmp)
        os.replace(tmp, dest)
    finally:
        wb.close()
        if os.path.exists(tmp):
            os.unlink(tmp)
    return {'path': str(dest), 'records': len(rows)}


def read_library(db_path=None):
    target = Path(db_path) if db_path else library_path()
    if not target.exists():
        return {}, {'material_count': 0, 'record_count': 0, 'imports': []}
    db = _connect(target)
    observations = defaultdict(list)
    try:
        for code, value in db.execute('SELECT code,value FROM leadtime_records ORDER BY code,supplier,model,value'):
            values, _ = parse_week_values(value)
            observations[code].extend(values)
        count = db.execute('SELECT COUNT(*) FROM leadtime_records').fetchone()[0]
        imports = [{'id': r[0], 'source': r[1], 'sheet': r[2], 'count': r[3], 'updated': r[4], 'has_original': bool(r[5])}
                   for r in db.execute('SELECT id,source,sheet,count,updated,original_blob IS NOT NULL FROM imports ORDER BY id DESC')]
        return observations, {'material_count': len(observations), 'record_count': count,
                              'imports': imports, 'path': str(target)}
    finally:
        db.close()


def export_original(import_id, output_path, db_path=None):
    """Download the exact original workbook stored with an import."""
    target = Path(db_path) if db_path else library_path()
    if not target.exists():
        raise ValueError('参考库为空')
    db = _connect(target)
    try:
        row = db.execute('SELECT original_blob,source,source_path FROM imports WHERE id=?', (int(import_id),)).fetchone()
    finally:
        db.close()
    if not row or row[0] is None:
        raise ValueError('这次导入没有保存原始文件，请重新导入')
    dest = Path(output_path)
    if dest.suffix.lower() != Path(row[1]).suffix.lower():
        raise ValueError('请保持原文件的扩展名')
    if row[2] and os.path.normcase(os.path.abspath(dest)) == os.path.normcase(os.path.abspath(row[2])):
        raise ValueError('请选择其他路径，避免覆盖原始参考库')
    import tempfile
    with tempfile.NamedTemporaryFile(suffix=dest.suffix, prefix='.lead-original-', dir=str(dest.parent), delete=False) as f:
        temp_path = f.name
        f.write(row[0])
    try:
        os.replace(temp_path, dest)
    finally:
        if os.path.exists(temp_path):
            os.unlink(temp_path)
    return {'path': str(dest), 'source': row[1]}
