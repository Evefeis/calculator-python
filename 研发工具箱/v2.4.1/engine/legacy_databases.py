"""Database-only import; never infer a database from the pending BOM list."""
import json
import os


def import_databases(params, candidates, current_path, keys, output_key):
    explicit = params.get('path')
    normalize = lambda p: os.path.normcase(os.path.abspath(p))
    sources = [explicit] if explicit else [p for p in candidates if normalize(p) != normalize(current_path)]
    problems = []
    for source in sources:
        try:
            with open(source, encoding='utf-8-sig') as handle:
                data = json.load(handle)
            if not isinstance(data, dict):
                raise ValueError('配置内容不是对象')
            rows = next((data[k] for k in keys if isinstance(data.get(k), list) and data[k]), [])
            result = []
            seen = set()
            for row in rows:
                if not isinstance(row, dict) or not isinstance(row.get('path'), str) or not row['path'].strip():
                    continue
                item = dict(row)
                path = item['path'].strip()
                item['path'] = os.path.normpath(path if os.path.isabs(path) else os.path.join(os.path.dirname(source), path))
                key = normalize(item['path'])
                if key not in seen:
                    result.append(item)
                    seen.add(key)
            if result:
                return {'ok': True, 'path': source, 'count': len(result), 'settings': {output_key: result}}
            problems.append(f'{source}：没有有效的旧数据库条目')
        except (OSError, ValueError, TypeError) as error:
            problems.append(f'{source}：{error}')
    return {'ok': False, 'message': '未找到可导入的旧数据库，当前列表未更改。', 'details': problems}
