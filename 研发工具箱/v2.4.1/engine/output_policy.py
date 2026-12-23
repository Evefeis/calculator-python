"""Publish only completed exports. Keep pending work local until batch confirmation."""
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from uuid import uuid4

_PENDING = {}
_RD_INPUTS = set()
_RD_GROUPS = {}


def key(path):
    return os.path.normcase(os.path.realpath(path))


def inputs(params):
    paths = list(params.get('files') or []) + list(params.get('boms') or [])
    paths.append(params.get('report'))
    for field in ('price_db_list', 'po_db_list', 'references'):
        for item in params.get(field) or []:
            paths.append(item.get('path') if isinstance(item, dict) else item)
    protected = set()
    for path in filter(None, paths):
        if os.path.isdir(path):
            protected.update(key(p) for p in Path(path).rglob('*') if p.is_file())
        else:
            protected.add(key(path))
    return protected


def numbered(path, index):
    return path.with_name(f'{path.stem} ({index}){path.suffix}')


def staged_name(path, reserved):
    original = Path(path)
    index = 1
    while key(path) in reserved:
        index += 1
        path = numbered(original, index)
    reserved.add(key(path))
    return str(path)


def stamp(path):
    stat = path.lstat()
    return stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns


class Export:
    def __init__(self, params, cmd):
        self.dest = Path(params['out_dir']).absolute()
        self.mode = params.get('output_policy', 'rename')
        if self.mode not in ('rename', 'skip', 'overwrite'):
            raise ValueError('未知同名文件处理方式')
        self.cmd = cmd
        self.protected = inputs(params)
        if cmd == 'rd_export_supplier':
            self.protected.update(_RD_INPUTS)
        self.dest.mkdir(parents=True, exist_ok=True)
        self.tmp = TemporaryDirectory(dir=self.dest, prefix='.rd-export-')
        self.folder_mode = params.get('folder_policy', 'merge')
        self.routes = {}
        self.buckets = {}
        self.jobs = []
        self.reserved = set()
        self.skipped = []

    def verify_folder(self, relative):
        if relative.is_absolute() or relative.drive or '..' in relative.parts:
            raise ValueError('输出子目录无效')
        current = self.dest
        for part in relative.parts:
            current /= part
            if os.path.lexists(current):
                if self.folder_mode == 'skip':
                    return False
                if not current.is_dir() or current.is_symlink() or key(current) != os.path.normcase(os.path.join(key(current.parent), part)):
                    raise ValueError(f'目标路径不是普通文件夹：{current}')
        return True

    def route(self, params):
        field = 'boms' if self.cmd == 'second_clean' else 'files'
        roots = params.get('input_roots') or {}
        paths = params.get(field) or []
        if self.cmd not in ('rd_clean','rd_export_supplier') and any(os.path.isdir(p) for p in paths):
            from handlers_cost import _collect_excel_paths
            paths = _collect_excel_paths(paths)
        kept = []
        for file in paths:
            root = roots.get(file)
            rel = Path()
            if root:
                base = Path(root).resolve()
                parent = Path(file).resolve().parent
                if not base.is_dir() or not parent.is_relative_to(base):
                    raise ValueError(f'请重新添加目录：{file}')
                rel = Path(base.name) / parent.relative_to(base)
                if not self.verify_folder(rel):
                    self.skipped.append(f'{rel / Path(file).name}（已有文件夹，已跳过）')
                    continue
            self.routes[file] = rel
            kept.append(file)
        return dict(params, **{field: kept}, out_dir=self.tmp.name, _folder_for=self.stage)

    def stage(self, file):
        folder = Path(self.tmp.name) / self.routes.get(file, Path())
        folder.mkdir(parents=True, exist_ok=True)
        return str(folder)

    def run(self, params, handler, ctx):
        args = self.route(params)
        if self.skipped and not self.routes:
            return dict(ok=True, files=[], outputs=[], count=0, seconds=0, skipped=[],
                        errors=[], invalid=0, normalized=0, filled=0, format_issues=0,
                        output_skipped=True, message='已跳过已有文件夹')
        if self.cmd == 'rd_clean':
            return self.orders(args, handler, ctx)
        if self.cmd == 'rd_export_supplier' and _RD_GROUPS:
            files = []
            for rel, (bucket, suppliers) in _RD_GROUPS.items():
                selected = [s for s in args.get('suppliers', []) if s in suppliers]
                if not selected:
                    continue
                # Use the folders from the completed clean, including those just created.
                self.folder_mode = 'merge'
                self.verify_folder(rel)
                stage = Path(self.tmp.name) / rel
                stage.mkdir(parents=True, exist_ok=True)
                result = handler(dict(args, out_dir=str(stage), suppliers=selected, _bucket=bucket), ctx)
                files.extend(result['files'])
            return dict(ok=True, files=files)
        return handler(args, ctx)

    def orders(self, args, handler, ctx):
        import handlers_rd as rd
        groups = {}
        for file, rel in self.routes.items():
            groups.setdefault(rel, []).append(file)
        reports = []
        old = rd._LAST_BUCKET
        try:
            for rel, files in groups.items():
                ctx.check_cancel()
                result = handler(dict(args, files=files, out_dir=self.stage(files[0])), ctx)
                if not result.get('ok'):
                    self.skipped.extend(result.get('skipped', []))
                    self.skipped.append(f"{rel}（{result.get('message','无有效数据')}）")
                    continue
                self.buckets[rel] = (rd._LAST_BUCKET, set(result['suppliers']))
                reports.append(result)
        finally:
            rd._LAST_BUCKET = old
        if not reports:
            return dict(ok=False, message='未提取到有效订单', skipped=self.skipped)
        return dict(ok=True, reports=reports, skipped=[s for r in reports for s in r['skipped']])

    def plan_orders(self, data):
        reports = [r for r in data.get('reports', []) if self.plan(r)]
        data['reports'] = reports
        if not reports:
            data.update(output_skipped=True, message=self.skipped[0])
            return
        first = reports[0]
        data.update({k:first[k] for k in ('output_name','output_path','window')})
        items = [i for r in reports for i in r['check']['items']]
        data.update(sheets=[s for r in reports for s in r['sheets']],
                    check=dict(ok=all(i.get('ok') for i in items),items=items),
                    suppliers=sorted({s for r in reports for s in r['suppliers']}),
                    supplier_notes=[n for r in reports for n in r['supplier_notes']])
        self.buckets = {Path(r['relative_name']).parent:self.buckets[Path(r['relative_name']).parent] for r in reports}

    def plan(self, item):
        if not item:
            return None
        src = Path(item['output_path'])
        if not src.resolve().is_relative_to(Path(self.tmp.name).resolve()) or not src.is_file():
            raise ValueError(f'结果文件无效：{src.name}')
        relative = src.relative_to(self.tmp.name)
        target = self.dest / relative
        previous = None
        i = 1
        while key(target) in self.reserved or os.path.lexists(target):
            if self.mode == 'skip':
                self.skipped.append(f'{relative}（同名文件已跳过）')
                return None
            if self.mode == 'overwrite' and key(target) not in self.reserved:
                if key(target) not in self.protected and target.is_file() and not target.is_symlink():
                    previous = stamp(target)
                    break
                # Never replace an input even when overwrite was requested.
                self.skipped.append(f'{relative}（保护输入文件或特殊路径，已跳过）')
                return None
            i += 1
            target = numbered(self.dest / relative, i)
        self.reserved.add(key(target))
        self.jobs.append((src, target, previous))
        item.update(output_path=str(target), output_name=target.name, relative_name=str(target.relative_to(self.dest)))
        return item

    def prepare(self, data):
        self.data = data
        if self.cmd == 'rd_clean':
            self.plan_orders(data)
        elif self.cmd == 'rd_export_supplier':
            files = [self.plan(dict(output_path=p)) for p in data['files']]
            data.update(files=[f['output_path'] for f in files if f], out_dir=str(self.dest))
            data['count'] = len(data['files'])
        else:
            files = [f for f in data['files'] if self.plan(f)]
            data['files'] = files
            for item in files:
                if item.get('price_trace'):
                    item['price_trace'] = self.plan(item['price_trace'])
            if self.cmd == 'second_clean':
                data.update(outputs=[f['output_path'] for f in files], count=len(files))
            if self.cmd == 'lead_clean':
                reports = [r for r in data.get('missing_reports', []) if self.plan(r)]
                data['missing_reports'] = reports
                data['missing_report'] = reports[0] if reports else None
            if self.cmd == 'lead_backfill':
                for field in ('normalized', 'filled', 'format_issues'):
                    data[field] = sum(f.get(field, 0) for f in files)
        data.setdefault('skipped', []).extend(self.skipped)
        return [str(p.relative_to(self.dest)) for _, p, old in self.jobs if old is not None]

    def publish(self, ctx):
        ctx.check_cancel()
        for _, target, old in self.jobs:
            if not self.verify_folder(target.parent.relative_to(self.dest)):
                raise ValueError(f'{target.parent} 在确认期间已被创建，请重新运行')
            if old is not None and (target.is_symlink() or stamp(target) != old):
                raise ValueError(f'{target.name} 在确认期间发生变化，请重新导出')
            if old is None and os.path.lexists(target):
                raise ValueError(f'{target.name} 已被其他程序创建，请重新导出')
        for msg in self.skipped:
            ctx.log(msg, 'warn')
        for parent in {target.parent for _,target,_ in self.jobs}:
            parent.mkdir(parents=True, exist_ok=True)
        for src, target, old in self.jobs:
            try:
                if old is None:
                    # Windows rename refuses to replace an existing destination.
                    os.rename(src, target)
                else:
                    os.replace(src, target)
            except PermissionError as exc:
                raise ValueError(f'无法保存 {target.name}，请关闭占用该文件的程序或检查目录权限') from exc
            ctx.log(f'已输出：{target}')
        if self.cmd == 'rd_clean':
            global _RD_GROUPS, _RD_INPUTS
            _RD_GROUPS, _RD_INPUTS = self.buckets, self.protected
        return self.data


def guarded(cmd, handler):
    def run(params, ctx):
        if not params.get('out_dir'):
            raise ValueError('请选择输出目录')
        if cmd == 'rd_clean' and params.get('output_name'):
            params = dict(params, output_name=os.path.basename(params['output_name']))
        batch = Export(params, cmd)
        pending = False
        try:
            data = batch.run(params, handler, ctx)
            if data.get('ok') is False and not data.get('files'):
                return data
            conflicts = batch.prepare(data)
            if conflicts:
                token = uuid4().hex
                _PENDING[token] = batch
                pending = True
                return dict(overwrite_token=token, conflicts=conflicts)
            return batch.publish(ctx)
        finally:
            if not pending:
                batch.tmp.cleanup()
    return run


def finish_export(params, ctx):
    batch = _PENDING.pop(params.get('token'), None)
    if not batch:
        raise ValueError('导出确认已失效，请重新运行')
    try:
        if params.get('approved') is True:
            return batch.publish(ctx)
        return dict(cancelled=True)
    finally:
        batch.tmp.cleanup()
