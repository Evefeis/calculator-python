# -*- coding: utf-8 -*-
"""生成「未校准」字典做对照，与「已校准」字典逐条 diff"""
import importlib.util, os, tempfile

def load(calibrate):
    spec = importlib.util.spec_from_file_location(
        "gen%s" % int(calibrate), os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                               "gen_category_dict_v1.1.7.py"))
    m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)
    if not calibrate:
        m.OVERRIDE_PREFIX = {}
        m.OVERRIDE_CODE = {}
    pairs, blanks = m.read_pairs(m.SRC)
    if calibrate:
        pairs, log = m.apply_overrides(pairs)
    entries, conflicts, a5 = m.build_entries(pairs)
    have = {e[0] for e in entries}
    for code, (cat, src) in sorted(m.OVERRIDE_CODE.items()):
        if code not in have:
            entries.append((code, cat, "完整编码", ""))
    src_pre = {c.split("-")[0].upper() for c, _ in pairs}
    for pre, (cat, src) in sorted(m.OVERRIDE_PREFIX.items()):
        if pre not in src_pre and pre not in have:
            entries.append((pre, cat, "校准新增", ""))
    return entries

old = load(False)
new = load(True)
od = {p: c for p, c, t, n in old}
nd = {p: c for p, c, t, n in new}
print(f"旧字典 {len(old)} 条 / 新字典 {len(new)} 条")
print("\n--- 品类被改写 / 新增（%d 条）---" % len([p for p in nd if od.get(p) != nd[p]]))
for p in sorted(set(nd) | set(od)):
    o, n = od.get(p), nd.get(p)
    if o != n:
        print(f"  {p:<20} {str(o or '(无)'):<8} -> {n}")
gone = [p for p in od if p not in nd]
print("\n被删掉的条目:", gone)
same = [p for p in nd if p in od and od[p] == nd[p]]
print("保持不变的条目:", len(same))
