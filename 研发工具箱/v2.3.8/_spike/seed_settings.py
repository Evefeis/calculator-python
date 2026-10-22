# -*- coding: utf-8 -*-
"""把 Python 线的老配置导入成本线设置（toolbox_cost.json），供 UI 自检使用。

等价于界面上点一次「导入旧配置」——这里先跑一遍，是为了让截图/自检有真实的
8 份价格参考库，而不是空跑一堆橙色行。
"""

import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
ENGINE_DIR = os.path.join(ROOT, "engine")
VENV_PY = r"D:\calculator_python\pythonProject1\.venv\Scripts\python.exe"


def main():
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    p = subprocess.Popen(
        [VENV_PY, os.path.join(ENGINE_DIR, "engine_main.py")],
        cwd=ENGINE_DIR, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
        stderr=subprocess.DEVNULL, env=env, text=True, encoding="utf-8", bufsize=1,
    )

    seq = [0]

    def call(name, params):
        seq[0] += 1
        rid = str(seq[0])
        p.stdin.write(json.dumps({"id": rid, "cmd": name, "params": params},
                                 ensure_ascii=False) + "\n")
        p.stdin.flush()
        for line in p.stdout:
            line = line.strip()
            if not line:
                continue
            try:
                ev = json.loads(line)
            except Exception:
                continue
            if ev.get("type") == "done" and str(ev.get("id")) == rid:
                return ev.get("data"), ev.get("ok"), ev.get("error")
        return None, False, "no reply"

    imp, ok, err = call("cost_settings", {"action": "import"})
    if not ok:
        print("✗ 导入失败：", err)
        return 1
    settings = imp.get("settings") or {}
    saved, ok2, err2 = call("cost_settings", {"action": "save", "settings": settings})
    p.stdin.close()
    p.wait(timeout=10)

    print(f"导入源：{imp.get('path')}")
    print(f"  bom_dir   = {settings.get('bom_dir')}")
    print(f"  price_dir = {settings.get('price_dir')}")
    print(f"  out_dir   = {settings.get('out_dir')}")
    print(f"  usd_rate  = {settings.get('usd_rate')}")
    print(f"  参考库    = {len(settings.get('price_dbs') or [])} 份")
    ok3 = os.path.exists(os.path.join(ROOT, "toolbox_cost.json"))
    print(f"落盘文件 toolbox_cost.json：{'已生成' if ok3 else '✗ 没生成'}")
    return 0 if (ok2 and ok3) else 1


if __name__ == "__main__":
    sys.exit(main())
