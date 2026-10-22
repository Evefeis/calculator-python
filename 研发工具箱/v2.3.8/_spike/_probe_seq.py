# -*- coding: utf-8 -*-
"""诊断：连续探多个价格参考库，看第 N 个是否挂死。

复现成本页卡 3 的行为（用户添加三个库 → 逐个探表），对比两种引擎形态：
    python _probe_seq.py exe     # 打包版 engine.exe（用户实际用的）
    python _probe_seq.py src     # 源码模式 engine_main.py

要点：每个请求单独计时 + 超时，挂住时打印引擎 stderr 尾巴（含业务 print）。
"""
import json
import os
import subprocess
import sys
import threading
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
ENGINE_DIR = os.path.join(ROOT, "engine")
VENV_PY = r"D:\calculator_python\pythonProject1\.venv\Scripts\python.exe"

# 用户截图里的那三个库
FILES = [
    r"D:\工作\采购请购单\PurchaseOrder20261012仪征.xlsx",
    r"D:\工作\采购请购单\PurchaseOrder20261012上海.xlsx",
    r"D:\工作\采购请购单\U8订单价格.xlsx",
]


class Engine:
    def __init__(self, cmd, cwd):
        env = dict(os.environ)
        env["PYTHONIOENCODING"] = "utf-8"
        env["PYTHONUTF8"] = "1"
        env["PYTHONUNBUFFERED"] = "1"
        self.p = subprocess.Popen(
            cmd, cwd=cwd, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
            stderr=subprocess.PIPE, env=env, text=True, encoding="utf-8", bufsize=1,
        )
        self.events = []
        self.lock = threading.Lock()
        self.ready = None
        self.stderr_tail = []
        threading.Thread(target=self._drain, daemon=True).start()
        threading.Thread(target=self._pump, daemon=True).start()
        deadline = time.time() + 40
        while self.ready is None and time.time() < deadline:
            time.sleep(0.05)

    def _drain(self):
        try:
            for line in self.p.stderr:
                self.stderr_tail.append(line.rstrip("\n"))
                if len(self.stderr_tail) > 400:
                    del self.stderr_tail[:200]
        except Exception:
            pass

    def _pump(self):
        try:
            for line in self.p.stdout:
                line = line.strip()
                if not line:
                    continue
                try:
                    ev = json.loads(line)
                except Exception:
                    continue
                with self.lock:
                    self.events.append(ev)
                if ev.get("type") == "ready":
                    self.ready = ev
        except Exception:
            pass

    def send(self, obj):
        self.p.stdin.write(json.dumps(obj, ensure_ascii=False) + "\n")
        self.p.stdin.flush()

    def wait_done(self, req_id, timeout):
        deadline = time.time() + timeout
        while time.time() < deadline:
            with self.lock:
                for ev in self.events:
                    if ev.get("type") == "done" and str(ev.get("id")) == str(req_id):
                        return ev
            if self.p.poll() is not None:
                return {"__dead__": self.p.returncode}
            time.sleep(0.05)
        return None

    def stderr_text(self):
        return "\n".join(self.stderr_tail)

    def close(self):
        try:
            self.p.terminate()
        except Exception:
            pass


def main():
    mode = (sys.argv[1] if len(sys.argv) > 1 else "exe").lower()
    if mode == "src":
        cmd = [VENV_PY, os.path.join(ENGINE_DIR, "engine_main.py")]
        cwd = ENGINE_DIR
    else:
        exe = os.path.join(ROOT, "src-tauri", "target", "release", "engine.exe")
        if not os.path.exists(exe):
            print(f"找不到 {exe}")
            return 2
        cmd = [exe]
        cwd = os.path.dirname(exe)

    print("=" * 70)
    print(f"引擎形态：{'源码 engine_main.py' if mode == 'src' else '打包 engine.exe'}")
    print(f"命令：{cmd}")
    print("=" * 70)

    eng = Engine(cmd, cwd)
    print(f"ready = {eng.ready}")
    if eng.ready is None:
        print("引擎没就绪，stderr 尾巴：")
        print(eng.stderr_text()[-2000:])
        return 1

    t_all = time.time()
    hung = False
    for i, f in enumerate(FILES, 1):
        name = os.path.basename(f)
        if not os.path.exists(f):
            print(f"[{i}] {name}  —— 文件不存在，跳过")
            continue
        rid = f"r{i}"
        t0 = time.time()
        eng.send({"id": rid, "cmd": "cost_prices", "params": {"path": f, "sheet": None}})
        ev = eng.wait_done(rid, timeout=180)
        dt = time.time() - t0
        if ev is None:
            print(f"[{i}] {name}  ★ {dt:.1f}s 无响应（挂住）")
            hung = True
            break
        if "__dead__" in ev:
            print(f"[{i}] {name}  ★ 引擎进程已退出，returncode={ev['__dead__']}")
            hung = True
            break
        d = ev.get("data") or {}
        ok = ev.get("ok")
        print(f"[{i}] {name}  {dt:6.1f}s  ok={ok} sheet={d.get('sheet')!r} "
              f"cols={len(d.get('cols') or [])} rows={len(d.get('rows') or [])} "
              f"code={d.get('auto_code')!r} price={d.get('auto_price')!r}")
        if not ok:
            print(f"      错误：{ev.get('error')}")

    print("-" * 70)
    print(f"合计 {time.time() - t_all:.1f}s；{'★ 有挂住' if hung else '全部返回'}")

    tail = eng.stderr_text()
    if tail.strip():
        print("\n引擎 stderr 尾部（业务 print / 异常都在这）：")
        print(tail[-2500:])
    eng.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
