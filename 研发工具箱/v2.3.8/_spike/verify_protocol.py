# -*- coding: utf-8 -*-
"""阶段 2 协议加固的验证脚本：取消 / 忙拒绝 / 进程回收。

用 `debug_sleep`（只在 RD_ENGINE_DEBUG=1 时注册）造一个可控的长任务，
从外面发 cancel，检查三件事：
    1. 取消能否**插进正在跑的任务**（改之前主循环被同步 handler 卡死，根本收不到）
    2. cancel 的回执（done, id 不同）**不会**被当成任务的执行结果提前返回
    3. 引擎退出时不留孤儿进程；stdin 一关就自退

用法：
    python verify_protocol.py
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


class Engine:
    def __init__(self, seconds=6.0):
        env = dict(os.environ)
        env["RD_ENGINE_DEBUG"] = "1"
        env["PYTHONIOENCODING"] = "utf-8"
        env["PYTHONUTF8"] = "1"
        env["PYTHONUNBUFFERED"] = "1"
        self.p = subprocess.Popen(
            [VENV_PY, os.path.join(ENGINE_DIR, "engine_main.py")],
            cwd=ENGINE_DIR, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
            stderr=subprocess.PIPE, env=env, text=True, encoding="utf-8", bufsize=1,
        )
        self.events = []
        self.lock = threading.Lock()
        self.ready = None
        # ★ stderr 必须持续读：引擎把业务 print 重定向到 stderr，没人读的话
        #   写满一管（64KB）引擎就阻塞在 write 上 —— 表现为「跑着跑着卡死」。
        #   Rust 侧同样是独立线程读 stderr 落 engine.log（engine.rs 顶部注释有写）。
        self.stderr_tail = []
        threading.Thread(target=self._drain_stderr, daemon=True).start()
        t = threading.Thread(target=self._pump, daemon=True)
        t.start()
        deadline = time.time() + 20
        while self.ready is None and time.time() < deadline:
            time.sleep(0.05)

    def _drain_stderr(self):
        try:
            for line in self.p.stderr:
                self.stderr_tail.append(line.rstrip("\n"))
                if len(self.stderr_tail) > 400:
                    del self.stderr_tail[:200]
        except Exception:
            pass

    def stderr_text(self):
        return "\n".join(self.stderr_tail)

    def _pump(self):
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

    def send(self, obj):
        self.p.stdin.write(json.dumps(obj, ensure_ascii=False) + "\n")
        self.p.stdin.flush()

    def wait_done(self, req_id, timeout=30):
        deadline = time.time() + timeout
        while time.time() < deadline:
            with self.lock:
                for ev in self.events:
                    if ev.get("type") == "done" and str(ev.get("id")) == str(req_id):
                        return ev
            time.sleep(0.05)
        return None

    def close(self):
        try:
            self.p.stdin.close()
        except Exception:
            pass
        try:
            return self.p.wait(timeout=10)
        except Exception:
            self.p.kill()
            return None


def main():
    ok = []
    bad = []

    def chk(cond, label, extra=""):
        (ok if cond else bad).append(label + (f" —— {extra}" if extra else ""))
        print(("  ✓ " if cond else "  ✗ ") + label + (f" —— {extra}" if extra else ""))

    print("=== 1) 握手 ===")
    e = Engine()
    chk(e.ready is not None, "引擎 ready 握手")
    chk("cancel" not in (e.ready or {}).get("commands", []), "cancel 不出现在命令表（主循环内建）")
    chk("debug_sleep" in (e.ready or {}).get("commands", []), "RD_ENGINE_DEBUG=1 时注册 debug_sleep")

    print("\n=== 2) 长任务 + 从外面取消 ===")
    e.send({"id": "task1", "cmd": "debug_sleep", "params": {"seconds": 30, "steps": 60}})
    time.sleep(1.0)

    # 期间 ping 应该照样通（改之前主循环被卡死，ping 会排队到任务结束）
    e.send({"id": "ping1", "cmd": "ping"})
    pong = e.wait_done("ping1", timeout=5)
    chk(pong is not None and pong.get("ok"), "任务执行期间 ping 仍即时响应（主循环未被阻塞）")

    t0 = time.time()
    e.send({"id": "cancel1", "cmd": "cancel", "params": {}})
    ack = e.wait_done("cancel1", timeout=5)
    chk(ack is not None and ack.get("data", {}).get("cancelling") is True,
        "cancel 立即回执（不排队等任务结束）",
        str(ack.get("data") if ack else None))

    done = e.wait_done("task1", timeout=10)
    cost = time.time() - t0
    chk(done is not None, "被取消的任务有明确回包")
    chk(done is not None and done.get("cancelled") is True,
        "回包带 cancelled=True（前端据此静默收尾）", str(done))
    chk(cost < 8, f"取消在 {cost:.1f}s 内生效（未等满 30s 的空转）")

    print("\n=== 3) 忙拒绝 ===")
    e.send({"id": "task2", "cmd": "debug_sleep", "params": {"seconds": 3, "steps": 6}})
    time.sleep(0.4)
    e.send({"id": "busy1", "cmd": "rd_clean", "params": {"files": ["x"], "out_dir": "y"}})
    b = e.wait_done("busy1", timeout=8)
    chk(b is not None and b.get("ok") is False and "引擎正忙" in str(b.get("error", {}).get("message", "")),
        "长任务在跑时并发长指令被明确拒绝", str(b.get("error", {}).get("message")) if b else "无回包")
    e.send({"id": "cancel2", "cmd": "cancel", "params": {}})
    e.wait_done("task2", timeout=10)

    print("\n=== 4) 正常任务回归 ===")
    e.send({"id": "sheets", "cmd": "list_sheets",
            "params": {"path": os.path.join(ROOT, "..", "v2.3.7", "out_rd_test",
                                            "众聚技术研发订单10.12.xlsx")}})
    s = e.wait_done("sheets", timeout=30)
    chk(s is not None and s.get("ok"), "list_sheets 正常",
        str(s.get("data", {}).get("sheets") if s else None))

    print("\n=== 5) 进程回收 ===")
    pid = e.p.pid
    code = e.close()
    chk(code == 0, f"关 stdin 后引擎自退（exit={code}）")
    time.sleep(0.5)
    alive = subprocess.run(["tasklist", "/FI", f"PID eq {pid}"],
                           capture_output=True).stdout.decode("utf-8", "replace")
    chk(str(pid) not in alive, "没有留下孤儿进程")

    print(f"\n=== 结果：{len(ok)} 通过 / {len(bad)} 失败 ===")
    for b in bad:
        print("  失败：" + b)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
