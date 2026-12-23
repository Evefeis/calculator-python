# -*- coding: utf-8 -*-
"""Python 引擎入口 —— JSON Lines over stdio。

Rust 侧（Tauri 壳）把本进程作为 sidecar 拉起，双方约定：
    · Rust → 引擎：stdin 一次一行 JSON 请求
    · 引擎 → Rust：stdout 一次一行 JSON 事件（ready / progress / log / done）
    · 引擎的病历与日志走 stderr（Rust 侧落盘 engine.log，不影响协议）

★ v2.3.8 结构改动（重要，别再改回去）：

    以前 handler 是在主循环里**同步**执行的 —— 长任务一跑，主循环就卡在
    `fn(params, ctx)` 上读不到 stdin，`cancel` 指令根本进不来。现在：

      1. handler 一律丢到 **worker 线程**（daemon），主循环永远只干「读一行、
         派发、回一条」；
      2. 同一时刻只允许 **一个** 长任务（`cancel` / `ping` 例外），并发请求直接
         回「引擎正忙」——避免两个 openpyxl 写同一个输出文件；
      3. `cancel` 只置事件位，handler 在安全点（每个文件 / 每个 sheet）自查并抛
         `Cancelled`；
      4. stdin 一关（外壳退出）→ 先取消 + 最多等 2s 收尾，再 `os._exit(0)`，
         **保证不留孤儿进程**；
      5. 父进程守护线程：Windows 上拿**外壳进程**的句柄 `WaitForSingleObject`，
         外壳被强杀（taskkill /F）时引擎也会在 1s 内自退 —— 这是 os 层面的兜底，
         比「靠 stdin EOF」更硬。外壳 PID 由 Rust 侧通过 `RD_SHELL_PID` 传进来，
         **不要用 `os.getppid()`**（原因见 `_start_parent_watchdog` 的注释）。

手工自测：
    echo '{"id":"1","cmd":"ping"}' | python engine_main.py
"""

import json
import os
import sys
import threading
import time

import protocol
from protocol import Ctx, Cancelled, claim_stdout

ENGINE_NAME = "pn-rd-toolbox-engine"
ENGINE_VERSION = "2.4.0"

_HANDLERS = {}
_DESCR = {}

# 只有这些指令允许"插队"（不占长任务名额）：它们都是瞬时操作
_INLINE = ("ping", "cancel")


def register(name, fn, desc=""):
    _HANDLERS[name] = fn
    _DESCR[name] = desc


def _load_handlers():
    from handlers_rd import (
        handle_list_sheets,
        handle_rd_clean,
        handle_rd_export_supplier,
        handle_rd_list_excel,
        handle_rd_preview,
        handle_rd_settings,
    )
    from handlers_cost import (
        handle_cost_clean,
        handle_cost_inspect,
        handle_cost_half_products,
        handle_cost_list_excel,
        handle_cost_prices,
        handle_cost_settings,
        handle_cost_substitutes,
    )
    from handlers_second import (
        handle_second_clean,
        handle_second_inspect,
        handle_second_list_excel,
        handle_second_settings,
        handle_second_verified,
    )
    from handlers_projects import handle_project_export
    from handlers_leadtime import handle_lead_reference, handle_lead_clean, handle_lead_library, handle_lead_backfill

    def handle_ping(params, ctx):
        return {"pong": True, "t": time.time()}

    def handle_reload(params, ctx):
        """重新加载三份业务源码 —— 对应 Python 线的「重新扫描 / 重新加载」。

        `loader.load_module()` 会把模块塞进 `sys.modules`，所以进程活着的时候
        改了 `工具源码/*.py` 是不生效的（跟工具箱外壳内嵌源码一个道理）。
        这里清掉模块缓存 + 各 handler 自己那份模块引用，下次调用重新 exec。
        """
        import handlers_cost
        import handlers_rd
        import handlers_second
        import loader

        n = loader.clear_source_cache()
        handlers_cost.CURRENCY_MOD = None      # 三个 handler 各自的模块级缓存
        handlers_second._MOD = None
        handlers_rd._MOD = None
        ctx.log(f"已清掉 {n} 份业务源码的模块缓存，下次调用重新从磁盘加载")
        return {"cleared": n, "modules": list(loader.SOURCE_MODULES)}

    def handle_probe_imports(params, ctx):
        """把三份业务源码各 import 一遍，回报每份能不能加载。

        ★ 为什么需要这个指令（装成 exe 才炸的那一类坑）：
          业务源码顶层有 GUI 依赖（`import tkinter`、`from PIL import Image, ImageTk`）。
          dev 模式跑 `engine/engine_main.py` 时 venv 里这些都有，一切正常；
          冻结成 exe 后 tkinter/PIL 都被 `--exclude-module` 摘掉了，
          只有**真正加载那份源码**的那一刻才会 `ModuleNotFoundError`。
          实测踩过：三工具里只有成本核算页在 exe 里点不开（account_v2.9.3.py 顶层
          要 PIL），而所有回归脚本都是跑源码模式的，全都测不出来。
          安装验收里喂一条 probe_imports 就能把这类问题拦住。
        """
        from loader import load_module

        srcs = {
            "rd": "everyweek_RD_PO.py",
            "cost": "account_v2.9.3.py",
            "second": "BOM二供识别工具.py",
        }
        out = {}
        for key, fn in srcs.items():
            try:
                load_module(f"wb_probe_{key}", fn)
                out[key] = {"ok": True, "file": fn}
            except Exception as e:
                out[key] = {"ok": False, "file": fn,
                            "error": f"{type(e).__name__}: {e}"}
        out["all_ok"] = all(v["ok"] for k, v in out.items() if k != "all_ok")
        return out

    from output_policy import guarded, finish_export
    register("finish_export", finish_export, "确认或取消批量覆盖")
    register("ping", handle_ping, "健康检查")
    register("reload", handle_reload,
             "重新加载业务源码（改过 工具源码/*.py 后不必重开程序）")
    register("probe_imports", handle_probe_imports,
             "把三份业务源码各 import 一遍，验证冻结后 GUI 依赖已被空壳顶住")
    register("rd_clean", guarded("rd_clean", handle_rd_clean), "研发订单清洗 + 导出")
    register("rd_export_supplier", guarded("rd_export_supplier", handle_rd_export_supplier),
             "按供应商拆分导出（一供一表，用上次清洗结果）")
    register("rd_list_excel", handle_rd_list_excel, "把文件/文件夹摊平成 xlsx 列表")
    register("rd_settings", handle_rd_settings, "研发订单页设置（文件列表 / 输出目录记忆）")
    register("rd_preview", handle_rd_preview, "读回 xlsx 前 N 行做预览")
    register("list_sheets", handle_list_sheets, "列出 xlsx 的 sheet 名")
    register("cost_inspect", handle_cost_inspect, "BOM 探表：sheet 类型 / 列映射 / 手工 BOM 预览")
    register("cost_list_excel", handle_cost_list_excel, "把文件/文件夹摊平成 xlsx 列表")
    register("cost_prices", handle_cost_prices, "价格库探表：列候选 + 样本数据")
    register("cost_half_products", handle_cost_half_products, "识别同组半成品")
    register("cost_clean", guarded("cost_clean", handle_cost_clean), "BOM 成本核算 + 导出（含总览）")
    register("lead_reference", handle_lead_reference, "采购周期参考库探表")
    register("lead_clean", guarded("lead_clean", handle_lead_clean), "BOM 采购周期识别与导出")
    register("lead_backfill", guarded("lead_backfill", handle_lead_backfill), "从已填清单回填 BOM 采购周期")
    register("lead_library", handle_lead_library, "采购周期本地参考库导入和导出")
    register("cost_settings", handle_cost_settings, "设置读写 + 老配置（cleaner_config.json）迁移")
    register("cost_substitutes", handle_cost_substitutes, "本地电子料替代料库导入与状态查询")
    register("second_inspect", handle_second_inspect, "订单表探表：列候选 + 样本透视 + 自动列")
    register("second_list_excel", handle_second_list_excel, "把文件/文件夹摊平成 xlsx 列表")
    register("second_verified", handle_second_verified, "导入已验证二供清单")
    register("second_clean", guarded("second_clean", handle_second_clean), "BOM 二供识别 + 导出（硬件/非硬件/总览）")
    register("second_settings", handle_second_settings,
             "设置读写 + 老配置（second_source_config.json）迁移")
    register("project_export", handle_project_export,
             "导出用户标记的负责项目 Excel 表")

    # 仅供自动化验证取消/超时链路；必须显式开 RD_ENGINE_DEBUG=1 才注册
    if os.environ.get("RD_ENGINE_DEBUG") == "1":
        def handle_debug_sleep(params, ctx):
            total = float(params.get("seconds") or 30)
            n = max(int(params.get("steps") or 30), 1)
            for i in range(n):
                ctx.progress_span(0, 100, i, n, f"debug 睡了 {i + 1}/{n}")
                time.sleep(total / n)
            return {"slept": total}

        register("debug_sleep", handle_debug_sleep, "【调试】可控时长的空转，用来验取消")


# --------------------------------------------------------------- 任务派发器

class Busy(Exception):
    """已有长任务在执行。"""


class Dispatcher:
    """同一时刻只跑一个长任务，并支持从主循环取消它。"""

    def __init__(self, emit):
        self.emit = emit
        self._lock = threading.Lock()
        self._cur = None            # {"id","cmd","cancel": Event}
        self._idle = threading.Event()
        self._idle.set()

    # ---- 对外 ----

    def running(self):
        with self._lock:
            return dict(self._cur) if self._cur else None

    def submit(self, req_id, cmd, fn, params):
        ev = threading.Event()
        deadline = time.time() + 2.0
        while True:
            with self._lock:
                if self._cur is None:
                    self._cur = {"id": req_id, "cmd": cmd, "cancel": ev}
                    self._idle.clear()
                    break
                busy = self._cur["cmd"]
            # 上一个任务可能刚好在收尾（done 已发、_cur 还没清）：等一小会儿再判
            if time.time() > deadline:
                raise Busy(f"引擎正忙：{busy} 正在执行（可先 cancel）")
            time.sleep(0.02)
        t = threading.Thread(
            target=self._work, args=(req_id, cmd, fn, params, ev),
            name=f"task-{req_id}", daemon=True,
        )
        t.start()

    def cancel(self, req_id=None):
        """置取消位。返回一句能回给前端的话。"""
        with self._lock:
            cur = self._cur
        if cur is None:
            return {"cancelling": False, "reason": "当前没有任务在执行"}
        if req_id and str(req_id) != str(cur["id"]):
            return {"cancelling": False, "reason": f"id 不匹配（当前任务 id={cur['id']}）"}
        cur["cancel"].set()
        self.emit.log(cur["id"], "收到取消请求，正在安全点停止…", "warn")
        return {"cancelling": True, "id": cur["id"], "cmd": cur["cmd"]}

    def wait_idle(self, timeout=2.0):
        return self._idle.wait(timeout)

    # ---- 内部 ----

    def _work(self, req_id, cmd, fn, params, ev):
        ctx = Ctx(self.emit, req_id, ev)
        try:
            data = fn(params, ctx)
            self.emit.done(req_id, data if isinstance(data, dict) else {"result": data})
        except Cancelled as e:
            self.emit.cancelled(req_id, str(e) or "已取消")
        except Exception as e:
            self.emit.fail(req_id, e)
        finally:
            with self._lock:
                if self._cur and self._cur["id"] == req_id:
                    self._cur = None
                    self._idle.set()


# ------------------------------------------------------------ 父进程守护

def _start_parent_watchdog():
    """父进程（Tauri 壳）被强杀时，本进程 1s 内自退 —— 硬孤儿回收。

    只做 Windows；拿父进程句柄等它 signaled 即可，不需要任何第三方依赖。
    用 RD_ENGINE_NO_WATCHDOG=1 关闭（手工挂调试器时用）。

    ★ 看谁？**优先 RD_SHELL_PID（Rust 侧传进来的外壳真实 PID），而不是 os.getppid()**
      —— 这是踩出来的（verify_install 报「主程序被杀后引擎不残留」失败）：
      引擎是 PyInstaller **onefile**，`engine.exe` 先起一个 bootloader 进程解包到
      临时目录，再 spawn 出真正跑 Python 的子进程。所以从 Python 里看，`os.getppid()`
      拿到的是 **bootloader** 的 PID；而 bootloader 并不监视它自己的父进程，
      外壳被 taskkill /F 之后它还活着 → 看门狗永远不触发 → 硬孤儿。
      RD_SHELL_PID 是壳的真实 PID，看它才对。
    """
    if os.name != "nt" or os.environ.get("RD_ENGINE_NO_WATCHDOG") == "1":
        return None

    explicit = (os.environ.get("RD_SHELL_PID") or "").strip()
    if explicit.isdigit() and int(explicit) != os.getpid():
        target, from_shell = int(explicit), True
    else:
        target, from_shell = os.getppid(), False
    if not target:
        return None

    def loop():
        import ctypes

        k32 = ctypes.windll.kernel32
        SYNCHRONIZE = 0x00100000
        k32.OpenProcess.restype = ctypes.c_void_p
        k32.OpenProcess.argtypes = [ctypes.c_uint32, ctypes.c_int, ctypes.c_uint32]
        k32.WaitForSingleObject.argtypes = [ctypes.c_void_p, ctypes.c_uint32]

        # 外壳可能还没把进程对象稳定下来，重试几次再下结论
        h = 0
        for _ in range(5):
            h = k32.OpenProcess(SYNCHRONIZE, 0, target)
            if h:
                break
            time.sleep(0.2)
        if not h:
            if from_shell:
                # 壳明说了自己是哪个 PID，却连句柄都打不开 → 它已经不在了
                os._exit(0)
            return
        while True:
            if k32.WaitForSingleObject(h, 1000) == 0:   # 父进程已退出
                try:
                    sys.stderr.write(f"[watchdog] 外壳进程 {target} 已退出，引擎自退\n")
                    sys.stderr.flush()
                except Exception:
                    pass
                os._exit(0)

    t = threading.Thread(target=loop, name="parent-watchdog", daemon=True)
    t.start()
    return t


# ------------------------------------------------------------------ 主循环

def _fix_stdio():
    for stream in (sys.stdin, sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def main():
    _fix_stdio()
    emit = claim_stdout()          # ★ 必须在任何业务输出之前抢占 stdout
    _load_handlers()

    emit.ready(ENGINE_NAME, ENGINE_VERSION, {
        "commands": sorted(_HANDLERS),
        "pid": os.getpid(),
        # 诊断用：onefile 下 ppid 是 bootloader，shell_pid 才是 Tauri 壳
        "ppid": os.getppid(),
        "shell_pid": os.environ.get("RD_SHELL_PID", ""),
    })
    _start_parent_watchdog()

    d = Dispatcher(emit)

    while True:
        line = sys.stdin.readline()
        if not line:                # EOF —— 外壳关掉了管道
            # 先给正在跑的任务留 2s 收尾（别把输出文件写坏），然后**硬退**。
            # 不这么做的话，daemon 线程活着会让 python 卡在解释器退出阶段。
            d.cancel()
            d.wait_idle(2.0)
            os._exit(0)

        line = line.strip()
        if not line:
            continue

        try:
            req = json.loads(line)
        except Exception as e:
            emit.fail(None, f"请求不是合法 JSON：{e}", tb="")
            continue

        req_id = req.get("id")
        if req_id is not None:
            req_id = str(req_id)
        cmd = req.get("cmd") or ""
        params = req.get("params") or {}

        # ---- 取消：没有 handler，主循环直接处理 ----
        if cmd == "cancel":
            emit.done(req_id, d.cancel(params.get("id")))
            continue

        fn = _HANDLERS.get(cmd)
        if fn is None:
            emit.fail(req_id, f"未知指令：{cmd!r}",
                      tb=f"可用指令：{sorted(_HANDLERS)}")
            continue

        # ---- 其他插队指令（ping）：同步跑，不占长任务名额 ----
        if cmd in _INLINE:
            try:
                data = fn(params, Ctx(emit, req_id, None))
                emit.done(req_id, data if isinstance(data, dict) else {"result": data})
            except Exception as e:
                emit.fail(req_id, e)
            continue

        try:
            d.submit(req_id, cmd, fn, params)
        except Busy as e:
            emit.fail(req_id, str(e), tb="")


if __name__ == "__main__":
    main()
