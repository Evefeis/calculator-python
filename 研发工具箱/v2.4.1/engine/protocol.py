# -*- coding: utf-8 -*-
"""引擎协议层：JSON Lines over stdio。

设计要点（这几条是这套架构的命门，改之前先读完）：

1. **stdout 只跑协议**。业务代码里任何一个 print / 第三方库的告警输出都会污染
   管道，让 Rust 侧读到非法 JSON。所以本模块启动时就把 sys.stdout 抢占成协议
   专用流，把真正的 stdout 挪到 stderr。业务侧无需任何改动。
2. **只传路径，不传数据**。请求/响应里出现的是文件路径字符串，绝不放 DataFrame
   或单元格内容。大表进管道会把 PIPE 缓冲打满，两边同时阻塞 → 挂死。
3. **一行一个紧凑 JSON，写完立刻 flush**。Rust 侧按行读，不做粘包/拆包处理。
4. **主循环必须随时能读 stdin**（v2.3.8 新增）。handler 一律丢到 worker 线程里跑，
   否则长任务一执行就收不到 `cancel` —— 这是 v2.3.8 之前的结构性缺陷。

出站报文（引擎 → Rust），每行一个：
    {"v":1,"type":"ready","engine":"...","version":"..."}
    {"v":1,"id":"1","type":"progress","pct":40,"message":"..."}
    {"v":1,"id":"1","type":"log","level":"info","message":"..."}
    {"v":1,"id":"1","type":"done","ok":true,"data":{...}}
    {"v":1,"id":"1","type":"done","ok":false,"error":{"message":"...","traceback":"..."}}
    {"v":1,"id":"1","type":"done","ok":false,"cancelled":true,"error":{"message":"已取消"}}

入站报文（Rust → 引擎），每行一个：
    {"id":"1","cmd":"rd_clean","params":{...}}
    {"id":"2","cmd":"ping"}
    {"id":"3","cmd":"cancel","params":{}}      ← 取消当前正在跑的长任务
"""

import datetime as _dt
import json
import os
import sys
import threading
import time
import traceback

PROTOCOL_VERSION = 1


# ------------------------------------------------------------------ 出站值规范化
#
# ★ 为什么必须有一层「值规范化」：openpyxl 读出来的单元格值**不是** JSON 原生类型。
#   日期格是 datetime.date / datetime.datetime（还是 datetime.time、Decimal、
#   timedelta……），直接 json.dumps 会抛
#       TypeError: Object of type datetime is not JSON serializable
#   而这是在**协议层序列化时**炸，整份回包丢掉 —— 前端只看到一句
#   「探表失败」，完全不知道只是一个日期格没转。
#   （v2.3.8 之前 cost_inspect 就是这么挂的：二供 / RD 各自记得转，
#     成本页漏了两处出口。）
#
#   两道防线：
#     ① 业务侧走 `jsonable()` 显式转 —— 决定显示口径（哪个字段长什么样）
#     ② 协议侧给 json.dumps 挂 `default=json_default` —— **不许因为一个值的
#        类型把整条通道打断**，宁可退化成字符串


def _fmt_dt(v):
    """日期 / 时间的显示口径（与 `handlers_second` 原先的 `_jsonable` 对齐）。

    纯日期不带时间（BOM 表里的「日期」列大多如此），带时分秒才补上 ——
    避免预览表里出现一整列 `2024-05-29 00:00:00`。
    """
    if isinstance(v, _dt.datetime):
        if (v.hour, v.minute, v.second, v.microsecond) == (0, 0, 0, 0):
            return v.strftime("%Y-%m-%d")
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, _dt.date):
        return v.strftime("%Y-%m-%d")
    return v.strftime("%H:%M:%S")          # datetime.time


def jsonable(v):
    """把单元格值整成能过 JSON 的形式（业务侧出口用，会话定显示口径）。

    NaN / ±Inf 也不是合法 JSON（`json.dumps` 会吐 `NaN` 字面量，Rust 侧
    serde_json 解析直接失败），所以一并转成字符串。
    """
    if v is None or isinstance(v, (str, bool)):
        return v
    if isinstance(v, (_dt.datetime, _dt.date, _dt.time)):
        return _fmt_dt(v)
    if isinstance(v, (int, float)):
        f = float(v)
        if f != f or f in (float("inf"), float("-inf")):
            return str(v)
        return v
    return str(v)


def json_default(o):
    """`json.dumps(default=...)` 的兜底 —— 出站报文的最后一道防线。

    走到这里的都是「业务侧没显式转过」的值。**不能抛异常**：抛了整份回包就没了，
    而调用方（handler）那边拿到的错误信息只能说明是一个类型问题，定位成本极高。
    退化成字符串，用户至少能看到内容，日志里也留得下证据。
    """
    if isinstance(o, (_dt.datetime, _dt.date, _dt.time)):
        return _fmt_dt(o)
    if isinstance(o, (set, frozenset)):
        return list(o)
    if isinstance(o, bytes):
        return o.decode("utf-8", "replace")
    return str(o)


# ------------------------------------------------------------------ 入参路径校验

def ensure_workbook(path):
    """校验「这是一个 openpyxl 读得了的工作簿」，并给出**中文**错误。

    ★ 为什么要单独做这一层：openpyxl 对 .xls / .csv 会抛英文的
      `InvalidFileException: ... Supported formats are: .xlsx,.xlsm,...`。
      直接丢给前端，用户看到的是一句看不懂的英文 + 一长串格式名，
      观感就是「工具又坏了」，而实际上只是他选错了格式。
      （文件选择对话框里**曾经**把 xls / csv 列成推荐格式，更容易踩。）

    返回 None；不合法直接 raise ValueError（会被 handler 层包成标准的
    `{"ok":false,"error":{...}}` 回给前端，卡片上显示「读取失败：<原因>」）。
    """
    if not path:
        raise ValueError("没有指定文件（路径为空）")
    if not os.path.exists(path):
        raise ValueError(f"文件不存在：{path}")
    if os.path.isdir(path):
        raise ValueError(f"这是一条目录，不是 Excel 文件：{path}\n请指定到具体的 .xlsx 文件。")

    ext = os.path.splitext(str(path))[1].lower()
    if ext in (".xlsx", ".xlsm"):
        return None

    name = os.path.basename(str(path))
    if ext == ".xls":
        raise ValueError(
            f"读不了 .xls（Excel 97-2003 老格式）：{name}\n"
            "请在 Excel 里「另存为 → .xlsx」之后再选。")
    if ext in (".csv", ".txt", ".tsv"):
        raise ValueError(
            f"这不是 Excel 工作簿：{name}\n"
            "csv / txt 没有工作表结构，请先导入 Excel 并另存为 .xlsx。")
    raise ValueError(
        f"不是 Excel 工作簿：{name}（扩展名 {ext or '缺失'}）\n"
        "只支持 .xlsx / .xlsm。")


class Cancelled(Exception):
    """用户 / 外壳发起了取消。

    handler 只管在**安全点**调 `ctx.check_cancel()`，本异常由 dispatcher 统一
    转成 cancelled 报文；业务代码不需要各自 try。
    """


class Emitter:
    """把事件序列化成一行一个 JSON 写出去。线程安全（worker 线程可直接用）。"""

    def __init__(self, stream=None):
        self._stream = stream if stream is not None else sys.stdout
        self._lock = threading.Lock()

    def write(self, obj):
        line = json.dumps(obj, ensure_ascii=False, separators=(",", ":"),
                          default=json_default)
        try:
            with self._lock:
                self._stream.write(line + "\n")
                self._stream.flush()
        except Exception:
            # 管道已断（外壳退出）：不能再抛，否则 worker 线程里的异常会污染判责
            pass

    # ---- 具体事件 ----

    def ready(self, engine, version, extra=None):
        obj = {
            "v": PROTOCOL_VERSION,
            "type": "ready",
            "engine": engine,
            "version": version,
        }
        if extra:
            obj.update(extra)
        self.write(obj)

    def progress(self, req_id, pct, message=""):
        self.write({
            "v": PROTOCOL_VERSION,
            "id": req_id,
            "type": "progress",
            "pct": int(pct),
            "message": message,
        })

    def log(self, req_id, message, level="info"):
        self.write({
            "v": PROTOCOL_VERSION,
            "id": req_id,
            "type": "log",
            "level": level,
            "message": message,
        })

    def done(self, req_id, data=None):
        self.write({
            "v": PROTOCOL_VERSION,
            "id": req_id,
            "type": "done",
            "ok": True,
            "data": data or {},
        })

    def fail(self, req_id, message, tb=None):
        self.write({
            "v": PROTOCOL_VERSION,
            "id": req_id,
            "type": "done",
            "ok": False,
            "error": {
                "message": str(message),
                "traceback": tb if tb is not None else traceback.format_exc(),
            },
        })

    def cancelled(self, req_id, message="已取消"):
        """取消是**正常结果**，不是错误：单独给 cancelled 标志，前端据此静默收尾。"""
        self.write({
            "v": PROTOCOL_VERSION,
            "id": req_id,
            "type": "done",
            "ok": False,
            "cancelled": True,
            "error": {"message": message, "traceback": ""},
        })


class Ctx:
    """传给 handler 的上下文：出进度、写日志、查取消。"""

    def __init__(self, emit, req_id, cancel_event=None):
        self._emit = emit
        self.req_id = req_id
        self._cancel = cancel_event
        self._t0 = time.time()

    # ---- 输出 ----

    def progress(self, pct, message=""):
        self._emit.progress(self.req_id, pct, message)

    def log(self, message, level="info"):
        self._emit.log(self.req_id, message, level)

    def log_cb(self):
        """给业务模块注入用的单参数回调（对齐 `account_v2.9.3._LOG_CALLBACK['fn']`）。

        业务模块可能从工作线程调用它 —— Emitter 自带锁，是线程安全的。
        """
        return lambda msg: self.log(str(msg))

    # ---- 取消 ----

    @property
    def cancelled(self):
        return self._cancel is not None and self._cancel.is_set()

    def check_cancel(self, note=""):
        """在安全点调用：已取消就抛 Cancelled，由 dispatcher 统一回报文。"""
        if self.cancelled:
            raise Cancelled(note or "已取消")

    def elapsed(self):
        return time.time() - self._t0

    def progress_span(self, lo, hi, i, n, message=""):
        """把 [lo, hi] 区间的进度按 i/n 折算，省得每个 handler 各算一遍。"""
        n = max(int(n), 1)
        pct = lo + (hi - lo) * min(max(i, 0), n) / n
        self.progress(pct, message)
        self.check_cancel()


def claim_stdout():
    """抢占 stdout 给协议用，把业务侧的 print 全部导向 stderr。

    必须在任何 handler 被调用之前执行。返回协议专用的 Emitter。
    没这一步，pandas/openpyxl 的一句 UserWarning 就能让整条链路读崩。
    """
    real_stdout = sys.stdout
    try:
        real_stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    sys.stdout = sys.stderr
    return Emitter(stream=real_stdout)
