//! Python 引擎（sidecar）的生命周期与通信。
//!
//! 分工：本模块只管「拉起进程 / 写一行 JSON / 按行读事件 / 回收进程 / 取消」，
//! 业务逻辑一律在引擎里（`engine/` 目录），Rust 侧不碰。
//!
//! 必须守住的约定：
//!   1. **只传路径，不传数据**。params 里出现的是文件路径，不是单元格内容。
//!      大表进管道会把 PIPE 缓冲打满，双方同时阻塞 → 挂死。
//!   2. **stdin / stdout 各自一把锁，且调用期间不持有全局锁**。
//!      v2.3.8 之前 `call()` 从头到尾攥着全局 Mutex，结果 `cancel` 根本拿不到锁
//!      —— 长任务一旦跑起来就**没法取消**。现在只管住进程表那一小段，
//!      读 stdout 期间只持 stdout 的锁，取消线程可以随时往 stdin 写。
//!   3. **stderr 必须持续读**。没人读的话，引擎往 stderr 写满一管（默认 4~64KB）
//!      就会阻塞在写操作上，表现为「引擎假死」。这里丢一个线程专门收进日志文件。
//!   4. **回包按 id 路由**。cancel 的回执（done，id 不同）不能被我方读循环当成
//!      当前任务的执行结果提前返回 —— 这是引入取消功能后最容易踩的坑。
//!   5. **回收要连整棵树**。引擎是 PyInstaller onefile，我们 spawn 出来的是
//!      bootloader，真正的 Python 在它下面。`child.kill()` 只杀外层 → 硬孤儿。
//!      强杀路径统一走 `taskkill /PID <pid> /T /F`；同时把本进程 PID 用
//!      `RD_SHELL_PID` 传给引擎，让引擎侧的守护线程也能自己退（三层兜底）。

use std::io::{BufRead, BufReader, Write};
use std::path::PathBuf;
use std::process::{Child, ChildStdin, ChildStdout, Command, Stdio};
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::{Arc, Mutex, OnceLock};
use std::time::{Duration, Instant};

use serde_json::Value;
use tauri::{AppHandle, Emitter};

/// 引擎事件（progress / log）转发给前端时用的事件名。
pub const EVENT: &str = "engine:event";

/// 任务被取消时 `call()` 返回的**哨兵字符串**（前端按它静默收尾，不弹错误）。
pub const CANCELLED: &str = "__cancelled__";

struct Handle {
    child: Child,
    stdin: Arc<Mutex<ChildStdin>>,
    stdout: Arc<Mutex<BufReader<ChildStdout>>>,
    how: String,
}

static ENGINE: OnceLock<Mutex<Option<Handle>>> = OnceLock::new();

/// 请求序号池（全进程唯一）。
static NEXT_ID: AtomicU64 = AtomicU64::new(1);

/// 长任务的「代次」：取消后看它有没有变，判断任务是否已经收敛。
static TASK_GEN: AtomicU64 = AtomicU64::new(0);
/// 最近的取消代次，用于去重。
static CANCEL_GEN: AtomicU64 = AtomicU64::new(0);

fn slot() -> &'static Mutex<Option<Handle>> {
    ENGINE.get_or_init(|| Mutex::new(None))
}

fn exe_dir() -> PathBuf {
    std::env::current_exe()
        .ok()
        .and_then(|p| p.parent().map(PathBuf::from))
        .unwrap_or_else(|| PathBuf::from("."))
}

/// 找 Python 解释器（仅 dev 模式用得到；冻结成 sidecar 后不需要）。
fn find_python() -> String {
    if let Ok(p) = std::env::var("RD_ENGINE_PYTHON") {
        if !p.is_empty() {
            return p;
        }
    }
    let local = exe_dir().join(".venv").join("Scripts").join("python.exe");
    if local.exists() {
        return local.to_string_lossy().into_owned();
    }
    // dev：cargo 产物在 src-tauri/target/release，项目 venv 在仓库另一处
    let proj = PathBuf::from(r"D:\calculator_python\pythonProject1\.venv\Scripts\python.exe");
    if proj.exists() {
        return proj.to_string_lossy().into_owned();
    }
    "python".to_string()
}

/// 定位引擎：返回 (可执行文件, 参数, 工作目录)。
///
/// 查找顺序：
///   1. exe 同级 `engine-lead.exe`（交期版）或 `engine.exe` —— 冻结后的正式形态
///   2. 从 exe 目录往上 3 层内找 `engine/engine_main.py` —— dev 形态
fn resolve_engine() -> Result<(PathBuf, Vec<String>, PathBuf), String> {
    let dir = exe_dir();

    for name in ["engine-v241.exe", "engine-v240.exe", "engine-lead-compact.exe", "engine-lead-backfill-format.exe", "engine-lead-backfill-keep-name.exe", "engine-lead-backfill-code.exe", "engine-lead-backfill-inputs.exe", "engine-lead-backfill.exe", "engine-lead-longest.exe", "engine-bom-inline.exe", "engine-lead-missing-source.exe", "engine-lead-missing.exe", "engine-second-module-prefix.exe", "engine-second-verified.exe", "engine-second-supplier.exe", "engine-second-module.exe", "engine-second-preview.exe", "engine-second-battery.exe", "engine-cost25.exe", "engine-cost24.exe", "engine-cost23.exe", "engine-cost22.exe", "engine-cost21.exe", "engine-cost20.exe", "engine-cost19.exe", "engine-cost18.exe", "engine-cost17.exe", "engine-lead-alt.exe", "engine-lead.exe", "engine.exe", "rd-engine.exe"] {
        let cand = dir.join(name);
        if cand.exists() {
            return Ok((cand, vec![], dir.clone()));
        }
    }

    let mut roots = vec![dir.clone()];
    let mut cur = dir.clone();
    for _ in 0..3 {
        match cur.parent() {
            Some(p) => {
                roots.push(PathBuf::from(p));
                cur = PathBuf::from(p);
            }
            None => break,
        }
    }
    for r in roots {
        let script = r.join("engine").join("engine_main.py");
        if script.exists() {
            let work = r.join("engine");
            return Ok((
                PathBuf::from(find_python()),
                vec![script.to_string_lossy().into_owned()],
                work,
            ));
        }
    }

    Err(format!(
        "找不到引擎：{} 下既没有 engine.exe，往上 3 层也没有 engine/engine_main.py",
        dir.display()
    ))
}

/// 拉起引擎（幂等）。返回一句人话状态，供 UI 展示。
pub fn start() -> Result<String, String> {
    let mut g = slot().lock().map_err(|_| "引擎状态锁被污染".to_string())?;

    if let Some(h) = g.as_mut() {
        if h.child.try_wait().ok().flatten().is_none() {
            return Ok(format!("引擎已在运行（{}）", h.how));
        }
    }

    let (prog, args, cwd) = resolve_engine()?;
    let dir = exe_dir();

    let mut cmd = Command::new(&prog);
    cmd.args(&args)
        .current_dir(&cwd)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .env("PYTHONIOENCODING", "utf-8")
        .env("PYTHONUTF8", "1")
        .env("PYTHONUNBUFFERED", "1")
        // ★ 把本进程 PID 交给引擎，引擎的父进程守护线程看它 —— 不能用 os.getppid()：
        //   引擎是 PyInstaller onefile，getppid() 拿到的是 bootloader 而不是本壳，
        //   壳被强杀时 bootloader 还活着 → 看门狗不触发 → 硬孤儿。
        .env("RD_SHELL_PID", std::process::id().to_string());

    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        const CREATE_NO_WINDOW: u32 = 0x0800_0000;
        cmd.creation_flags(CREATE_NO_WINDOW);
    }

    let mut child = cmd
        .spawn()
        .map_err(|e| format!("拉起引擎失败：{e}\n程序：{}\n目录：{}", prog.display(), cwd.display()))?;

    let stdin = child.stdin.take().ok_or("拿不到引擎 stdin")?;
    let mut stdout = BufReader::new(child.stdout.take().ok_or("拿不到引擎 stdout")?);

    // ★ stderr 必须有人读，否则写满管道会让引擎假死
    if let Some(se) = child.stderr.take() {
        let log = dir.join("engine.log");
        let banner = format!(
            "===== 引擎启动 {} =====\n程序: {}\n参数: {:?}\n工作目录: {}\n",
            now_stamp(),
            prog.display(),
            args,
            cwd.display()
        );
        std::thread::spawn(move || {
            if let Ok(mut f) = std::fs::File::create(&log) {
                let _ = f.write_all(banner.as_bytes());
                let _ = f.flush();
                for line in BufReader::new(se).lines().map_while(Result::ok) {
                    let _ = writeln!(f, "{line}");
                }
            }
        });
    }

    // 等 ready 握手
    let mut buf = String::new();
    let n = stdout
        .read_line(&mut buf)
        .map_err(|e| format!("读取引擎握手失败：{e}"))?;
    if n == 0 {
        return Err("引擎启动后立刻退出，没有握手（看 engine.log 里的报错）".to_string());
    }
    let ready: Value = serde_json::from_str(buf.trim())
        .map_err(|e| format!("引擎握手不是合法 JSON：{e} :: {}", buf.trim()))?;
    if ready.get("type").and_then(|t| t.as_str()) != Some("ready") {
        return Err(format!("引擎握手异常：{}", buf.trim()));
    }

    let ver = ready.get("version").and_then(|v| v.as_str()).unwrap_or("?");
    let how = format!("{} {}", prog.file_name().unwrap_or_default().to_string_lossy(), ver);

    *g = Some(Handle {
        child,
        stdin: Arc::new(Mutex::new(stdin)),
        stdout: Arc::new(Mutex::new(stdout)),
        how: how.clone(),
    });

    Ok(format!("引擎就绪（{how}）"))
}

fn now_stamp() -> String {
    // 只用于日志横幅，不追求格式化精度
    let secs = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_secs())
        .unwrap_or(0);
    format!("unix={secs}")
}

/// 取 stdin / stdout 句柄（只短暂持有进程表锁）。
fn channels() -> Result<(Arc<Mutex<ChildStdin>>, Arc<Mutex<BufReader<ChildStdout>>>), String> {
    let mut g = slot().lock().map_err(|_| "引擎状态锁被污染".to_string())?;
    let h = g.as_mut().ok_or("引擎未启动")?;
    Ok((h.stdin.clone(), h.stdout.clone()))
}

/// 进程已退出时清空句柄，让下次调用自动重启（并让 UI 的 status 显示 idle）。
fn mark_dead() {
    if let Ok(mut g) = slot().lock() {
        *g = None;
    }
}

fn send_line(stdin: &Arc<Mutex<ChildStdin>>, line: &str) -> Result<(), String> {
    let mut si = stdin.lock().map_err(|_| "引擎 stdin 锁被污染".to_string())?;
    let mut s = line.to_string();
    if !s.ends_with('\n') {
        s.push('\n');
    }
    si.write_all(s.as_bytes())
        .map_err(|e| format!("写入引擎失败（进程可能已退出）：{e}"))?;
    si.flush().map_err(|e| format!("flush 引擎输入失败：{e}"))
}

/// 发一条请求，读到**属于它自己 id 的** done 为止；中间进度/日志实时转发给前端。
pub fn call(app: &AppHandle, cmd: &str, params: Value) -> Result<Value, String> {
    start()?;

    let (stdin, stdout) = channels()?;
    let id = NEXT_ID.fetch_add(1, Ordering::SeqCst).to_string();

    TASK_GEN.fetch_add(1, Ordering::SeqCst);
    let gen = TASK_GEN.load(Ordering::SeqCst);

    let payload = serde_json::json!({ "id": &id, "cmd": cmd, "params": params });

    // ★★ 「发一行 → 读到自己的 done」必须是一个**原子事务**：先抢 stdout 锁，再发请求。
    //
    // 踩过（2026-10-16，症状是成本页卡 3 第 2 个起的价格库永远显示「探表中…」）：
    //   原来是 `send_line(...)` 在前、`stdout.lock()` 在后，于是两个并发请求会这样跑：
    //     ① A 抢到 stdout 锁，发出自己的请求，开始 read_line；
    //     ② B 把请求**也发了出去**，然后阻塞在 stdout 锁上；
    //     ③ 引擎是单任务模型（忙则 `raise Busy`），立刻给 B 回一条 busy 的 done；
    //     ④ 这条 done 的 id 是 B 的，A 读到后按 id 路由判定「不是我的」→ **直接丢弃**；
    //     ⑤ B 永远等不到自己的回执，卡在锁上不下车；**之后所有请求全排在这把锁后面**。
    //   而这条路径**每次启动都可能触发**：`app.js` 里三个页面的 init 互不 await，
    //   CostPage 自检/挂库时 `cost_prices` 要跑 20 s 以上，必然和 SecondPage 的请求撞上。
    //   前端看不到任何错误 —— 只是「界面卡住不动」，极难归因。
    //
    // 改到锁内发送之后，并发请求变成**排队**：引擎本来就是单任务，排队才是对的口径，
    // 既不会再触发 busy 拒绝，也不会有别人的 done 被丢弃。
    let mut so = stdout.lock().map_err(|_| "引擎 stdout 锁被污染".to_string())?;
    send_line(&stdin, &payload.to_string())?;

    let mut buf = String::new();
    loop {
        buf.clear();
        let n = so
            .read_line(&mut buf)
            .map_err(|e| format!("读取引擎输出失败：{e}"))?;
        if n == 0 {
            drop(so);
            mark_dead();
            return Err("引擎进程已退出（详见 engine.log）".to_string());
        }

        let ev: Value = match serde_json::from_str(buf.trim()) {
            Ok(v) => v,
            Err(e) => {
                let _ = app.emit(EVENT, serde_json::json!({
                    "type": "log",
                    "level": "warn",
                    "message": format!("引擎输出非法 JSON（已跳过）：{e} :: {}", buf.trim()),
                }));
                continue;
            }
        };

        match ev.get("type").and_then(|t| t.as_str()) {
            Some("done") => {
                // ★ 按 id 路由：cancel 的回执等其他请求的 done 不能当成我的结果
                let ev_id = ev.get("id").and_then(|v| v.as_str()).unwrap_or("");
                if !ev_id.is_empty() && ev_id != id {
                    let _ = app.emit(EVENT, ev);
                    continue;
                }
                // 任务收敛：清掉代次，取消看门狗据此判断
                if TASK_GEN.load(Ordering::SeqCst) == gen {
                    TASK_GEN.fetch_add(1, Ordering::SeqCst);
                }
                if ev.get("cancelled").and_then(|b| b.as_bool()).unwrap_or(false) {
                    return Err(CANCELLED.to_string());
                }
                if ev.get("ok").and_then(|b| b.as_bool()).unwrap_or(false) {
                    return Ok(ev.get("data").cloned().unwrap_or(Value::Null));
                }
                let msg = ev
                    .pointer("/error/message")
                    .and_then(|m| m.as_str())
                    .unwrap_or("引擎执行失败");
                let tb = ev
                    .pointer("/error/traceback")
                    .and_then(|m| m.as_str())
                    .unwrap_or("");
                return Err(if tb.is_empty() {
                    msg.to_string()
                } else {
                    format!("{msg}\n{tb}")
                });
            }
            Some("progress") | Some("log") => {
                let _ = app.emit(EVENT, ev);
            }
            // ready 之类：也转发过去，不阻断
            _ => {
                let _ = app.emit(EVENT, ev);
            }
        }
    }
}

/// 取消当前长任务。
///
/// 返回 (是否发出了取消, 人话说明)。取消后如果引擎在 `kill_after` 内没收敛，
/// 就强杀进程并把句柄清掉（下次调用会自动重启）——避免"取消按钮点了没反应"。
pub fn cancel(kill_after: Duration) -> (bool, String) {
    let running = {
        match slot().lock() {
            Ok(mut g) => match g.as_mut() {
                Some(h) => h.child.try_wait().ok().flatten().is_none(),
                None => false,
            },
            Err(_) => false,
        }
    };
    if !running {
        return (false, "引擎未在运行".to_string());
    }

    let (stdin, _) = match channels() {
        Ok(c) => c,
        Err(e) => return (false, e),
    };

    let id = format!("cancel-{}", NEXT_ID.fetch_add(1, Ordering::SeqCst));
    let payload = serde_json::json!({ "id": id, "cmd": "cancel", "params": {} });
    if let Err(e) = send_line(&stdin, &payload.to_string()) {
        return (false, e);
    }

    // 看门狗：超时未收敛就强杀
    let gen = TASK_GEN.load(Ordering::SeqCst);
    CANCEL_GEN.fetch_add(1, Ordering::SeqCst);
    let t0 = Instant::now();
    std::thread::spawn(move || {
        std::thread::sleep(kill_after);
        if TASK_GEN.load(Ordering::SeqCst) == gen {
            stop();
        }
        let _ = t0;
    });

    (true, "已发出取消请求".to_string())
}

/// 当前状态：是否在跑。
pub fn status() -> Value {
    let running = match slot().lock() {
        Ok(mut g) => match g.as_mut() {
            Some(h) => h.child.try_wait().ok().flatten().is_none(),
            None => false,
        },
        Err(_) => false,
    };
    serde_json::json!({ "running": running })
}

/// 停引擎：先关 stdin 让它 graceful 自退，超时再强杀。
pub fn stop() {
    let taken = match slot().lock() {
        Ok(mut g) => g.take(),
        Err(_) => None,
    };
    let Some(h) = taken else { return };

    // 关掉 stdin 与 stdout —— 引擎读到 EOF 会自退（引擎侧还有父进程守护兜底）
    let Handle {
        mut child,
        stdin,
        stdout,
        how: _,
    } = h;

    drop(stdin);
    drop(stdout);
    let start = Instant::now();
    while start.elapsed() < Duration::from_millis(800) {
        if child.try_wait().ok().flatten().is_some() {
            return;
        }
        std::thread::sleep(Duration::from_millis(50));
    }

    // ★ 强杀必须连**整棵树**一起杀。
    //   引擎是 PyInstaller onefile：`child` 只是外层 bootloader，真正跑 Python 的
    //   是它的子进程。只 `child.kill()` 会留下「引擎还在、谁也管不到」的硬孤儿
    //   （踩过：verify_install 报「主程序被杀后引擎不残留」失败）。
    //   taskkill /T 按 PID 杀进程树，一次收干净。
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        const CREATE_NO_WINDOW: u32 = 0x0800_0000;
        let _ = Command::new("taskkill")
            .args(["/PID", &child.id().to_string(), "/T", "/F"])
            .creation_flags(CREATE_NO_WINDOW)
            .output();
    }
    let _ = child.kill();
    let _ = child.wait();
}
