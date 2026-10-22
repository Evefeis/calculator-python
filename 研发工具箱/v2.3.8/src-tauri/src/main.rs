// 派能科技 · 研发工具箱（Tauri 线 v2.3.8）
//
// 三层分工：
//   ui/          Web 前端（纯静态 HTML/JS，零 npm 依赖）
//   本文件+engine.rs  Rust 薄壳 —— 只管窗口、原生对话框、引擎生死
//   engine/      Python 引擎 sidecar —— 业务逻辑全在这里，与 Python 线共用同一份源码
//
// 与 Python 线 v2.3.7 的关系：源码/配置口径完全独立，互不影响。

#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod engine;
mod winstate;

use std::path::{Path, PathBuf};
use std::process::Command;
use std::time::Duration;

use serde_json::Value;
use tauri::Manager;                     // app.path()：拿配置目录给设置页用
use tauri_plugin_dialog::{DialogExt, FilePath};

const APP_NAME: &str = "研发工具箱";
const APP_VERSION: &str = "v2.3.8";
const APP_LINE: &str = "tauri";

/// 取消后等引擎收敛的时间；超时由 engine::cancel 强杀
const CANCEL_GRACE: Duration = Duration::from_millis(8000);

fn file_path_to_string(p: FilePath) -> String {
    match p.into_path() {
        Ok(buf) => buf.to_string_lossy().into_owned(),
        Err(_) => String::new(),
    }
}

/// 应用自述信息（前端启动时拉一次，用于标题栏/状态栏）
#[tauri::command]
fn cmd_app_info(app: tauri::AppHandle) -> Value {
    let eng = engine::status();
    // ★ 自动化自检开关，格式 RD_SELFTEST="<源文件>|<输出目录>"。
    //   二供识别另用 RD_SELFTEST_SECOND="<BOM或目录>|<输出目录>|<订单库路径,逗号分隔>"。
    //   只在打包联调 / 回归时由脚本设置；正常启动时这些变量不存在，行为完全不变。
    let selftest = std::env::var("RD_SELFTEST").ok();
    let cost_selftest = std::env::var("RD_SELFTEST_COST").ok();
    let second_selftest = std::env::var("RD_SELFTEST_SECOND").ok();
    // 只挂价格参考库（分号分隔），不跑核算 —— 用于验证「添加参考库」这条界面路径。
    // 踩过：addDbs 原来「先渲染、后 await 探表、探完不重绘」，
    // 界面会永远停在 `识别列 = -` / `样本透视 = <名> · undefined`，只看截图极难判断。
    let cost_selftest_dbs = std::env::var("RD_SELFTEST_COST_DBS").ok();
    // 界面自检：RD_UI_PAGE 直接落到指定页、RD_UI_THEME 强制主题（截图 / 联调用，正常启动无影响）
    let ui_page = std::env::var("RD_UI_PAGE").ok();
    let ui_theme = std::env::var("RD_UI_THEME").ok();
    // 供应商面板自动展开（只给截图脚本用：面板在卡片内展开会改变整页高度，
    // 用鼠标点容易和滚动打架，直接用开关驱动更确定）
    let ui_sup_open = std::env::var("RD_UI_SUP").ok();
    // 设置页要显示 / 打开配置目录（window.json、各工具的上次选择都在这里）
    let config_dir = app
        .path()
        .app_config_dir()
        .map(|p| p.to_string_lossy().into_owned())
        .unwrap_or_default();
    serde_json::json!({
        "name": APP_NAME,
        "version": APP_VERSION,
        "line": APP_LINE,
        "engine": if eng["running"].as_bool().unwrap_or(false) { "running" } else { "idle" },
        "config_dir": config_dir,
        // 设置页列「业务源码 x / 3」用（对齐 Python 线 TOOLS 的三条）
        "tools": [
            { "key": "cost",   "name": "BOM 成本核算", "file": "account_v2.9.3.py" },
            { "key": "second", "name": "BOM 二供识别", "file": "BOM二供识别工具.py" },
            { "key": "rd",     "name": "研发订单清洗", "file": "everyweek_RD_PO.py" },
        ],
        "selftest": selftest,
        "selftest_cost": cost_selftest,
        "selftest_second": second_selftest,
        "selftest_cost_dbs": cost_selftest_dbs,
        "ui_page": ui_page,
        "ui_theme": ui_theme,
        "ui_sup_open": ui_sup_open,
    })
}

/// 选一个源文件（研发订单 / BOM / 二供表）
#[tauri::command]
async fn cmd_pick_input_file(app: tauri::AppHandle, title: Option<String>) -> Option<String> {
    let t = title.unwrap_or_else(|| "选择源文件".to_string());
    let picked = app
        .dialog()
        .file()
        .set_title(t)
        // ★ 只列 openpyxl 真读得了的格式。以前这里挂着 xls / csv，但 openpyxl
        //   读不了它们（xls 要 xlrd、csv 根本不是工作簿）—— 用户选中后只会撞一条
        //   英文 `InvalidFileException`，看着就像「又坏了」。留「所有文件」兜底，
        //   但不再主动引导用户去选。
        .add_filter("Excel 工作簿", &["xlsx", "xlsm"])
        .add_filter("所有文件", &["*"])
        .blocking_pick_file()
        .map(file_path_to_string);
    match picked {
        Some(s) if !s.is_empty() => Some(s),
        _ => None,
    }
}

/// 把前端记的「上次路径」解析成对话框起始目录。
///
/// 前端存的是**完整路径**（选文件时是文件、选目录时是目录），这里统一处理：
///   目录 → 原样用；文件 → 取父目录；已不存在 → 不给（交给系统默认）。
/// 不在前端切 dirname 的原因：`D:\x.xlsx` 这种根目录下的文件会切出 `D:`，
/// `Path::parent()` 才是对的。
fn start_dir_of(p: Option<&str>) -> Option<PathBuf> {
    let s = p.unwrap_or("").trim();
    if s.is_empty() {
        return None;
    }
    let path = Path::new(s);
    let dir = if path.is_dir() {
        path.to_path_buf()
    } else if path.is_file() {
        path.parent()?.to_path_buf()
    } else {
        return None;
    };
    if dir.is_dir() { Some(dir) } else { None }
}

/// 选多个文件（BOM 支持多份 / 价格参考库支持多份，对应 Python 线的可多选）
#[tauri::command(rename_all = "camelCase")]
async fn cmd_pick_input_files(app: tauri::AppHandle, title: Option<String>,
                              start_dir: Option<String>) -> Vec<String> {
    let t = title.unwrap_or_else(|| "选择文件（可多选）".to_string());
    let mut dlg = app
        .dialog()
        .file()
        .set_title(t)
        // ★ 只列 openpyxl 真读得了的格式。以前这里挂着 xls / csv，但 openpyxl
        //   读不了它们（xls 要 xlrd、csv 根本不是工作簿）—— 用户选中后只会撞一条
        //   英文 `InvalidFileException`，看着就像「又坏了」。留「所有文件」兜底，
        //   但不再主动引导用户去选。
        .add_filter("Excel 工作簿", &["xlsx", "xlsm"])
        .add_filter("所有文件", &["*"]);
    // 起始目录由前端按用途分开记（PickDir：输入位置 / 输出目录各一套），
    // 不传就交给系统默认。
    if let Some(d) = start_dir_of(start_dir.as_deref()) {
        dlg = dlg.set_directory(d);
    }
    let picked = dlg.blocking_pick_files();
    match picked {
        Some(list) => list
            .into_iter()
            .map(file_path_to_string)
            .filter(|s| !s.is_empty())
            .collect(),
        None => Vec::new(),
    }
}

/// 选一个目录（输出目录 / 价格参考库所在目录）
#[tauri::command(rename_all = "camelCase")]
async fn cmd_pick_dir(app: tauri::AppHandle, title: Option<String>,
                      start_dir: Option<String>) -> Option<String> {
    let t = title.unwrap_or_else(|| "选择目录".to_string());
    let mut dlg = app.dialog().file().set_title(t);
    if let Some(d) = start_dir_of(start_dir.as_deref()) {
        dlg = dlg.set_directory(d);
    }
    let picked = dlg.blocking_pick_folder().map(file_path_to_string);
    match picked {
        Some(s) if !s.is_empty() => Some(s),
        _ => None,
    }
}

/// 在资源管理器里打开目录（是文件就选中它）
#[tauri::command]
fn cmd_open_folder(path: String) -> Result<(), String> {
    let p = PathBuf::from(&path);
    if !p.exists() {
        return Err(format!("路径不存在：{}", path));
    }
    let mut cmd = Command::new("explorer");
    if p.is_file() {
        cmd.arg("/select,").arg(&p);
    } else {
        cmd.arg(&p);
    }
    cmd.spawn()
        .map(|_| ())
        .map_err(|e| format!("打开资源管理器失败：{}", e))
}

// ---------------------------------------------------------------- 引擎通道

/// 拉起引擎（幂等）。前端启动时调一次即可，后续 cmd_engine_call 也会自动兜底。
#[tauri::command]
async fn cmd_engine_start() -> Result<String, String> {
    tauri::async_runtime::spawn_blocking(engine::start)
        .await
        .map_err(|e| e.to_string())?
}

/// 调一条引擎指令。中间进度/日志通过 `engine:event` 事件实时推给前端。
#[tauri::command]
async fn cmd_engine_call(
    app: tauri::AppHandle,
    cmd: String,
    params: Option<Value>,
) -> Result<Value, String> {
    let params = params.unwrap_or(Value::Object(Default::default()));
    tauri::async_runtime::spawn_blocking(move || engine::call(&app, &cmd, params))
        .await
        .map_err(|e| e.to_string())?
}

/// 取消当前长任务。立刻返回；正在等结果的 cmd_engine_call 会以 `__cancelled__` 收尾。
#[tauri::command]
async fn cmd_engine_cancel() -> Value {
    tauri::async_runtime::spawn_blocking(move || {
        let (sent, msg) = engine::cancel(CANCEL_GRACE);
        serde_json::json!({ "sent": sent, "message": msg })
    })
    .await
    .unwrap_or_else(|e| serde_json::json!({ "sent": false, "message": e.to_string() }))
}

#[tauri::command]
fn cmd_engine_status() -> Value {
    engine::status()
}

#[tauri::command]
fn cmd_engine_stop() {
    engine::stop();
}

#[tauri::command]
fn cmd_quit(app: tauri::AppHandle) {
    winstate::flush(&app);
    engine::stop();
    app.exit(0);
}

fn main() {
    let app = tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .setup(|app| {
            // 恢复上次窗口尺寸（对齐 Python 线 window_geometry 的记忆行为）
            winstate::attach(app.handle());
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            cmd_app_info,
            cmd_pick_input_file,
            cmd_pick_input_files,
            cmd_pick_dir,
            cmd_open_folder,
            cmd_engine_start,
            cmd_engine_call,
            cmd_engine_cancel,
            cmd_engine_status,
            cmd_engine_stop,
            cmd_quit
        ])
        .build(tauri::generate_context!())
        .expect("tauri build failed");

    // 退出时回收引擎，别留孤儿进程。
    // （引擎自身也有两道兜底：stdin 一关就自退 + 父进程守护线程，
    //   所以这里是第三层保险。）
    app.run(|handle, event| {
        if let tauri::RunEvent::Exit = event {
            winstate::flush(handle);
            engine::stop();
        }
    });
}
