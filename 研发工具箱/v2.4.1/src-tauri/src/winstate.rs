//! 窗口尺寸记忆 —— 对齐 Python 线 v2.3.7 的 `window_geometry` 行为。
//!
//! Python 线把窗口几何写进 `toolbox_config.json`，下次启动 `_center()` 直接复用
//! （用户把窗口调成什么样，下次就还是什么样）。Tauri 线原来是每次回默认值，
//! 这里把这块补齐，存到应用配置目录的 `window.json`。
//!
//! 两个必须注意的点：
//!   1. **存的是逻辑像素**（CSS px），与 `tauri.conf.json` 的 width/height 同口径。
//!      存物理像素的话，换台不同缩放的机器恢复出来的大小就变了。
//!   2. **必须夹取**：显示器换了 / 分辨率变了，历史尺寸可能比屏幕还大；
//!      直接 set_size 会出现「窗口比屏幕大、标题栏抓不到」的死局。
//!   3. **拖动过程中不要写盘**：Resized 事件是连续的，每帧写一次文件既没必要又
//!      会伤 IO。这里只记在内存，后台线程 1.2s 稳定后才落盘。

use std::path::PathBuf;
use std::sync::Mutex;
use std::time::{Duration, SystemTime, UNIX_EPOCH};

use tauri::{AppHandle, LogicalSize, Manager, WindowEvent};

/// 下限与 tauri.conf.json 的 minWidth/minHeight 保持一致
const MIN_W: f64 = 900.0;
const MIN_H: f64 = 650.0;
/// 距屏幕边缘留的余量（否则最大化后标题栏可能贴边）
const MARGIN_W: f64 = 40.0;
const MARGIN_H: f64 = 80.0;

static PENDING: Mutex<Option<(f64, f64)>> = Mutex::new(None);
static LAST_SAVED: Mutex<Option<(f64, f64)>> = Mutex::new(None);

fn config_path(app: &AppHandle) -> Option<PathBuf> {
    app.path()
        .app_config_dir()
        .ok()
        .map(|d| d.join("window.json"))
}

/// 按当前显示器夹取尺寸。
fn clamp_to_screen(app: &AppHandle, w: f64, h: f64) -> (f64, f64) {
    let (mw, mh) = app
        .get_webview_window("main")
        .and_then(|win| win.current_monitor().ok().flatten().or_else(|| win.primary_monitor().ok().flatten()))
        .map(|m| {
            let s = m.scale_factor();
            (m.size().width as f64 / s, m.size().height as f64 / s)
        })
        .unwrap_or((1920.0, 1080.0));
    (
        w.min(mw - MARGIN_W).max(MIN_W),
        h.min(mh - MARGIN_H).max(MIN_H),
    )
}

fn read_saved(app: &AppHandle) -> Option<(f64, f64)> {
    let p = config_path(app)?;
    let txt = std::fs::read_to_string(p).ok()?;
    let v: serde_json::Value = serde_json::from_str(&txt).ok()?;
    let w = v.get("width")?.as_f64()?;
    let h = v.get("height")?.as_f64()?;
    if w < MIN_W || h < MIN_H {
        return None;
    }
    Some((w, h))
}

fn write_saved(app: &AppHandle, w: f64, h: f64) {
    let Some(p) = config_path(app) else { return };
    if let Some(dir) = p.parent() {
        let _ = std::fs::create_dir_all(dir);
    }
    let secs = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_secs())
        .unwrap_or(0);
    let body = serde_json::json!({
        "width": w, "height": h, "saved_at_unix": secs,
    });
    let _ = std::fs::write(&p, body.to_string());
    if let Ok(mut l) = LAST_SAVED.lock() {
        *l = Some((w, h));
    }
}

/// 启动时恢复上次尺寸，并挂上变化监听 + 后台落盘线程。
pub fn attach(app: &AppHandle) {
    if std::env::var_os("RD_WINDOW_PROBE_OUTPUT").is_some() { return; }
    if let Some((w, h)) = read_saved(app) {
        if let Some(win) = app.get_webview_window("main") {
            let (w, h) = clamp_to_screen(app, w, h);
            let _ = win.set_size(LogicalSize::new(w, h));
            let _ = win.center();
            if let Ok(mut l) = LAST_SAVED.lock() {
                *l = Some((w, h));
            }
            if let Ok(mut p) = PENDING.lock() {
                *p = Some((w, h));
            }
        }
    }

    if let Some(win) = app.get_webview_window("main") {
        let w2 = win.clone();
        win.on_window_event(move |e| {
            if let WindowEvent::Resized(size) = e {
                let scale = w2.scale_factor().unwrap_or(1.0);
                if scale > 0.0 {
                    if let Ok(mut p) = PENDING.lock() {
                        *p = Some((size.width as f64 / scale, size.height as f64 / scale));
                    }
                }
            }
        });
    }

    let app2 = app.clone();
    std::thread::spawn(move || loop {
        std::thread::sleep(Duration::from_millis(1200));
        let cur = PENDING.lock().ok().and_then(|p| *p);
        let Some((w, h)) = cur else { continue };
        let changed = LAST_SAVED
            .lock()
            .map(|l| *l != Some((w, h)))
            .unwrap_or(true);
        if changed {
            write_saved(&app2, w, h);
        }
    });
}

/// 退出前立刻落盘（后台线程可能还差一次 tick）。
pub fn flush(app: &AppHandle) {
    if std::env::var_os("RD_WINDOW_PROBE_OUTPUT").is_some() { return; }
    let cur = PENDING.lock().ok().and_then(|p| *p);
    if let Some((w, h)) = cur {
        let changed = LAST_SAVED
            .lock()
            .map(|l| *l != Some((w, h)))
            .unwrap_or(true);
        if changed {
            write_saved(app, w, h);
        }
    }
}
