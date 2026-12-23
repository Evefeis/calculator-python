use std::ffi::c_void;
use std::hash::{Hash, Hasher};
use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::{Child, Command};
use std::sync::Mutex;
use serde::{Deserialize, Serialize};
use tauri::Manager;

const HOST: &[u8] = include_bytes!(concat!(env!("OUT_DIR"), "/native-preview.exe"));
static SESSION: Mutex<Option<Session>> = Mutex::new(None);
struct Session {
    child: Child,
    state_path: PathBuf,
    state: serde_json::Value,
    slot: isize,
    host: Option<isize>,
    host_size: Option<(i32, i32)>,
    last_layout: Option<PreviewLayout>,
}

#[link(name = "user32")]
extern "system" {
    fn IsWindow(window: isize) -> i32;
    fn GetWindowThreadProcessId(window: isize, process: *mut u32) -> u32;
    fn SetWindowPos(window: isize, after: isize, x: i32, y: i32, width: i32, height: i32, flags: u32) -> i32;
    fn ShowWindow(window: *mut c_void, command: i32) -> i32;
    fn CreateWindowExW(ex_style: u32, class: *const u16, title: *const u16,
        style: u32, x: i32, y: i32, width: i32, height: i32,
        parent: *mut c_void, menu: *mut c_void, instance: *mut c_void, param: *mut c_void) -> *mut c_void;
    fn DestroyWindow(window: *mut c_void) -> i32;
    fn PostMessageW(window: isize, message: u32, wparam: usize, lparam: isize) -> i32;
    fn SetWindowRgn(window: isize, region: isize, redraw: i32) -> i32;
}
#[link(name = "gdi32")]
extern "system" {
    fn CreateRectRgn(left: i32, top: i32, right: i32, bottom: i32) -> isize;
    fn DeleteObject(object: isize) -> i32;
}

// This HWND belongs to the main window thread. Windows moves it with its
// parent, while Excel/WPS can be busy painting or loading a workbook.
fn apply_layout(session: &mut Session, layout: &PreviewLayout) -> Result<bool, String> {
    let old = session.last_layout.as_ref();
    unsafe {
        if !layout.visible || layout.clip_width <= 0 || layout.clip_height <= 0 {
            if old.is_some_and(|previous| previous.visible) { ShowWindow(session.slot as _, 0); }
            session.last_layout = Some(layout.clone());
            return Ok(true);
        }
        let size = (layout.width.max(1), layout.height.max(1));
        if old.map_or(true, |previous| (previous.x, previous.y, previous.width, previous.height)
                != (layout.x, layout.y, layout.width, layout.height))
            && SetWindowPos(session.slot, 0, layout.x, layout.y, size.0, size.1, 0x0114) == 0 {
            return Err("无法更新预览窗口位置".into());
        }
        if old.map_or(true, |previous| previous.clip_bounds() != layout.clip_bounds()) {
            let (left, top, right, bottom) = layout.clip_bounds();
            let region = CreateRectRgn(left, top, right, bottom);
            if region == 0 { return Err("无法更新预览裁剪区域".into()); }
            if SetWindowRgn(session.slot, region, 1) == 0 {
                DeleteObject(region);
                return Err("无法应用预览裁剪区域".into());
            }
        }
        if session.host.is_none() {
            session.host = std::fs::read_to_string(session.state_path.with_extension("json.hwnd"))
                .ok().and_then(|value| value.trim().parse().ok());
        }
        let Some(host) = session.host else { return Ok(false); };
        let mut process = 0;
        if IsWindow(host) == 0 || GetWindowThreadProcessId(host, &mut process) == 0 || process != session.child.id() {
            return Err("预览窗口已退出，请重新切换原样预览".into());
        }
        if session.host_size != Some(size) {
            // Do not block the main window while the provider updates its grid.
            if SetWindowPos(host, 0, 0, 0, size.0, size.1, 0x4114) == 0 {
                return Err("无法更新原样表格大小".into());
            }
            session.host_size = Some(size);
        }
        if old.map_or(true, |previous| !previous.visible) {
            // HWND_TOP | SWP_SHOWWINDOW | SWP_NOACTIVATE | SWP_NOMOVE | SWP_NOSIZE.
            SetWindowPos(session.slot, 0, 0, 0, 0, 0, 0x0053);
        }
        session.last_layout = Some(layout.clone());
    }
    Ok(true)
}

#[derive(Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PreviewLayout {
    x: i32, y: i32, width: i32, height: i32,
    clip_x: i32, clip_y: i32, clip_width: i32, clip_height: i32, visible: bool,
}
impl PreviewLayout {
    fn clip_bounds(&self) -> (i32, i32, i32, i32) {
        (self.clip_x, self.clip_y, self.clip_x + self.clip_width, self.clip_y + self.clip_height)
    }
}

fn write_state(session: &Session) -> Result<(), String> {
    std::fs::write(&session.state_path, serde_json::to_vec(&session.state).map_err(|e| e.to_string())?).map_err(|e| e.to_string())
}

#[tauri::command]
pub fn cmd_native_preview(app: tauri::AppHandle, window: tauri::WebviewWindow, paths: Vec<String>, selected: Option<String>, layout: PreviewLayout, generation: Option<u64>) -> Result<(), String> {
    if paths.is_empty() || paths.len() > 1000 { return Err("请先生成并选择结果文件".into()); }
    let selected = selected.filter(|p| paths.contains(p)).unwrap_or_else(|| paths[0].clone());
    let path = Path::new(&selected);
    let extension = path.extension().and_then(|s| s.to_str()).unwrap_or("").to_ascii_lowercase();
    if !path.is_absolute() || !path.is_file() || !["xlsx", "xlsm", "xls", "xlsb"].contains(&extension.as_str()) {
        return Err(format!("无法预览此工作簿（文件可能已移动）：{}", selected));
    }
    let parent = window.hwnd().map_err(|e| e.to_string())?.0 as isize;
    let mut guard = SESSION.lock().map_err(|e| e.to_string())?;
    if let Some(session) = guard.as_mut() {
        if session.child.try_wait().map_err(|e| e.to_string())?.is_none() {
            apply_layout(session, &layout)?;
            if session.state["selected"].as_str() != Some(&selected)
                || session.state["generation"].as_u64() != generation {
                session.state["selected"] = serde_json::json!(selected);
                session.state["generation"] = serde_json::json!(generation);
                session.state["revision"] = serde_json::json!(session.state["revision"].as_u64().unwrap_or(0) + 1);
                let mut helper_layout = layout.clone();
                helper_layout.x = 0;
                helper_layout.y = 0;
                session.state["layout"] = serde_json::json!(helper_layout);
                write_state(session)?;
                if let Some(host) = session.host {
                    unsafe { PostMessageW(host, 0x8001, 0, 0); }
                }
            }
            return Ok(());
        }
    }
    if let Some(session) = guard.take() {
        unsafe { DestroyWindow(session.slot as _); }
        let _ = std::fs::remove_file(session.state_path.with_extension("json.hwnd"));
        let _ = std::fs::remove_file(session.state_path);
    }
    let cache = app.path().app_cache_dir().map_err(|e| e.to_string())?.join("native-preview");
    std::fs::create_dir_all(&cache).map_err(|e| e.to_string())?;
    let mut hasher = std::collections::hash_map::DefaultHasher::new();
    HOST.hash(&mut hasher);
    let helper = cache.join(format!("preview-{:x}.exe", hasher.finish()));
    if !helper.exists() { std::fs::write(&helper, HOST).map_err(|e| e.to_string())?; }
    let nonce = std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map_err(|e| e.to_string())?.as_nanos();
    let state_path = cache.join(format!("embedded-{}-{}.json", std::process::id(), nonce));
    let class: Vec<u16> = "STATIC".encode_utf16().chain(Some(0)).collect();
    // WS_CHILD | WS_CLIPSIBLINGS | WS_CLIPCHILDREN. Start hidden until the host registers.
    let slot = unsafe { CreateWindowExW(0, class.as_ptr(), std::ptr::null(), 0x46000000,
        layout.x, layout.y, layout.width.max(1), layout.height.max(1), parent as _, std::ptr::null_mut(), std::ptr::null_mut(), std::ptr::null_mut()) as isize };
    if slot == 0 { return Err("无法创建内嵌预览区域".into()); }
    let mut helper_layout = layout.clone();
    helper_layout.x = 0;
    helper_layout.y = 0;
    let state = serde_json::json!({"embedded": true, "directLayout": true, "slotLayout": true,
        "parent": slot as i64, "selected": selected, "layout": helper_layout,
        "generation": generation, "shutdown": false, "revision": 1});
    let launched = (|| -> Result<Child, String> {
        std::fs::write(&state_path, serde_json::to_vec(&state).map_err(|e| e.to_string())?).map_err(|e| e.to_string())?;
        Command::new(&helper).arg(&state_path).creation_flags(0x08000000).spawn()
            .map_err(|e| format!("内嵌预览启动失败：{}", e))
    })();
    let child = match launched {
        Ok(child) => child,
        Err(error) => {
            unsafe { DestroyWindow(slot as _); }
            let _ = std::fs::remove_file(&state_path);
            return Err(error);
        }
    };
    *guard = Some(Session { child, state_path, state, slot, host: None, host_size: None, last_layout: None });
    Ok(())
}

#[tauri::command]
pub fn cmd_native_preview_layout(layout: PreviewLayout) -> Result<bool, String> {
    let mut guard = SESSION.lock().map_err(|e| e.to_string())?;
    if let Some(session) = guard.as_mut() {
        if session.child.try_wait().map_err(|e| e.to_string())?.is_some() {
            unsafe { ShowWindow(session.slot as _, 0); }
            return Err("原样预览组件已退出，可重新切换到原样预览".into());
        }
        return apply_layout(session, &layout);
    }
    Ok(true)
}

pub fn stop() {
    if let Ok(mut guard) = SESSION.lock() {
        if let Some(session) = guard.as_mut() {
            session.state["shutdown"] = serde_json::json!(true);
            let _ = write_state(session);
            if let Some(host) = session.host {
                unsafe { PostMessageW(host, 0x8001, 0, 0); }
            }
        }
    }
}
