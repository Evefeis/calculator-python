//! Built-in reference books. Only allowlisted documents can be opened.
use std::path::Path;
use tauri::Manager;

fn document(id: &str) -> Result<(&'static str, &'static [u8]), String> {
    match id {
        "scenes" => Ok(("储能应用场景与产品拆解图册_全图高清立体版.pdf", include_bytes!("../../resources/learning/storage-scenes.pdf"))),
        "basics" => Ok(("采购看得懂的储能入门图解_知识学习版.pdf", include_bytes!("../../resources/learning/storage-basics.pdf"))),
        _ => Err("未找到这份学习资料".into()),
    }
}

#[cfg(windows)]
fn open_pdf(path: &Path) -> Result<(), String> {
    use std::os::windows::ffi::OsStrExt;
    #[link(name = "shell32")]
    extern "system" {
        fn ShellExecuteW(hwnd: *mut std::ffi::c_void, operation: *const u16, file: *const u16,
            parameters: *const u16, directory: *const u16, show: i32) -> isize;
    }
    let file: Vec<u16> = path.as_os_str().encode_wide().chain(Some(0)).collect();
    let operation: Vec<u16> = "open\0".encode_utf16().collect();
    let result = unsafe { ShellExecuteW(std::ptr::null_mut(), operation.as_ptr(), file.as_ptr(),
        std::ptr::null(), std::ptr::null(), 1) };
    if result > 32 { Ok(()) } else { Err("无法打开 PDF，请先设置可用的 PDF 阅读器后重试".into()) }
}

#[cfg(not(windows))]
fn open_pdf(path: &Path) -> Result<(), String> {
    std::process::Command::new(if cfg!(target_os = "macos") { "open" } else { "xdg-open" })
        .arg(path).spawn().map(|_| ()).map_err(|e| e.to_string())
}

#[tauri::command]
pub async fn cmd_open_learning(app: tauri::AppHandle, id: String) -> Result<(), String> {
    let (name, bytes) = document(&id)?;
    let directory = app.path().app_cache_dir().map_err(|e| e.to_string())?
        .join("learning-v1");
    tauri::async_runtime::spawn_blocking(move || {
        std::fs::create_dir_all(&directory).map_err(|e| format!("准备资料失败：{e}"))?;
        let path = directory.join(name);
        // Restore from the bundled original if the cached copy changed.
        if std::fs::read(&path).map(|cached| cached != bytes).unwrap_or(true) {
            std::fs::write(&path, bytes).map_err(|e| format!("保存资料失败：{e}"))?;
        }
        open_pdf(&path)
    }).await.map_err(|e| e.to_string())?
}
