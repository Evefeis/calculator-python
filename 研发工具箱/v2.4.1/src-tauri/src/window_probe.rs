//! Opt-in background integration probe. No desktop input or user profile access.
use serde_json::{json, Value};
use tauri::LogicalSize;

#[tauri::command]
pub fn cmd_window_probe(app: tauri::AppHandle, window: tauri::WebviewWindow,
                        action: String, data: Value) -> Result<Value, String> {
    let output = std::env::var_os("RD_WINDOW_PROBE_OUTPUT")
        .ok_or("Window probe is disabled")?;
    match action.as_str() {
        "resize" => {
            let width = data["width"].as_f64().ok_or("width required")?;
            let height = data["height"].as_f64().ok_or("height required")?;
            if !(900.0..=1600.0).contains(&width) || !(650.0..=1050.0).contains(&height) {
                return Err("Probe size outside limits".into());
            }
            window.set_size(LogicalSize::new(width, height)).map_err(|e|e.to_string())?;
            Ok(json!(true))
        }
        "inspect" => {
            let size = window.inner_size().map_err(|e|e.to_string())?;
            #[cfg(windows)]
            let direct_composition = {
                #[link(name="user32")]
                extern "system" { fn GetWindowLongPtrW(hwnd:isize,index:i32)->isize; }
                let hwnd = window.hwnd().map_err(|e|e.to_string())?;
                unsafe { GetWindowLongPtrW(hwnd.0 as isize,-20) & 0x00200000 != 0 }
            };
            #[cfg(not(windows))]
            let direct_composition = false;
            Ok(json!({"width":size.width,"height":size.height,
                "scale":window.scale_factor().map_err(|e|e.to_string())?,
                "noRedirectionBitmap":direct_composition}))
        }
        "finish" => {
            std::fs::write(output, serde_json::to_vec_pretty(&data).map_err(|e|e.to_string())?)
                .map_err(|e|e.to_string())?;
            // Normal RunEvent::Exit cleanup reclaims the probe's own sidecar.
            if std::env::var_os("RD_WINDOW_PROBE_KEEP_OPEN").is_none() || data["scope"] == "preview" {
                app.exit(if data["failures"].as_array().map_or(true,|v|!v.is_empty()) { 1 } else { 0 });
            }
            Ok(json!(true))
        }
        _ => Err("Unknown probe action".into()),
    }
}
