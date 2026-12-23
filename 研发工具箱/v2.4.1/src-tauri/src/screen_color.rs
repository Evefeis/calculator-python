//! Screen eyedropper fallback for WebView2 builds without the browser API.
use std::sync::atomic::{AtomicBool, Ordering};
static PICKING: AtomicBool = AtomicBool::new(false);

#[tauri::command]
pub async fn cmd_pick_screen_color() -> Result<Option<String>, String> {
    if PICKING.swap(true, Ordering::SeqCst) { return Err("正在取色，请按 Esc 取消后重试".into()); }
    tauri::async_runtime::spawn_blocking(|| {
        struct Reset;
        impl Drop for Reset { fn drop(&mut self) { PICKING.store(false, Ordering::SeqCst); } }
        let _reset = Reset;
        pick()
    }).await.map_err(|e| e.to_string())?
}

#[cfg(not(windows))]
fn pick() -> Result<Option<String>, String> { Err("此设备不支持屏幕取色".into()) }

#[cfg(windows)]
fn pick() -> Result<Option<String>, String> {
    use std::{ffi::c_void, ptr::null_mut, time::{Duration, Instant}};
    type Handle = *mut c_void;
    #[repr(C)] struct Point { x: i32, y: i32 }
    #[repr(C)] struct Msg { hwnd: Handle, message: u32, wparam: usize, lparam: isize, time: u32, point: Point, private: u32 }
    #[link(name="user32")] extern "system" {
        fn GetAsyncKeyState(key:i32)->i16;
        fn GetCursorPos(point:*mut Point)->i32;
        fn GetSystemMetrics(index:i32)->i32;
        fn CreateWindowExW(ex:u32,class:*const u16,title:*const u16,style:u32,x:i32,y:i32,w:i32,h:i32,parent:Handle,menu:Handle,instance:Handle,param:Handle)->Handle;
        fn SetLayeredWindowAttributes(hwnd:Handle,key:u32,alpha:u8,flags:u32)->i32;
        fn ShowWindow(hwnd:Handle,cmd:i32)->i32;
        fn DestroyWindow(hwnd:Handle)->i32;
        fn PeekMessageW(msg:*mut Msg,hwnd:Handle,min:u32,max:u32,remove:u32)->i32;
        fn DispatchMessageW(msg:*const Msg)->isize;
        fn LoadCursorW(instance:Handle,name:*const u16)->Handle;
        fn SetCursor(cursor:Handle)->Handle;
        fn GetDC(hwnd:Handle)->Handle;
        fn ReleaseDC(hwnd:Handle,dc:Handle)->i32;
    }
    #[link(name="gdi32")] extern "system" { fn GetPixel(dc:Handle,x:i32,y:i32)->u32; }
    unsafe {
        // Wait for the initiating button press to finish before capturing input.
        let start = Instant::now();
        while GetAsyncKeyState(1) < 0 {
            if start.elapsed() > Duration::from_secs(3) { return Ok(None); }
            std::thread::sleep(Duration::from_millis(10));
        }
        let class:Vec<u16> = "STATIC\0".encode_utf16().collect();
        let overlay = CreateWindowExW(0x00080000|0x00000008|0x00000080,class.as_ptr(),class.as_ptr(),0x80000000,
            GetSystemMetrics(76),GetSystemMetrics(77),GetSystemMetrics(78),GetSystemMetrics(79),null_mut(),null_mut(),null_mut(),null_mut());
        if overlay.is_null() { return Err("无法启动屏幕取色".into()); }
        struct Overlay(Handle);
        impl Drop for Overlay { fn drop(&mut self) { unsafe { DestroyWindow(self.0); } } }
        let _overlay = Overlay(overlay);
        SetLayeredWindowAttributes(overlay,0,1,2);
        ShowWindow(overlay,5);
        let cursor = LoadCursorW(null_mut(),32515usize as *const u16);
        let start = Instant::now();
        loop {
            let mut msg: Msg = std::mem::zeroed();
            while PeekMessageW(&mut msg,null_mut(),0,0,1) != 0 { DispatchMessageW(&msg); }
            SetCursor(cursor);
            if GetAsyncKeyState(27)<0 || start.elapsed()>Duration::from_secs(30) { return Ok(None); }
            if GetAsyncKeyState(1)<0 {
                let mut point = Point{x:0,y:0};
                if GetCursorPos(&mut point)==0 { return Err("无法读取鼠标位置".into()); }
                // Swallow the full click, then hide the overlay before sampling.
                while GetAsyncKeyState(1)<0 { std::thread::sleep(Duration::from_millis(8)); }
                ShowWindow(overlay,0);
                std::thread::sleep(Duration::from_millis(35));
                let dc = GetDC(null_mut());
                if dc.is_null() { return Err("无法读取屏幕颜色".into()); }
                let color = GetPixel(dc,point.x,point.y);
                ReleaseDC(null_mut(),dc);
                if color==0xffffffff { return Err("该位置无法取色".into()); }
                return Ok(Some(format!("#{:02x}{:02x}{:02x}",color&255,(color>>8)&255,(color>>16)&255)));
            }
            std::thread::sleep(Duration::from_millis(8));
        }
    }
}
