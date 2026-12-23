//! Keep DWM shadow while letting the opaque WebView cover the normal window frame.
#[cfg(windows)]
mod native {
    use std::mem::size_of;
    #[repr(C)]
    #[derive(Clone, Copy)]
    struct Rect { left: i32, top: i32, right: i32, bottom: i32 }
    #[repr(C)]
    struct Margins { left: i32, right: i32, top: i32, bottom: i32 }
    #[repr(C)]
    struct WindowPos {
        hwnd: isize, insert_after: isize,
        x: i32, y: i32, width: i32, height: i32, flags: u32,
    }
    type Proc = unsafe extern "system" fn(isize, u32, usize, isize, usize, usize) -> isize;
    #[link(name = "comctl32")]
    extern "system" {
        fn SetWindowSubclass(hwnd: isize, proc: Proc, id: usize, data: usize) -> i32;
        fn DefSubclassProc(hwnd: isize, msg: u32, wp: usize, lp: isize) -> isize;
        fn RemoveWindowSubclass(hwnd: isize, proc: Proc, id: usize) -> i32;
    }
    #[link(name = "user32")]
    extern "system" {
        fn IsZoomed(hwnd: isize) -> i32;
        fn GetWindowRect(hwnd: isize, rect: *mut Rect) -> i32;
        fn GetDpiForWindow(hwnd: isize) -> u32;
        fn GetSystemMetricsForDpi(index: i32, dpi: u32) -> i32;
        fn GetWindowLongPtrW(hwnd: isize, index: i32) -> isize;
        fn SetWindowPos(hwnd: isize, after: isize, x: i32, y: i32, w: i32, h: i32, flags: u32) -> i32;
        fn RedrawWindow(hwnd: isize, rect: *const Rect, region: isize, flags: u32) -> i32;
    }
    #[link(name = "dwmapi")]
    extern "system" {
        fn DwmExtendFrameIntoClientArea(hwnd: isize, margins: *const Margins) -> i32;
        fn DwmSetWindowAttribute(hwnd: isize, attr: u32, value: *const u32, size: u32) -> i32;
    }
    unsafe extern "system" fn frame_proc(hwnd: isize, msg: u32, wp: usize, lp: isize, id: usize, _: usize) -> isize {
        if msg == 0x0046 && lp != 0 { // WM_WINDOWPOSCHANGING
            // Frameless client pixels cannot be reused after a size change:
            // bottom-anchored controls will occupy different coordinates.
            // Let the existing handlers adjust WINDOWPOS before adding this bit.
            let result = DefSubclassProc(hwnd, msg, wp, lp);
            let pos = &mut *(lp as *mut WindowPos);
            if pos.flags & 0x0001 == 0 { pos.flags |= 0x0100; } // SWP_NOCOPYBITS
            return result;
        }
        if msg == 0x0232 { // WM_EXITSIZEMOVE
            let result = DefSubclassProc(hwnd, msg, wp, lp);
            // One deferred refresh after the drag; never force synchronous
            // child painting from inside WM_SIZE while Chromium is rendering.
            RedrawWindow(hwnd, std::ptr::null(), 0, 0x0081);
            return result;
        }
        if msg == 0x0082 { // WM_NCDESTROY
            RemoveWindowSubclass(hwnd, frame_proc, id);
        }
        let sizable = GetWindowLongPtrW(hwnd, -16) & 0x00040000 != 0;
        if msg == 0x0083 && wp != 0 && lp != 0 && IsZoomed(hwnd) == 0 && sizable {
            // NCCALCSIZE_PARAMS starts with the proposed window rectangle.
            // Preserve Tao's other bookkeeping, then cover all four normal edges.
            let proposed = *(lp as *const Rect);
            DefSubclassProc(hwnd, msg, wp, lp);
            *(lp as *mut Rect) = proposed;
            // Do not invalidate the whole client before WebView2 has a new frame.
            return 0;
        }
        if msg == 0x0084 && IsZoomed(hwnd) == 0 && sizable {
            let mut rect = Rect { left: 0, top: 0, right: 0, bottom: 0 };
            if GetWindowRect(hwnd, &mut rect) != 0 {
                let dpi = GetDpiForWindow(hwnd).max(96);
                let edge = GetSystemMetricsForDpi(32, dpi) + GetSystemMetricsForDpi(92, dpi);
                let x = (lp as u16 as i16) as i32;
                let y = ((lp >> 16) as u16 as i16) as i32;
                let left = x < rect.left + edge;
                let right = x >= rect.right - edge;
                let top = y < rect.top + edge;
                let bottom = y >= rect.bottom - edge;
                let hit = match (left, right, top, bottom) {
                    (true, _, true, _) => 13,
                    (_, true, true, _) => 14,
                    (true, _, _, true) => 16,
                    (_, true, _, true) => 17,
                    (true, _, _, _) => 10,
                    (_, true, _, _) => 11,
                    (_, _, true, _) => 12,
                    (_, _, _, true) => 15,
                    _ => 0,
                };
                if hit != 0 { return hit; }
            }
        }
        DefSubclassProc(hwnd, msg, wp, lp)
    }
    pub fn attach(window: &tauri::WebviewWindow) {
        if let Ok(handle) = window.hwnd() {
            unsafe {
                let hwnd = handle.0 as isize;
                if SetWindowSubclass(hwnd, frame_proc, 0x52444652, 0) == 0 { return; }
                let margins = Margins { left: 1, right: 1, top: 1, bottom: 1 };
                DwmExtendFrameIntoClientArea(hwnd, &margins);
                // Supported on Windows 11; Windows 10 harmlessly rejects it.
                let none = 0xfffffffeu32;
                DwmSetWindowAttribute(hwnd, 34, &none, size_of::<u32>() as u32);
                SetWindowPos(hwnd, 0, 0, 0, 0, 0, 0x0037);
            }
        }
    }
}
pub fn attach(window: &tauri::WebviewWindow) {
    #[cfg(windows)]
    native::attach(window);
}
