//! Native window. There is no resident server, polling loop or cross-process hook.
//! Word owns no GUI objects here. A new detail decode is scheduled only after
//! movement settles, and at most one such job can run at any time.
use crate::{
    image::{Layer, Request, Source, View},
    paint::Canvas,
};
use std::{
    cell::RefCell,
    mem::{size_of, zeroed},
    ptr::{null, null_mut},
    sync::{mpsc, Arc},
    thread,
};
use windows_sys::core::w;
use windows_sys::Win32::{
    Foundation::*,
    Graphics::Gdi::*,
    System::LibraryLoader::GetModuleHandleW,
    UI::{
        Controls::{DRAWITEMSTRUCT, ODS_FOCUS, ODS_SELECTED},
        HiDpi::*,
        Input::KeyboardAndMouse::*,
        WindowsAndMessaging::*,
    },
};

const READY: u32 = WM_APP + 18;
const START: usize = 1;
const TRIM: usize = 2;
const IDS: [usize; 4] = [101, 102, 103, 104];
const LABELS: [&str; 4] = ["−", "＋", "适应窗口", "原大"];
thread_local! {static APP:RefCell<Option<Window>>=const { RefCell::new(None) };}
struct Job {
    request: Request,
    result: mpsc::Receiver<Result<Layer, String>>,
}

struct Window {
    hwnd: HWND,
    source: Arc<Source>,
    view: View,
    overview: Layer,
    detail: Option<Layer>,
    job: Option<Job>,
    failed: Option<Request>,
    canvas: Canvas,
    dirty: bool,
    mouse: Option<(i32, i32)>,
    dpi: i32,
    font: HFONT,
    buttons: [HWND; 4],
    caption: String,
}
impl Drop for Window {
    fn drop(&mut self) {
        unsafe {
            if !self.font.is_null() {
                DeleteObject(self.font);
            }
        }
    }
}

fn wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(Some(0)).collect()
}
fn px(n: i32, dpi: i32) -> i32 {
    (n * dpi + 48) / 96
}
fn rgb(r: u32, g: u32, b: u32) -> u32 {
    r + (g << 8) + (b << 16)
}
fn coords(l: LPARAM) -> (i32, i32) {
    (l as i16 as i32, (l >> 16) as i16 as i32)
}
unsafe fn fill(h: HDC, rect: &RECT, color: u32) {
    SetDCBrushColor(h, color);
    FillRect(h, rect, GetStockObject(DC_BRUSH));
}
unsafe fn text(dc: HDC, font: HFONT, s: &str, mut rect: RECT, color: u32, align: u32) {
    let prev = SelectObject(dc, font);
    SetTextColor(dc, color);
    SetBkMode(dc, TRANSPARENT as i32);
    DrawTextW(
        dc,
        wide(s).as_ptr(),
        -1,
        &mut rect,
        DT_SINGLELINE | DT_VCENTER | DT_NOPREFIX | align,
    );
    SelectObject(dc, prev);
}
unsafe fn client(hwnd: HWND) -> (i32, i32) {
    let mut r: RECT = zeroed();
    GetClientRect(hwnd, &mut r);
    (r.right, r.bottom)
}
impl Window {
    unsafe fn new(hwnd: HWND, mut source: Source) -> Result<Self, String> {
        let dpi = GetDpiForWindow(hwnd).max(96) as i32;
        let (w, h) = client(hwnd);
        let view = View::new(
            w.max(1) as u32,
            (h - px(56, dpi)).max(1) as u32,
            px(18, dpi) as u32,
            source.geom,
        );
        let overview = source.load_overview(view)?;
        let mut buttons = [null_mut(); 4];
        for (i, button) in buttons.iter_mut().enumerate() {
            let title = ["缩小", "放大", "适应窗口", "原大"][i];
            *button = CreateWindowExW(
                0,
                w!("BUTTON"),
                wide(title).as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_OWNERDRAW as u32,
                0,
                0,
                1,
                1,
                hwnd,
                IDS[i] as HMENU,
                GetModuleHandleW(null()),
                null(),
            );
            if button.is_null() {
                return Err("无法创建预览控件".into());
            }
        }
        let caption = if source.vector {
            "矢量图".to_string()
        } else {
            format!("{} × {}", source.geom.width, source.geom.height)
        };
        let mut a = Self {
            hwnd,
            source: Arc::new(source),
            overview,
            view,
            detail: None,
            job: None,
            failed: None,
            canvas: Canvas::default(),
            dirty: true,
            mouse: None,
            dpi,
            font: null_mut(),
            buttons,
            caption,
        };
        a.arrange();
        Ok(a)
    }
    unsafe fn arrange(&mut self) {
        let (w, h) = client(self.hwnd);
        let dpi = GetDpiForWindow(self.hwnd).max(96) as i32;
        if self.font.is_null() || dpi != self.dpi {
            if !self.font.is_null() {
                DeleteObject(self.font);
            }
            self.dpi = dpi;
            self.font = CreateFontW(
                -px(14, dpi),
                0,
                0,
                0,
                FW_NORMAL as i32,
                0,
                0,
                0,
                DEFAULT_CHARSET as u32,
                0,
                0,
                CLEARTYPE_QUALITY as u32,
                0,
                w!("Microsoft YaHei UI"),
            );
        }
        let bar = px(56, dpi);
        self.view.resize(
            self.source.geom,
            w.max(1) as u32,
            (h - bar).max(1) as u32,
            px(18, dpi) as u32,
        );
        let left = (w - px(322, dpi)) / 2;
        for (i, (offset, bw)) in [(0, 36), (116, 36), (168, 88), (264, 58)]
            .iter()
            .enumerate()
        {
            SetWindowPos(
                self.buttons[i],
                null_mut(),
                left + px(*offset, dpi),
                h - px(45, dpi),
                px(*bw, dpi),
                px(34, dpi),
                SWP_NOZORDER | SWP_NOACTIVATE,
            );
        }
        self.changed(true);
    }
    fn request(&self) -> Option<Request> {
        self.source
            .detail(self.view, &self.overview, self.detail.as_ref())
            .filter(|req| Some(*req) != self.failed)
    }
    unsafe fn schedule(&self) {
        KillTimer(self.hwnd, START);
        KillTimer(self.hwnd, TRIM);
        if self.view.zoom <= self.overview.request.density() || IsIconic(self.hwnd) != 0 {
            if self.detail.is_some() {
                SetTimer(self.hwnd, TRIM, 2200, None);
            }
        } else if self.job.is_none() && self.request().is_some() {
            SetTimer(self.hwnd, START, 88, None);
        }
    }
    unsafe fn changed(&mut self, toolbar: bool) {
        self.dirty = true;
        self.schedule();
        let area = RECT {
            left: 0,
            top: 0,
            right: self.view.width as i32,
            bottom: self.view.height as i32,
        };
        if toolbar {
            InvalidateRect(self.hwnd, null(), 0);
            for b in self.buttons {
                InvalidateRect(b, null(), 0);
            }
        } else {
            InvalidateRect(self.hwnd, &area, 0);
        }
    }
    unsafe fn refresh_status(&self) {
        let area = RECT {
            left: 0,
            top: self.view.height as i32,
            right: self.view.width as i32,
            bottom: self.view.height as i32 + px(56, self.dpi),
        };
        InvalidateRect(self.hwnd, &area, 0);
    }
    unsafe fn start_detail(&mut self) {
        if self.job.is_some() || IsIconic(self.hwnd) != 0 {
            return;
        }
        let Some(request) = self.request() else {
            return;
        };
        let (tx, rx) = mpsc::sync_channel(1);
        let source = self.source.clone();
        let hwnd = self.hwnd as usize;
        let result = thread::Builder::new()
            .name("picture-detail".into())
            .spawn(move || {
                let result = source.decode(request);
                if tx.send(result).is_ok() {
                    PostMessageW(hwnd as HWND, READY, 0, 0);
                }
            });
        if result.is_ok() {
            self.job = Some(Job {
                request,
                result: rx,
            });
            self.refresh_status();
        } else {
            self.failed = Some(request);
        }
    }
    unsafe fn received(&mut self) {
        let Some(job) = self.job.as_ref() else { return };
        let request = job.request;
        let result = match job.result.try_recv() {
            Ok(r) => r,
            Err(mpsc::TryRecvError::Empty) => return,
            Err(_) => Err("局部解码失败".into()),
        };
        self.job = None;
        self.refresh_status();
        match result {
            Ok(layer)
                if IsIconic(self.hwnd) == 0
                    && self.view.zoom > self.overview.request.density()
                    && layer
                        .request
                        .area
                        .contains(self.view.visible(self.source.geom)) =>
            {
                self.detail = Some(layer);
                self.changed(false);
                return;
            }
            Err(_) => self.failed = Some(request),
            _ => {}
        }
        self.schedule();
    }
    unsafe fn command(&mut self, cmd: usize) {
        match cmd {
            101 | 102 => self.view.scale_at(
                self.source.geom,
                if cmd == 101 { -1. } else { 1. },
                self.view.width as f64 / 2.,
                self.view.height as f64 / 2.,
            ),
            103 | 104 => self.view.reset(self.source.geom, cmd == 103),
            _ => return,
        }
        self.changed(true);
    }
    unsafe fn button(&self, info: &DRAWITEMSTRUCT) {
        let i = info.CtlID as usize;
        if !(101..=104).contains(&i) {
            return;
        }
        let dc = info.hDC;
        let selected = (i == 103 && self.view.fitted)
            || (i == 104 && !self.view.fitted && self.view.zoom == 1.);
        let background = if info.itemState & ODS_SELECTED != 0 {
            rgb(200, 222, 245)
        } else if selected {
            rgb(226, 239, 254)
        } else {
            rgb(246, 248, 251)
        };
        fill(dc, &info.rcItem, background);
        let color = if selected {
            rgb(18, 89, 170)
        } else {
            rgb(38, 50, 66)
        };
        text(
            dc,
            self.font,
            LABELS[i - 101],
            info.rcItem,
            color,
            DT_CENTER,
        );
        if info.itemState & ODS_FOCUS != 0 {
            DrawFocusRect(dc, &info.rcItem);
        }
    }
    unsafe fn paint(&mut self) {
        let mut ps: PAINTSTRUCT = zeroed();
        let dc = BeginPaint(self.hwnd, &mut ps);
        let (w, h) = (self.view.width, self.view.height);
        if ps.rcPaint.top < h as i32 && w > 0 && h > 0 && w as u64 * h as u64 <= 64_000_000 {
            if self.dirty {
                self.canvas.render(
                    self.source.geom,
                    self.view,
                    &self.overview,
                    self.detail.as_ref(),
                );
                self.dirty = false;
            }
            if self.canvas.pixels.len() == (w * h) as usize {
                let mut bmi: BITMAPINFO = zeroed();
                bmi.bmiHeader.biSize = size_of::<BITMAPINFOHEADER>() as u32;
                bmi.bmiHeader.biWidth = w as i32;
                bmi.bmiHeader.biHeight = -(h as i32);
                bmi.bmiHeader.biPlanes = 1;
                bmi.bmiHeader.biBitCount = 32;
                SetDIBitsToDevice(
                    dc,
                    0,
                    0,
                    w,
                    h,
                    0,
                    0,
                    0,
                    h,
                    self.canvas.pixels.as_ptr().cast(),
                    &bmi,
                    DIB_RGB_COLORS,
                );
            }
        }
        if ps.rcPaint.bottom > h as i32 {
            let dpi = self.dpi;
            let width = w as i32;
            let y = h as i32;
            let mut r = RECT {
                left: 0,
                top: y,
                right: width,
                bottom: y + px(56, dpi),
            };
            fill(dc, &r, rgb(255, 255, 255));
            r.bottom = y + 1;
            fill(dc, &r, rgb(218, 225, 234));
            r.bottom = y + px(56, dpi);
            let center = (width - px(322, dpi)) / 2;
            let pct = self.view.zoom * 100.;
            let label = if pct < 10. {
                format!("{pct:.2}%")
            } else {
                format!("{pct:.0}%")
            };
            r.left = center + px(36, dpi);
            r.right = center + px(116, dpi);
            text(dc, self.font, &label, r, rgb(38, 50, 66), DT_CENTER);
            if center >= px(166, dpi) {
                r.left = px(18, dpi);
                r.right = center - px(8, dpi);
                text(dc, self.font, &self.caption, r, rgb(93, 106, 123), DT_LEFT);
                r.right = width - px(18, dpi);
                r.left = width - center;
                let status = if self.job.is_some() {
                    "正在加载细节…"
                } else {
                    "Esc  关闭"
                };
                text(dc, self.font, status, r, rgb(93, 106, 123), DT_RIGHT);
            }
        }
        EndPaint(self.hwnd, &ps);
    }
}

unsafe extern "system" fn wndproc(hwnd: HWND, msg: u32, w: WPARAM, l: LPARAM) -> LRESULT {
    // Handle synchronous lifetime and DPI messages outside the borrow. A nested
    // Win32 call cannot create a second mutable reference to window state.
    match msg {
        WM_DESTROY => {
            PostQuitMessage(0);
            return 0;
        }
        WM_ERASEBKGND => return 1,
        WM_GETMINMAXINFO => {
            let dpi = GetDpiForWindow(hwnd).max(96) as i32;
            if l != 0 {
                (*(l as *mut MINMAXINFO)).ptMinTrackSize = POINT {
                    x: px(376, dpi),
                    y: px(252, dpi),
                };
            }
            return 0;
        }
        WM_DPICHANGED if l != 0 => {
            let r = *(l as *const RECT);
            SetWindowPos(
                hwnd,
                null_mut(),
                r.left,
                r.top,
                r.right - r.left,
                r.bottom - r.top,
                SWP_NOZORDER | SWP_NOACTIVATE,
            );
            return 0;
        }
        WM_KEYDOWN if w == VK_ESCAPE as usize => {
            DestroyWindow(hwnd);
            return 0;
        }
        _ => {}
    }
    let handled = APP.with(|cell| {
        let mut state = cell.try_borrow_mut().ok()?;
        let a = state.as_mut()?;
        match msg {
            WM_SIZE => {
                if w == SIZE_MINIMIZED as usize {
                    a.detail = None;
                    a.canvas = Canvas::default();
                    a.dirty = true;
                    a.schedule();
                } else {
                    a.arrange();
                }
            }
            WM_PAINT => a.paint(),
            WM_DRAWITEM if l != 0 => {
                a.button(&*(l as *const DRAWITEMSTRUCT));
                return Some(1);
            }
            WM_COMMAND if (w >> 16) == BN_CLICKED as usize => a.command(w & 65535),
            WM_KEYDOWN => {
                let cmd = match w as u16 {
                    VK_ADD | VK_OEM_PLUS => 102,
                    VK_SUBTRACT | VK_OEM_MINUS => 101,
                    VK_NUMPAD0 | 0x30 => 103,
                    VK_NUMPAD1 | 0x31 => 104,
                    _ => return None,
                };
                a.command(cmd)
            }
            WM_MOUSEWHEEL => {
                let (x, y) = coords(l);
                let mut p = POINT { x, y };
                ScreenToClient(hwnd, &mut p);
                if p.y < a.view.height as i32 {
                    a.view.scale_at(
                        a.source.geom,
                        (w >> 16) as i16 as f64 / 120.,
                        p.x as f64,
                        p.y as f64,
                    );
                    a.changed(true);
                }
            }
            WM_LBUTTONDBLCLK => {
                if coords(l).1 < a.view.height as i32 {
                    a.mouse = None;
                    a.command(if a.view.fitted { 104 } else { 103 });
                }
            }
            WM_LBUTTONDOWN => {
                let pt = coords(l);
                if pt.1 < a.view.height as i32 {
                    SetFocus(hwnd);
                    SetCapture(hwnd);
                    a.mouse = Some(pt);
                }
            }
            WM_MOUSEMOVE => {
                if let Some((x, y)) = a.mouse {
                    let p = coords(l);
                    a.mouse = Some(p);
                    let old = (a.view.x, a.view.y);
                    a.view
                        .pan(a.source.geom, (p.0 - x) as f64, (p.1 - y) as f64);
                    if old != (a.view.x, a.view.y) {
                        a.changed(false);
                    }
                }
            }
            WM_LBUTTONUP => {
                a.mouse = None;
                if GetCapture() == hwnd {
                    ReleaseCapture();
                }
            }
            WM_CAPTURECHANGED => a.mouse = None,
            WM_SETCURSOR if w == hwnd as usize && l as u16 == HTCLIENT as u16 => {
                let mut p: POINT = zeroed();
                GetCursorPos(&mut p);
                ScreenToClient(hwnd, &mut p);
                let movable = a.view.zoom * a.source.geom.width > a.view.width as f64
                    || a.view.zoom * a.source.geom.height > a.view.height as f64;
                let cursor = if movable && p.y < a.view.height as i32 {
                    IDC_HAND
                } else {
                    IDC_ARROW
                };
                SetCursor(LoadCursorW(null_mut(), cursor));
                return Some(1);
            }
            WM_TIMER if w == START => {
                KillTimer(hwnd, START);
                a.start_detail();
            }
            WM_TIMER if w == TRIM => {
                KillTimer(hwnd, TRIM);
                a.detail = None;
            }
            READY => a.received(),
            _ => return None,
        }
        Some(0)
    });
    handled.unwrap_or_else(|| DefWindowProcW(hwnd, msg, w, l))
}

pub fn show(source: Source) -> Result<(), String> {
    unsafe {
        SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
        let instance = GetModuleHandleW(null());
        let mut class: WNDCLASSW = zeroed();
        class.style = CS_DBLCLKS;
        class.lpfnWndProc = Some(wndproc);
        class.hInstance = instance;
        class.hCursor = LoadCursorW(null_mut(), IDC_ARROW);
        class.lpszClassName = w!("OfficePictureZoom.Viewer12");
        if RegisterClassW(&class) == 0 {
            return Err("无法注册窗口".into());
        }
        let mut p: POINT = zeroed();
        GetCursorPos(&mut p);
        let mut info: MONITORINFO = zeroed();
        info.cbSize = size_of::<MONITORINFO>() as u32;
        if GetMonitorInfoW(MonitorFromPoint(p, MONITOR_DEFAULTTONEAREST), &mut info) == 0 {
            return Err("无显示器".into());
        }
        let r = info.rcWork;
        let (width, height) = (r.right - r.left, r.bottom - r.top);
        let hwnd = CreateWindowExW(
            0,
            class.lpszClassName,
            w!("图片预览"),
            WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN,
            r.left + width / 12,
            r.top + height / 12,
            width * 5 / 6,
            height * 5 / 6,
            null_mut(),
            null_mut(),
            instance,
            null(),
        );
        if hwnd.is_null() {
            return Err("无法创建预览窗口".into());
        }
        let app = Window::new(hwnd, source)?;
        APP.with(|state| *state.borrow_mut() = Some(app));
        ShowWindow(hwnd, SW_SHOW);
        UpdateWindow(hwnd);
        let mut msg: MSG = zeroed();
        while GetMessageW(&mut msg, null_mut(), 0, 0) > 0 {
            if msg.message == WM_KEYDOWN {
                if msg.wParam == VK_TAB as usize {
                    let next = GetNextDlgTabItem(
                        hwnd,
                        GetFocus(),
                        (GetKeyState(VK_SHIFT as i32) < 0) as i32,
                    );
                    if !next.is_null() {
                        SetFocus(next);
                    }
                    continue;
                }
                if msg.hwnd != hwnd
                    && (msg.wParam == VK_SPACE as usize || msg.wParam == VK_RETURN as usize)
                {
                    SendMessageW(msg.hwnd, BM_CLICK, 0, 0);
                    continue;
                }
                msg.hwnd = hwnd;
            }
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
        APP.with(|state| state.borrow_mut().take());
        Ok(())
    }
}
