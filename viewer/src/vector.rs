//! Windows metafile playback for the standalone viewer. No file or clipboard I/O.
//! The destination is the requested viewport, never a full-resolution raster cache.
use std::ffi::c_void;
use std::ptr::null_mut;

type Handle = *mut c_void;
type Result<T> = std::result::Result<T, String>;

#[repr(C)]
struct Startup {
    version: u32,
    debug: Handle,
    no_thread: i32,
    no_external_codecs: i32,
}

#[link(name = "gdi32")]
extern "system" {
    fn SetEnhMetaFileBits(len: u32, bytes: *const u8) -> Handle;
    fn SetMetaFileBitsEx(len: u32, bytes: *const u8) -> Handle;
    fn DeleteEnhMetaFile(item: Handle) -> i32;
    fn DeleteMetaFile(item: Handle) -> i32;
}

#[link(name = "kernel32")]
extern "system" {
    fn LoadLibraryExW(name: *const u16, file: Handle, flags: u32) -> Handle;
    fn GetProcAddress(module: Handle, name: *const u8) -> *const c_void;
    fn FreeLibrary(module: Handle) -> i32;
}

// GDI+ is only needed for metafiles. Resolve the system library lazily so
// bitmap previews do not initialize it or require a separate import library.
macro_rules! gdiplus {
    ($(fn $name:ident($($arg:ident : $ty:ty),* $(,)?) $(-> $ret:ty)?;)+) => {
        #[allow(non_snake_case)]
        struct Api {
            _library: Object,
            $($name: unsafe extern "system" fn($($ty),*) $(-> $ret)?,)+
        }
        impl Api {
            fn load() -> Result<Self> {
                const SYSTEM32: u32 = 0x800;
                let name: Vec<u16> = "gdiplus.dll\0".encode_utf16().collect();
                let dll = Object::new(unsafe { LoadLibraryExW(name.as_ptr(), null_mut(), SYSTEM32) }, FreeLibrary)?;
                Ok(Self {
                    $($name: {
                        let symbol = concat!(stringify!($name), "\0");
                        let p = unsafe { GetProcAddress(dll.0, symbol.as_ptr()) };
                        if p.is_null() { return Err(format!("GDI+ 不支持 {}", stringify!($name))); }
                        // The signatures below use the Windows flat GDI+ ABI.
                        unsafe { std::mem::transmute::<*const c_void, unsafe extern "system" fn($($ty),*) $(-> $ret)?>(p) }
                    },)+
                    _library: dll,
                })
            }
        }
    }
}

gdiplus! {
    fn GdiplusStartup(token: *mut usize, options: *const Startup, output: Handle) -> i32;
    fn GdiplusShutdown(token: usize);
    fn GdipCreateMetafileFromEmf(emf: Handle, take: i32, image: *mut Handle) -> i32;
    fn GdipCreateMetafileFromWmf(wmf: Handle, take: i32, header: *const u16, image: *mut Handle) -> i32;
    fn GdipGetImageWidth(image: Handle, width: *mut u32) -> i32;
    fn GdipGetImageHeight(image: Handle, height: *mut u32) -> i32;
    fn GdipDisposeImage(image: Handle) -> i32;
    fn GdipCreateBitmapFromScan0(
        w: i32, h: i32, stride: i32, format: i32, bytes: *mut u8, bitmap: *mut Handle,
    ) -> i32;
    fn GdipGetImageGraphicsContext(bitmap: Handle, graphics: *mut Handle) -> i32;
    fn GdipDeleteGraphics(graphics: Handle) -> i32;
    fn GdipSetSmoothingMode(graphics: Handle, mode: i32) -> i32;
    fn GdipSetInterpolationMode(graphics: Handle, mode: i32) -> i32;
    fn GdipDrawImageRectRectI(
        graphics: Handle, image: Handle,
        dx: i32, dy: i32, dw: i32, dh: i32,
        sx: i32, sy: i32, sw: i32, sh: i32, unit: i32,
        attributes: Handle, abort: Handle, context: Handle,
    ) -> i32;
}

fn check(status: i32) -> Result<()> {
    if status == 0 {
        Ok(())
    } else {
        Err(format!("矢量图处理失败 (GDI+ {status})"))
    }
}

struct Session {
    token: usize,
    api: Api,
}

impl Session {
    fn start() -> Result<Self> {
        let options = Startup {
            version: 1,
            debug: null_mut(),
            no_thread: 0,
            no_external_codecs: 1,
        };
        let mut token = 0;
        let api = Api::load()?;
        // Both pointers are valid for the duration of initialization.
        check(unsafe { (api.GdiplusStartup)(&mut token, &options, null_mut()) })?;
        Ok(Self { token, api })
    }
}

impl Drop for Session {
    fn drop(&mut self) {
        unsafe { (self.api.GdiplusShutdown)(self.token) }
    }
}

struct Object(Handle, unsafe extern "system" fn(Handle) -> i32);

impl Object {
    fn new(p: Handle, release: unsafe extern "system" fn(Handle) -> i32) -> Result<Self> {
        if p.is_null() {
            Err("无法创建矢量图对象".into())
        } else {
            Ok(Self(p, release))
        }
    }
}

impl Drop for Object {
    fn drop(&mut self) {
        unsafe {
            (self.1)(self.0);
        }
    }
}

fn word(data: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([data[at], data[at + 1]])
}

fn dword(data: &[u8], at: usize) -> u32 {
    u32::from(word(data, at)) | (u32::from(word(data, at + 2)) << 16)
}

// Some Office WMFs omit the 22-byte Aldus header. Reconstruct it from the first
// META_SETWINDOWEXT and its origin. The header is eleven little-endian WORDs.
fn infer_placeable(data: &[u8]) -> Option<[u16; 11]> {
    let (mut x, mut y, mut pos) = (0i32, 0i32, 18usize);
    while pos + 6 <= data.len() {
        let words = dword(data, pos) as usize;
        if words < 3 || words > (data.len() - pos) / 2 {
            return None;
        }
        if words >= 5 {
            let a = i32::from(word(data, pos + 6) as i16);
            let b = i32::from(word(data, pos + 8) as i16);
            match word(data, pos + 4) {
                0x020b => {
                    x = b;
                    y = a;
                }
                0x020c => {
                    let (right, bottom) = (x + b.abs(), y + a.abs());
                    if a == 0 || b == 0 || right > 32767 || bottom > 32767 {
                        return None;
                    }
                    let mut header = [
                        0xcdd7,
                        0x9ac6,
                        0,
                        x as u16,
                        y as u16,
                        right as u16,
                        bottom as u16,
                        1440,
                        0,
                        0,
                        0,
                    ];
                    header[10] = header[..10].iter().fold(0, |sum, v| sum ^ *v);
                    return Some(header);
                }
                _ => {}
            }
        }
        pos += words * 2;
    }
    None
}

// Fields are dropped in declaration order: release GDI+ before its borrowed
// native metafile, and only then balance GdiplusStartup.
struct Metafile {
    image: Object,
    _native: Object,
    session: Session,
}

impl Metafile {
    fn open(data: &[u8]) -> Result<Self> {
        if data.len() < 18 || data.len() > 80 * 1024 * 1024 {
            return Err("矢量图数据长度无效".into());
        }
        let session = Session::start()?;
        let api = &session.api;
        let mut raw = null_mut();
        let native;
        if data.len() >= 88 && dword(data, 0) == 1 && &data[40..44] == b" EMF" {
            let len = dword(data, 48);
            if dword(data, 4) < 88 || dword(data, 4) > len || len as usize > data.len() {
                return Err("EMF 文件头无效".into());
            }
            // SetEnhMetaFileBits copies only the checked record span into a native handle.
            native = Object::new(
                unsafe { SetEnhMetaFileBits(len, data.as_ptr()) },
                DeleteEnhMetaFile,
            )?;
            check(unsafe { (api.GdipCreateMetafileFromEmf)(native.0, 0, &mut raw) })?;
        } else {
            let (body, header) = if dword(data, 0) == 0x9ac6cdd7 && data.len() >= 40 {
                let header: [u16; 11] = std::array::from_fn(|i| word(data, i * 2));
                if header[7] == 0 {
                    return Err("WMF 分辨率无效".into());
                }
                (&data[22..], Some(header))
            } else {
                (data, None)
            };
            let words = dword(body, 6) as usize;
            if !matches!(word(body, 0), 1 | 2)
                || word(body, 2) != 9
                || words < 12
                || words > body.len() / 2
            {
                return Err("WMF 文件头无效".into());
            }
            let body = &body[..words * 2];
            let header = header.or_else(|| infer_placeable(body));
            let info = header.as_ref().map_or(std::ptr::null(), |h| h.as_ptr());
            // GDI expects only the WMF payload, while GDI+ accepts the header separately.
            native = Object::new(
                unsafe { SetMetaFileBitsEx(body.len() as u32, body.as_ptr()) },
                DeleteMetaFile,
            )?;
            check(unsafe { (api.GdipCreateMetafileFromWmf)(native.0, 0, info, &mut raw) })?;
        }
        let image = Object::new(raw, api.GdipDisposeImage)?;
        Ok(Self {
            image,
            _native: native,
            session,
        })
    }

    fn dimensions(&self) -> Result<(u32, u32)> {
        let (mut w, mut h) = (0, 0);
        let api = &self.session.api;
        unsafe {
            check((api.GdipGetImageWidth)(self.image.0, &mut w))?;
            check((api.GdipGetImageHeight)(self.image.0, &mut h))?;
        }
        if w == 0 || h == 0 || w > 65535 || h > 65535 {
            return Err("矢量图尺寸无效".into());
        }
        Ok((w, h))
    }
}

pub fn dimensions(data: &[u8]) -> Result<(u32, u32)> {
    Metafile::open(data)?.dimensions()
}

/// Replay the visible rectangle at display resolution. Scanlines are top-down,
/// with premultiplied BGRA bytes in memory (0xAARRGGBB words on Windows).
pub fn decode(data: &[u8], crop: [u32; 4], size: [u32; 2]) -> Result<Vec<u32>> {
    let [w, h] = size;
    let count = u64::from(w) * u64::from(h);
    if count == 0 || count > 100_000_000 || w > 65535 || h > 65535 {
        return Err("矢量图预览尺寸无效".into());
    }
    let source = Metafile::open(data)?;
    let (width, height) = source.dimensions()?;
    let api = &source.session.api;
    let [x, y, cw, ch] = crop;
    if cw == 0 || ch == 0 || x >= width || y >= height || cw > width - x || ch > height - y {
        return Err("矢量图裁剪区域无效".into());
    }
    let mut pixels = Vec::<u32>::new();
    pixels
        .try_reserve_exact(count as usize)
        .map_err(|_| "矢量图内存不足")?;
    pixels.resize(count as usize, 0);
    const PARGB32: i32 = 0x000e200b;
    const UNIT_PIXEL: i32 = 2;
    // The borrowed output buffer is never moved or resized while GDI+ uses it.
    // Native graphics and bitmap handles are released before the vector is returned.
    unsafe {
        let mut bitmap = null_mut();
        check((api.GdipCreateBitmapFromScan0)(
            w as i32,
            h as i32,
            (w * 4) as i32,
            PARGB32,
            pixels.as_mut_ptr().cast(),
            &mut bitmap,
        ))?;
        let bitmap = Object::new(bitmap, api.GdipDisposeImage)?;
        let mut graphics = null_mut();
        check((api.GdipGetImageGraphicsContext)(bitmap.0, &mut graphics))?;
        let graphics = Object::new(graphics, api.GdipDeleteGraphics)?;
        check((api.GdipSetSmoothingMode)(graphics.0, 4))?;
        check((api.GdipSetInterpolationMode)(graphics.0, 7))?;
        check((api.GdipDrawImageRectRectI)(
            graphics.0,
            source.image.0,
            0,
            0,
            w as i32,
            h as i32,
            x as i32,
            y as i32,
            cw as i32,
            ch as i32,
            UNIT_PIXEL,
            null_mut(),
            null_mut(),
            null_mut(),
        ))?;
    }
    Ok(pixels)
}
