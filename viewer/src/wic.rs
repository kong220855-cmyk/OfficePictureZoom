//! Bounded WIC decoding for the standalone viewer, using only Windows system APIs.
//! COM objects never leave the decoding thread. The input slice remains borrowed until
//! every native reference to the WIC stream has been released.

use std::ffi::c_void;
use std::ptr::{null, null_mut, NonNull};

type Raw = *mut c_void;
type Out = *mut Raw;
type Hr = i32;
type Slot = *const c_void;

#[repr(C)]
#[derive(PartialEq, Eq, Default)]
struct Guid(u32, u16, u16, [u8; 8]);

const FACTORY: Guid = Guid(
    0xcacaf262,
    0x9370,
    0x4615,
    [0xa1, 0x3b, 0x9f, 0x55, 0x39, 0xda, 0x4c, 0x0a],
);
const IID_FACTORY: Guid = Guid(
    0xec5ec8a9,
    0xc395,
    0x4314,
    [0x9c, 0x77, 0x54, 0xd7, 0xa9, 0x35, 0xff, 0x70],
);
const PBGRA: Guid = Guid(
    0x6fddc324,
    0x4e03,
    0x4bfe,
    [0xb1, 0x85, 0x3d, 0x77, 0x76, 0x8d, 0xc9, 0x10],
);

#[link(name = "ole32")]
extern "system" {
    fn CoInitializeEx(reserved: Raw, flags: u32) -> Hr;
    fn CoUninitialize();
    fn CoCreateInstance(
        class: *const Guid,
        outer: Raw,
        context: u32,
        iid: *const Guid,
        object: Out,
    ) -> Hr;
}

// Vtable prefixes follow wincodec.h. Unused slots are opaque function pointers.
// All WIC source transforms derive from IWICBitmapSource.
#[repr(C)]
struct Unknown {
    _query_and_add_ref: [Slot; 2],
    release: unsafe extern "system" fn(Raw) -> u32,
}

#[repr(C)]
struct Factory {
    _base_and_from_filename: [Slot; 4],
    decoder_from_stream: unsafe extern "system" fn(Raw, Raw, *const Guid, u32, Out) -> Hr,
    _through_palette: [Slot; 5],
    create_converter: unsafe extern "system" fn(Raw, Out) -> Hr,
    create_scaler: unsafe extern "system" fn(Raw, Out) -> Hr,
    create_clipper: unsafe extern "system" fn(Raw, Out) -> Hr,
    _create_rotator: Slot,
    create_stream: unsafe extern "system" fn(Raw, Out) -> Hr,
}

#[repr(C)]
struct Stream {
    _base_and_two_initializers: [Slot; 16],
    from_memory: unsafe extern "system" fn(Raw, *const u8, u32) -> Hr,
}

#[repr(C)]
struct Decoder {
    _through_frame_count: [Slot; 13],
    get_frame: unsafe extern "system" fn(Raw, u32, Out) -> Hr,
}

#[repr(C)]
struct Source {
    _base: Unknown,
    get_size: unsafe extern "system" fn(Raw, *mut u32, *mut u32) -> Hr,
    get_format: unsafe extern "system" fn(Raw, *mut Guid) -> Hr,
    _resolution_and_palette: [Slot; 2],
    copy_pixels: unsafe extern "system" fn(Raw, *const [i32; 4], u32, u32, *mut u8) -> Hr,
}

#[repr(C)]
struct Clipper {
    _base: Source,
    initialize: unsafe extern "system" fn(Raw, Raw, *const [i32; 4]) -> Hr,
}

#[repr(C)]
struct Scaler {
    _base: Source,
    initialize: unsafe extern "system" fn(Raw, Raw, u32, u32, u32) -> Hr,
}

#[repr(C)]
struct Converter {
    _base: Source,
    initialize: unsafe extern "system" fn(Raw, Raw, *const Guid, u32, Raw, f64, u32) -> Hr,
}

fn check(hr: Hr, operation: &str) -> Result<(), String> {
    if hr < 0 {
        Err(format!("WIC {operation} (0x{hr:08X})"))
    } else {
        Ok(())
    }
}

// Balance both S_OK and S_FALSE, but leave an existing STA alone.
struct Apartment(bool);
impl Apartment {
    fn open() -> Result<Self, String> {
        const RPC_E_CHANGED_MODE: Hr = 0x80010106u32 as i32;
        let hr = unsafe { CoInitializeEx(null_mut(), 0) }; // COINIT_MULTITHREADED
        if hr == RPC_E_CHANGED_MODE {
            return Ok(Self(false));
        }
        check(hr, "CoInitializeEx")?;
        Ok(Self(true))
    }
}
impl Drop for Apartment {
    fn drop(&mut self) {
        if self.0 {
            unsafe { CoUninitialize() }
        }
    }
}

/// One owning, thread-local interface pointer, paired with its actual vtable type.
struct Com<T>(NonNull<*const T>);
impl<T> Com<T> {
    // The supplied native call must return a new reference to the interface T.
    unsafe fn new(operation: &str, call: impl FnOnce(Out) -> Hr) -> Result<Self, String> {
        let mut raw = null_mut();
        check(call(&mut raw), operation)?;
        NonNull::new(raw.cast::<*const T>())
            .map(Self)
            .ok_or_else(|| format!("WIC {operation}: null"))
    }
    fn raw(&self) -> Raw {
        self.0.as_ptr().cast()
    }
    fn vt(&self) -> &T {
        unsafe { &**self.0.as_ptr() }
    }
}
impl<T> Drop for Com<T> {
    fn drop(&mut self) {
        // Each interface starts with IUnknown, including all bitmap transforms.
        unsafe {
            let vtable = *self.raw().cast::<*const Unknown>();
            ((*vtable).release)(self.raw());
        }
    }
}

fn with_frame<T>(
    data: &[u8],
    work: impl FnOnce(&Com<Factory>, &Com<Source>, u32, u32) -> Result<T, String>,
) -> Result<T, String> {
    if !(16..=80 * 1024 * 1024).contains(&data.len()) {
        return Err("图片数据为空或超过限制".into());
    }
    let _apartment = Apartment::open()?;
    // The native decoder is used exclusively for reading. No pointer to data is
    // retained after this scope, including when any of the native calls fails.
    unsafe {
        let factory = Com::<Factory>::new("CreateFactory", |out| {
            CoCreateInstance(&FACTORY, null_mut(), 1, &IID_FACTORY, out)
        })?;
        let stream = Com::<Stream>::new("CreateStream", |out| {
            (factory.vt().create_stream)(factory.raw(), out)
        })?;
        check(
            (stream.vt().from_memory)(stream.raw(), data.as_ptr(), data.len() as u32),
            "InitializeFromMemory",
        )?;
        let decoder = Com::<Decoder>::new("CreateDecoderFromStream", |out| {
            (factory.vt().decoder_from_stream)(factory.raw(), stream.raw(), null(), 0, out)
        })?;
        let frame = Com::<Source>::new("GetFrame", |out| {
            (decoder.vt().get_frame)(decoder.raw(), 0, out)
        })?;
        let (mut width, mut height) = (0, 0);
        check(
            (frame.vt().get_size)(frame.raw(), &mut width, &mut height),
            "GetSize",
        )?;
        if width == 0
            || height == 0
            || width > 65535
            || height > 65535
            || u64::from(width) * u64::from(height) > 100_000_000
        {
            return Err("图片尺寸超出预览范围".into());
        }
        work(&factory, &frame, width, height)
    }
}

pub fn dimensions(data: &[u8]) -> Result<(u32, u32), String> {
    with_frame(data, |_, _, w, h| Ok((w, h)))
}

/// Source-space crop followed by optional area downsampling. Returns a top-down
/// packed DIB in premultiplied 0xAARRGGBB format, suitable for alpha compositing.
pub fn decode(data: &[u8], crop: [u32; 4], size: [u32; 2]) -> Result<Vec<u32>, String> {
    let [x, y, cw, ch] = crop;
    let [width, height] = size;
    with_frame(data, |factory, frame, sw, sh| {
        if x >= sw
            || y >= sh
            || cw > sw - x
            || ch > sh - y
            || width == 0
            || height == 0
            || width > cw
            || height > ch
        {
            return Err("图片裁剪或缩放范围无效".into());
        }
        // At most 100 MP and 400 MB after the frame and crop checks.
        let count = (width * height) as usize;
        let mut pixels = Vec::<u32>::new();
        pixels
            .try_reserve_exact(count)
            .map_err(|_| "预览内存不足".to_string())?;
        // A short or corrupt codec response must never expose uninitialized memory.
        pixels.resize(count, 0);
        let mut source = frame.raw();
        let (clip, scale, format);
        // Source always points to a live frame or transform. Drop in reverse chain
        // order, before the frame, decoder, stream and input data go out of scope.
        unsafe {
            if cw != sw || ch != sh {
                clip = Com::<Clipper>::new("CreateBitmapClipper", |out| {
                    (factory.vt().create_clipper)(factory.raw(), out)
                })?;
                let rect = [x as i32, y as i32, cw as i32, ch as i32];
                check((clip.vt().initialize)(clip.raw(), source, &rect), "Clip")?;
                source = clip.raw();
            }
            if width != cw || height != ch {
                scale = Com::<Scaler>::new("CreateBitmapScaler", |out| {
                    (factory.vt().create_scaler)(factory.raw(), out)
                })?;
                check(
                    (scale.vt().initialize)(scale.raw(), source, width, height, 3),
                    "Scale",
                )?;
                source = scale.raw(); // WICBitmapInterpolationModeFant
            }
            let mut current = Guid::default();
            check(
                ((**source.cast::<*const Source>()).get_format)(source, &mut current),
                "GetPixelFormat",
            )?;
            if current != PBGRA {
                format = Com::<Converter>::new("CreateFormatConverter", |out| {
                    (factory.vt().create_converter)(factory.raw(), out)
                })?;
                check(
                    (format.vt().initialize)(format.raw(), source, &PBGRA, 0, null_mut(), 0.0, 0),
                    "Convert",
                )?;
                source = format.raw();
            }
            let vtable = *source.cast::<*const Source>();
            check(
                ((*vtable).copy_pixels)(
                    source,
                    null(),
                    width * 4,
                    (count * 4) as u32,
                    pixels.as_mut_ptr().cast(),
                ),
                "CopyPixels",
            )?;
        }
        Ok(pixels)
    })
}

#[cfg(test)]
mod tests {
    use super::{decode, dimensions};

    // Four by two, with red pixels outside the crop. BMP rows are bottom-up.
    fn sample() -> [u8; 78] {
        let mut bmp = [0u8; 78];
        bmp[0..2].copy_from_slice(b"BM");
        bmp[2] = 78;
        bmp[10] = 54;
        bmp[14] = 40;
        bmp[18] = 4;
        bmp[22] = 2;
        bmp[26] = 1;
        bmp[28] = 24;
        bmp[34] = 24;
        bmp[54..].copy_from_slice(&[
            0, 0, 255, 0, 255, 0, 0, 255, 0, 0, 0, 255, 0, 0, 255, 255, 0, 0, 255, 0, 0, 0, 0, 255,
        ]);
        bmp
    }

    #[test]
    fn crop_precedes_scaling_and_rows_are_top_down() {
        let data = sample();
        assert_eq!(dimensions(&data).unwrap(), (4, 2));
        let pixels = decode(&data, [1, 0, 2, 2], [1, 2]).unwrap();
        assert_eq!(pixels, [0xff0000ff, 0xff00ff00]);
    }

    #[test]
    fn invalid_data_and_out_of_range_requests_are_rejected() {
        let data = sample();
        assert!(dimensions(&[0; 48]).is_err());
        assert!(decode(&data, [1, 0, u32::MAX, 2], [1, 1]).is_err());
        assert!(decode(&data, [1, 0, 2, 2], [3, 1]).is_err());
        assert!(decode(&data, [1, 0, 2, 2], [0, 1]).is_err());
    }
}
