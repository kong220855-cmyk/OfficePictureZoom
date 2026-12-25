//! Image geometry is always expressed in original, cropped source pixels.
//! Cursor anchoring, the zoom indicator and hit tests never depend on decode size.
use crate::{vector, wic};

pub const MAX_INPUT: usize = 80 * 1024 * 1024;
const PREVIEW_PIXELS: f64 = 6_000_000.0;
const DETAIL_PIXELS: f64 = 12_000_000.0;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Region {
    pub x: u32,
    pub y: u32,
    pub w: u32,
    pub h: u32,
}
impl Region {
    pub fn contains(self, b: Region) -> bool {
        self.x <= b.x
            && self.y <= b.y
            && self.x + self.w >= b.x + b.w
            && self.y + self.h >= b.y + b.h
    }
    fn padded(self, bounds: Region) -> Region {
        let px = (self.w / 5).max(144);
        let py = (self.h / 5).max(144);
        let x = self.x.saturating_sub(px);
        let y = self.y.saturating_sub(py);
        Region {
            x,
            y,
            w: (self.x + self.w + px).min(bounds.w) - x,
            h: (self.y + self.h + py).min(bounds.h) - y,
        }
    }
}

pub struct Source {
    bytes: Vec<u8>,
    crop: Region,
    pub vector: bool,
    pub geom: Geometry,
}

#[derive(Clone, Copy)]
pub struct Geometry {
    pub bounds: Region,
    pub width: f64,
    pub height: f64,
    // Inverse display rotation and flips (screen coordinates -> raw image).
    pub xx: f64,
    pub xy: f64,
    pub yx: f64,
    pub yy: f64,
}

impl Geometry {
    pub fn new(w: u32, h: u32, angle: u32, flip_x: bool, flip_y: bool) -> Self {
        let (s, c) = match angle {
            0 => (0., 1.),
            5400000 => (1., 0.),
            10800000 => (0., -1.),
            16200000 => (-1., 0.),
            _ => ((angle as f64 / 60000.).to_radians()).sin_cos(),
        };
        let fx = if flip_x { -1. } else { 1. };
        let fy = if flip_y { -1. } else { 1. };
        Self {
            bounds: Region { x: 0, y: 0, w, h },
            width: (w as f64 * c.abs() + h as f64 * s.abs()).round().max(1.),
            height: (h as f64 * c.abs() + w as f64 * s.abs()).round().max(1.),
            xx: c * fx,
            xy: s * fx,
            yx: -s * fy,
            yy: c * fy,
        }
    }
}

#[derive(Clone, Copy, Debug)]
pub struct View {
    pub width: u32,
    pub height: u32,
    pub padding: u32,
    pub x: f64,
    pub y: f64,
    pub zoom: f64,
    pub fitted: bool,
}
impl View {
    pub fn new(w: u32, h: u32, padding: u32, g: Geometry) -> Self {
        let mut v = Self {
            width: w,
            height: h,
            padding,
            x: 0.,
            y: 0.,
            zoom: 1.,
            fitted: true,
        };
        v.reset(g, true);
        v
    }
    pub fn fit(self, g: Geometry) -> f64 {
        let inner = |size: u32| size.saturating_sub(self.padding * 2).max(1) as f64;
        (inner(self.width) / g.width).min(inner(self.height) / g.height)
    }
    pub fn reset(&mut self, g: Geometry, fit: bool) {
        self.fitted = fit;
        self.zoom = if fit { self.fit(g) } else { 1. };
        self.x = 0.;
        self.y = 0.;
    }
    pub fn resize(&mut self, g: Geometry, width: u32, height: u32, padding: u32) {
        self.width = width;
        self.height = height;
        self.padding = padding;
        if self.fitted {
            self.reset(g, true);
        } else {
            self.constrain(g);
        }
    }
    pub fn scale_at(&mut self, g: Geometry, step: f64, x: f64, y: f64) {
        let fit = self.fit(g);
        let next = (self.zoom * 1.2f64.powf(step)).clamp((fit / 4.).min(0.01), (fit * 4.).max(64.));
        let ratio = 1. - next / self.zoom;
        self.x += (x - self.width as f64 / 2. - self.x) * ratio;
        self.y += (y - self.height as f64 / 2. - self.y) * ratio;
        self.fitted = false;
        self.zoom = next;
        self.constrain(g);
    }
    pub fn pan(&mut self, g: Geometry, dx: f64, dy: f64) {
        self.x += dx;
        self.y += dy;
        self.constrain(g);
    }
    fn constrain(&mut self, g: Geometry) {
        let dx = ((g.width * self.zoom - self.width as f64) * 0.5).max(0.);
        let dy = ((g.height * self.zoom - self.height as f64) * 0.5).max(0.);
        self.x = self.x.clamp(-dx, dx);
        self.y = self.y.clamp(-dy, dy);
    }
    pub fn center(self, g: Geometry) -> (f64, f64) {
        let align =
            |a: f64, width: f64| (a - width * self.zoom * 0.5).round() + width * self.zoom * 0.5;
        (
            align(self.width as f64 * 0.5 + self.x, g.width),
            align(self.height as f64 * 0.5 + self.y, g.height),
        )
    }
    pub fn visible(self, g: Geometry) -> Region {
        let (cx, cy) = self.center(g);
        let dx = (self.width as f64 * 0.5 - cx) / self.zoom;
        let dy = (self.height as f64 * 0.5 - cy) / self.zoom;
        let span = |a: f64, b: f64, sz: u32| {
            let mid = sz as f64 * 0.5 + a * dx + b * dy;
            let r = (a.abs() * self.width as f64 + b.abs() * self.height as f64) * 0.5 / self.zoom;
            let lo = ((mid - r - 1.).floor() as u32).min(sz);
            let hi = ((mid + r + 1.).ceil() as u32).min(sz);
            (lo, hi.saturating_sub(lo))
        };
        let (x, w) = span(g.xx, g.xy, g.bounds.w);
        let (y, h) = span(g.yx, g.yy, g.bounds.h);
        Region { x, y, w, h }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Request {
    pub area: Region,
    pub w: u32,
    pub h: u32,
}
impl Request {
    fn new(area: Region, desired: f64, budget: f64, vector: bool) -> Self {
        let density = desired.min((budget / (area.w as f64 * area.h as f64)).sqrt());
        let side = |n: u32| {
            ((n as f64 * density).ceil() as u32)
                .max(1)
                .min(if vector { 65535 } else { n })
        };
        Self {
            area,
            w: side(area.w),
            h: side(area.h),
        }
    }
    pub fn density(self) -> f64 {
        (self.w as f64 / self.area.w as f64).min(self.h as f64 / self.area.h as f64)
    }
}
pub struct Layer {
    pub request: Request,
    pub pixels: Vec<u32>,
}

impl Source {
    pub fn new(bytes: Vec<u8>, values: [u32; 7]) -> Result<Self, String> {
        if !(16..=MAX_INPUT).contains(&bytes.len()) {
            return Err("图片大小无效".into());
        }
        let vector = bytes.starts_with(&[0xd7, 0xcd, 0xc6, 0x9a])
            || matches!(bytes[..4], [1 | 2, 0, 9, 0])
            || (bytes.len() >= 88 && &bytes[40..44] == b" EMF" && bytes[..4] == [1, 0, 0, 0]);
        let (w, h) = if vector {
            vector::dimensions(&bytes)?
        } else {
            wic::dimensions(&bytes)?
        };
        let [l, t, r, b, angle, fx, fy] = values;
        if l.saturating_add(r) >= 100000
            || t.saturating_add(b) >= 100000
            || angle >= 21600000
            || fx > 1
            || fy > 1
        {
            return Err("图片变换参数无效".into());
        }
        let edge = |p: u32, n: u32| (p as f64 * n as f64 / 100000.).round_ties_even() as u32;
        let x = edge(l, w);
        let y = edge(t, h);
        let crop = Region {
            x,
            y,
            w: w.saturating_sub(x + edge(r, w)),
            h: h.saturating_sub(y + edge(b, h)),
        };
        if crop.w == 0 || crop.h == 0 {
            return Err("图片裁剪区域为空".into());
        }
        let geom = Geometry::new(crop.w, crop.h, angle, fx != 0, fy != 0);
        Ok(Self {
            bytes,
            crop,
            vector,
            geom,
        })
    }
    pub fn load_overview(&mut self, v: View) -> Result<Layer, String> {
        let request = Request::new(
            self.geom.bounds,
            2. * v.fit(self.geom),
            PREVIEW_PIXELS,
            self.vector,
        );
        let layer = self.decode(request)?;
        // The overview is permanent. A full-resolution bitmap will never
        // need an additional decode, even after the window is resized.
        if !self.vector && request.w == self.crop.w && request.h == self.crop.h {
            self.bytes = Vec::new();
        }
        Ok(layer)
    }
    pub fn detail(&self, v: View, overview: &Layer, detail: Option<&Layer>) -> Option<Request> {
        let want = if self.vector { v.zoom } else { v.zoom.min(1.) };
        if overview.request.density() + 1e-7 >= want {
            return None;
        }
        let visible = v.visible(self.geom);
        if visible.w == 0 || visible.h == 0 {
            return None;
        }
        if let Some(tile) = detail {
            if tile.request.area.contains(visible) && tile.request.density() + 1e-7 >= want {
                return None;
            }
        }
        let area = visible.padded(self.geom.bounds);
        let req = Request::new(area, want * 1.45, DETAIL_PIXELS, self.vector);
        if detail.is_some_and(|d| d.request == req) {
            return None;
        }
        Some(req)
    }
    pub fn decode(&self, request: Request) -> Result<Layer, String> {
        let area = request.area;
        let region = [self.crop.x + area.x, self.crop.y + area.y, area.w, area.h];
        let size = [request.w, request.h];
        let mut pixels = if self.vector {
            vector::decode(&self.bytes, region, size)?
        } else {
            wic::decode(&self.bytes, region, size)?
        };
        if pixels.len() != request.w as usize * request.h as usize {
            return Err("解码结果不完整".into());
        }
        // Like the original viewer, display transparent pixels over a white page.
        // PBGRA is already premultiplied, so adding the missing white component
        // after WIC filtering avoids a second blend on every subsequent repaint.
        for p in &mut pixels {
            let white = 255 - (*p >> 24);
            *p = (*p & 0x00ff_ffff).wrapping_add(white * 0x010101) & 0x00ff_ffff;
        }
        Ok(Layer { request, pixels })
    }
}
