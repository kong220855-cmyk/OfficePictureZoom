//! CPU compositor. Reuse one top-down DIB and the horizontal interpolation table.
//! The common 1:1 case is just a bounded span copy, with no resampling.
use crate::image::{Geometry, Layer, View};

const BG: u32 = 0xEAEEF3;
#[derive(Default)]
pub struct Canvas {
    pub pixels: Vec<u32>,
    columns: Vec<Tap>,
}
#[derive(Clone, Copy)]
struct Tap {
    lo: usize,
    hi: usize,
    weight: u32,
}

#[inline(always)]
fn tap(p: f64, limit: usize) -> Tap {
    let v = (p - 0.5).clamp(0., (limit - 1) as f64);
    let lo = v as usize;
    Tap {
        lo,
        hi: (lo + 1).min(limit - 1),
        weight: ((v - lo as f64) * 256. + 0.5) as u32,
    }
}
#[inline(always)]
fn mix(a: u32, b: u32, t: u32) -> u32 {
    let rb = ((a & 0xff00ff) * (256 - t) + (b & 0xff00ff) * t + 0x800080) >> 8;
    let g = ((a & 0xff00) * (256 - t) + (b & 0xff00) * t + 0x8000) >> 8;
    (rb & 0xff00ff) | (g & 0xff00)
}
#[inline(always)]
fn sample(row1: &[u32], row2: &[u32], x: Tap, t: u32) -> u32 {
    mix(
        mix(row1[x.lo], row1[x.hi], x.weight),
        mix(row2[x.lo], row2[x.hi], x.weight),
        t,
    )
}
impl Canvas {
    pub fn render(&mut self, g: Geometry, v: View, base: &Layer, detail: Option<&Layer>) {
        let width = v.width as usize;
        let height = v.height as usize;
        if width == 0 || height == 0 {
            return;
        }
        let count = width * height;
        if self.pixels.capacity() > count * 3 {
            self.pixels = Vec::new();
        }
        self.pixels.resize(count, BG);
        let visible = v.visible(g);
        let layer = detail
            .filter(|d| v.zoom > base.request.density() && d.request.area.contains(visible))
            .unwrap_or(base);
        let r = layer.request;
        let area = r.area;
        let (cx, cy) = v.center(g);
        let sw = r.w as usize;
        let sh = r.h as usize;
        let dx = r.w as f64 / area.w as f64;
        let dy = r.h as f64 / area.h as f64;
        let ox = g.bounds.w as f64 * 0.5 - area.x as f64;
        let oy = g.bounds.h as f64 * 0.5 - area.y as f64;
        let src = &layer.pixels;
        if g.xy == 0. && g.yx == 0. {
            let span = |center: f64, extent: f64, bound: usize| {
                let start = (center - extent * 0.5 - 0.5).ceil() as usize;
                let end = (center + extent * 0.5 - 0.5).ceil() as usize;
                (start.min(bound), end.min(bound))
            };
            let (x1, x2) = span(cx, g.width * v.zoom, width);
            let (y1, y2) = span(cy, g.height * v.zoom, height);
            self.pixels[..y1 * width].fill(BG);
            self.pixels[y2 * width..].fill(BG);
            if x2 <= x1 || y2 <= y1 {
                self.pixels.fill(BG);
                return;
            }
            let source_x = |x: usize| (ox + g.xx * (x as f64 + 0.5 - cx) / v.zoom) * dx;
            let source_y = |y: usize| (oy + g.yy * (y as f64 + 0.5 - cy) / v.zoom) * dy;
            let direct =
                g.xx > 0. && g.yy > 0. && (dx - v.zoom).abs() < 1e-9 && (dy - v.zoom).abs() < 1e-9;
            let x0 = source_x(x1) as usize;
            let y0 = source_y(y1) as usize;
            let copy = direct && x0 + x2 - x1 <= sw && y0 + y2 - y1 <= sh;
            if !copy {
                self.columns.clear();
                self.columns.extend((x1..x2).map(|x| tap(source_x(x), sw)));
            }
            for y in y1..y2 {
                let row = &mut self.pixels[y * width..(y + 1) * width];
                row[..x1].fill(BG);
                row[x2..].fill(BG);
                let dest = &mut row[x1..x2];
                if copy {
                    let start = (y0 + y - y1) * sw + x0;
                    dest.copy_from_slice(&src[start..start + (x2 - x1)]);
                } else {
                    let ty = tap(source_y(y), sh);
                    let a = &src[ty.lo * sw..(ty.lo + 1) * sw];
                    let b = &src[ty.hi * sw..(ty.hi + 1) * sw];
                    for (pixel, &tx) in dest.iter_mut().zip(&self.columns) {
                        *pixel = sample(a, b, tx, ty.weight);
                    }
                }
            }
        } else {
            // Inverse map rotated images. Rotating a full-size original would
            // need a second large pixel buffer and introduce a second resample.
            let step_x = g.xx * dx / v.zoom;
            let step_y = g.yx * dy / v.zoom;
            for (y, row) in self.pixels.chunks_exact_mut(width).enumerate() {
                let yrel = (y as f64 + 0.5 - cy) / v.zoom;
                let x0 = (ox + g.xy * yrel) * dx + (0.5 - cx) * step_x;
                let y0 = (oy + g.yy * yrel) * dy + (0.5 - cx) * step_y;
                for (x, pixel) in row.iter_mut().enumerate() {
                    let u = x0 + x as f64 * step_x;
                    let t = y0 + x as f64 * step_y;
                    if u < 0. || t < 0. || u >= sw as f64 || t >= sh as f64 {
                        *pixel = BG;
                        continue;
                    }
                    let xt = tap(u, sw);
                    let yt = tap(t, sh);
                    let a = &src[yt.lo * sw..(yt.lo + 1) * sw];
                    let b = &src[yt.hi * sw..(yt.hi + 1) * sw];
                    *pixel = sample(a, b, xt, yt.weight);
                }
            }
        }
    }
}
