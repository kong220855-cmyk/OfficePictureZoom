//! In-memory regression tests for the viewer. No Office instance, screen, files
//! or input simulation are involved. Expected pixels use a forward mapping,
//! independent of the inverse transform used by the compositor.
use crate::image::{Geometry, Layer, Region, Request, Source, View};
use crate::paint::Canvas;

const QUARTER: u32 = 90 * 60_000;
const BACKGROUND: u32 = 0xea_eef3;

fn color(x: u32, y: u32) -> u32 {
    // Neighboring pixels differ substantially, so a one-pixel shift or
    // inadvertent interpolation is detectable, even on a thin strip.
    ((x * 197 + y * 23) % 256) << 16 | ((x * 11 + y * 151) % 256) << 8 | ((x * 17 + y * 89) % 256)
}

fn pattern(area: Region) -> Layer {
    let pixels = (area.y..area.y + area.h)
        .flat_map(|y| (area.x..area.x + area.w).map(move |x| color(x, y)))
        .collect();
    Layer {
        request: Request {
            area,
            w: area.w,
            h: area.h,
        },
        pixels,
    }
}

fn forward(x: u32, y: u32, w: u32, h: u32, turns: u32, flips: u32) -> (u32, u32) {
    let x = if flips & 1 != 0 { w - x - 1 } else { x };
    let y = if flips & 2 != 0 { h - y - 1 } else { y };
    match turns {
        0 => (x, y),
        1 => (h - 1 - y, x),
        2 => (w - 1 - x, h - 1 - y),
        3 => (y, w - 1 - x),
        _ => unreachable!(),
    }
}

#[test]
fn actual_size_preserves_every_pixel_in_all_quarter_turns_and_flips() {
    let mut canvas = Canvas::default();
    for (w, h) in [(7, 4), (4, 7), (5, 5), (1, 9), (1, 1)] {
        let layer = pattern(Region { x: 0, y: 0, w, h });
        for turns in 0..4 {
            for flips in 0..4 {
                let g = Geometry::new(w, h, turns * QUARTER, flips & 1 != 0, flips & 2 != 0);
                let (dw, dh) = if turns % 2 == 0 { (w, h) } else { (h, w) };
                assert_eq!((g.width, g.height), (dw as f64, dh as f64));
                // Odd spare dimensions also exercise half-pixel center alignment.
                for (extra_x, extra_y) in [(0, 0), (5, 6), (2, 3)] {
                    let mut view = View::new(dw + extra_x, dh + extra_y, 0, g);
                    view.reset(g, false);
                    let mut expected = vec![BACKGROUND; (view.width * view.height) as usize];
                    for y in 0..h {
                        for x in 0..w {
                            let (tx, ty) = forward(x, y, w, h, turns, flips);
                            let col = tx + extra_x.div_ceil(2);
                            let row = ty + extra_y.div_ceil(2);
                            expected[(row * view.width + col) as usize] = color(x, y);
                        }
                    }
                    canvas.render(g, view, &layer, None);
                    assert_eq!(
                        canvas.pixels, expected,
                        "{w}x{h}, turns={turns}, flips={flips}"
                    );
                }
            }
        }
    }
}

#[test]
fn actual_size_and_pan_copy_only_the_visible_rectangle() {
    let g = Geometry::new(17, 13, 0, false, false);
    let layer = pattern(g.bounds);
    let mut view = View::new(7, 5, 0, g);
    view.reset(g, false);
    let mut canvas = Canvas::default();
    for (dx, dy, left, top) in [
        (0., 0., 5, 4),
        (3., -2., 2, 6),
        (1000., 1000., 0, 0),
        (-1000., -1000., 10, 8),
    ] {
        view.pan(g, dx, dy);
        canvas.render(g, view, &layer, None);
        assert_eq!(
            canvas.pixels,
            pattern(Region {
                x: left,
                y: top,
                w: 7,
                h: 5
            })
            .pixels
        );
    }
}

#[test]
fn wheel_zoom_keeps_the_selected_point_under_the_cursor() {
    let (x, y) = (144., 211.);
    for angle in [0, QUARTER, 37 * 60_000] {
        let g = Geometry::new(1800, 1400, angle, true, false);
        let mut v = View::new(803, 611, 15, g);
        v.reset(g, false);
        v.pan(g, 52., -43.);
        let anchor = |v: View| {
            let dx = (x - v.width as f64 * 0.5 - v.x) / v.zoom;
            let dy = (y - v.height as f64 * 0.5 - v.y) / v.zoom;
            (g.xx * dx + g.xy * dy, g.yx * dx + g.yy * dy)
        };
        let old = anchor(v);
        for steps in [1., 2.5, -0.5, -3.] {
            v.scale_at(g, steps, x, y);
            let next = anchor(v);
            assert!((next.0 - old.0).abs() < 1e-9 && (next.1 - old.1).abs() < 1e-9);
        }
        assert!((v.zoom - 1.).abs() < 1e-9);
        assert!(!v.fitted);
    }
}

#[test]
fn resize_respects_fit_mode_manual_zoom_and_scroll_limits() {
    let g = Geometry::new(1200, 600, 0, false, false);
    let mut view = View::new(640, 440, 20, g);
    assert_eq!(view.zoom, 0.5);
    view.resize(g, 340, 300, 20);
    assert_eq!(view.zoom, 0.25);
    view.scale_at(g, 1000., 170., 150.);
    assert_eq!(view.zoom, 64.);
    view.pan(g, 300., -200.);
    view.resize(g, 800, 600, 18);
    assert_eq!((view.zoom, view.x, view.y), (64., 300., -200.));
    view.scale_at(g, -1000., 23., 77.);
    assert_eq!((view.zoom, view.x, view.y), (0.01, 0., 0.));
    view.reset(g, true);
    assert!(view.fitted);
    assert_eq!(view.zoom, view.fit(g));
    view.resize(g, 0, 0, 20);
    assert!(view.zoom.is_finite() && view.zoom > 0.);
}

// 24-bit bottom-up DIB with rows padded to a DWORD. This small synthetic
// image exercises the same crop, decoder and compositor boundary as a document.
fn bmp(w: u32, h: u32) -> Vec<u8> {
    let stride = (3 * w + 3) & !3;
    let size = 54 + stride * h;
    let mut bytes = vec![0u8; size as usize];
    bytes[..2].copy_from_slice(b"BM");
    bytes[2..6].copy_from_slice(&size.to_le_bytes());
    bytes[10] = 54;
    bytes[14] = 40;
    bytes[18..22].copy_from_slice(&w.to_le_bytes());
    bytes[22..26].copy_from_slice(&h.to_le_bytes());
    bytes[26] = 1;
    bytes[28] = 24;
    for y in 0..h {
        for x in 0..w {
            let i = (54 + stride * (h - 1 - y) + 3 * x) as usize;
            bytes[i..i + 3].copy_from_slice(&color(x, y).to_le_bytes()[..3]);
        }
    }
    bytes
}

#[test]
fn asymmetric_crop_is_applied_before_rotation_and_flip() {
    let data = bmp(16, 8);
    let mut src = Source::new(data, [12500, 25000, 25000, 12500, QUARTER, 1, 0]).unwrap();
    let g = src.geom;
    assert_eq!((g.width, g.height), (5., 10.));
    let view = View::new(5, 10, 0, g);
    let layer = src.load_overview(view).unwrap();
    let mut zoomed = view;
    zoomed.scale_at(g, 20., 2., 5.);
    assert!(src.detail(zoomed, &layer, None).is_none());
    let mut canvas = Canvas::default();
    canvas.render(g, view, &layer, None);
    for y in 0..5 {
        for x in 0..10 {
            let (tx, ty) = forward(x, y, 10, 5, 1, 1);
            assert_eq!(canvas.pixels[(ty * 5 + tx) as usize], color(x + 2, y + 2));
        }
    }
    assert!(Source::new(bmp(16, 8), [50000, 0, 50000, 0, 0, 0, 0]).is_err());
    assert!(Source::new(bmp(16, 8), [0, 0, 0, 0, 0, 2, 0]).is_err());
}

#[test]
fn edge_tiles_are_bounded_reused_and_match_the_full_resolution_image() {
    let data = bmp(800, 600);
    let mut canvas = Canvas::default();
    let mut reference = Canvas::default();
    let full = Layer {
        request: Request {
            area: Region {
                x: 0,
                y: 0,
                w: 640,
                h: 480,
            },
            w: 640,
            h: 480,
        },
        pixels: pattern(Region {
            x: 80,
            y: 60,
            w: 640,
            h: 480,
        })
        .pixels,
    };
    for angle in [0, QUARTER, 2 * QUARTER, 3 * QUARTER, 31 * 60_000] {
        let mut src = Source::new(data.clone(), [10000, 10000, 10000, 10000, angle, 0, 1]).unwrap();
        let g = src.geom;
        let mut v = View::new(121, 99, 6, g);
        let base = src.load_overview(v).unwrap();
        assert!(src.detail(v, &base, None).is_none());
        v.reset(g, false);
        let center = src.detail(v, &base, None).unwrap();
        let centered = src.decode(center).unwrap();
        canvas.render(g, v, &base, Some(&centered));
        reference.render(g, v, &full, None);
        assert_eq!(
            canvas.pixels, reference.pixels,
            "center tile, angle {angle}"
        );
        let mut previous = Some(centered);
        for (dx, dy) in [(1., 1.), (-1., 1.), (-1., -1.), (1., -1.)] {
            v.pan(g, 10000. * dx, 10000. * dy);
            let visible = v.visible(g);
            if visible.w == 0 || visible.h == 0 {
                assert!(src.detail(v, &base, previous.as_ref()).is_none());
                continue;
            }
            // When the old tile no longer covers the viewport, draw the
            // overview until the new request completes.
            canvas.render(g, v, &base, previous.as_ref());
            reference.render(g, v, &base, None);
            assert_eq!(canvas.pixels, reference.pixels, "stale tile, angle {angle}");
            let request = src.detail(v, &base, previous.as_ref()).unwrap();
            assert!(g.bounds.contains(request.area));
            assert!(request.area.contains(visible));
            assert_eq!((request.w, request.h), (request.area.w, request.area.h));
            let tile = src.decode(request).unwrap();
            canvas.render(g, v, &base, Some(&tile));
            reference.render(g, v, &full, None);
            assert_eq!(
                canvas.pixels, reference.pixels,
                "angle {angle}, edge {dx} {dy}"
            );
            v.pan(g, -dx * 3., -dy * 2.);
            assert!(src.detail(v, &base, Some(&tile)).is_none());
            previous = Some(tile);
        }
    }
}
