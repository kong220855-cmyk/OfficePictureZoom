//! Off-screen measurement only. Excluded from the installed executable.
use crate::image::{Source, View};
use crate::paint::Canvas;
use std::{
    hint::black_box,
    mem::{size_of, zeroed},
    time::Instant,
};
use windows_sys::Win32::System::{ProcessStatus::*, Threading::GetCurrentProcess};

fn memory() -> String {
    unsafe {
        let mut v: PROCESS_MEMORY_COUNTERS_EX = zeroed();
        v.cb = size_of::<PROCESS_MEMORY_COUNTERS_EX>() as u32;
        if GetProcessMemoryInfo(
            GetCurrentProcess(),
            (&mut v as *mut PROCESS_MEMORY_COUNTERS_EX).cast(),
            v.cb,
        ) == 0
        {
            return "unknown".into();
        }
        format!(
            "private={:.1} peakPrivate={:.1} peakWS={:.1}",
            v.PrivateUsage as f64 / 1048576.,
            v.PeakPagefileUsage as f64 / 1048576.,
            v.PeakWorkingSetSize as f64 / 1048576.
        )
    }
}
fn ms(t: Instant) -> f64 {
    t.elapsed().as_secs_f64() * 1000.
}

pub fn run() {
    let args: Vec<_> = std::env::args().skip(1).collect();
    let v = if args.len() > 1 && args[1] == "full" {
        [0; 7]
    } else {
        [2400, 2500, 1650, 1800, 0, 0, 0]
    };
    println!("Sample {}", args[0]);
    let mut canvas = Canvas::default();
    let t = Instant::now();
    let mut source = Source::new(std::fs::read(&args[0]).unwrap(), v).unwrap();
    let g = source.geom;
    let mut view = View::new(1440, 900, 18, g);
    let fit = view.zoom;
    let base = source.load_overview(view).unwrap();
    canvas.render(g, view, &base, None);
    black_box(&canvas.pixels);
    println!("first={:.2} {}", ms(t), memory());
    let mut times = [0.; 12];
    for (i, slot) in times.iter_mut().enumerate() {
        view.zoom = fit * 1.12f64.powi(i.min(12 - i) as i32);
        view.x = -((i % 3) as f64) * 14.;
        view.y = -((i % 2) as f64) * 10.;
        let t = Instant::now();
        canvas.render(g, view, &base, None);
        black_box(&canvas.pixels);
        *slot = ms(t);
    }
    times.sort_by(f64::total_cmp);
    println!(
        "zoom median={:.2} mean={:.2} max={:.2} {}",
        (times[5] + times[6]) * 0.5,
        times.iter().sum::<f64>() / 12.,
        times[11],
        memory()
    );
    view.reset(g, false);
    let t = Instant::now();
    let detail = source
        .detail(view, &base, None)
        .map(|r| source.decode(r).unwrap());
    canvas.render(g, view, &base, detail.as_ref());
    black_box(&canvas.pixels);
    println!("actual={:.2} {}", ms(t), memory());
    let t = Instant::now();
    for i in 0..12 {
        view.x = -((i % 3) as f64) * 29.;
        view.y = -((i % 2) as f64) * 21.;
        canvas.render(g, view, &base, detail.as_ref());
        black_box(&canvas.pixels);
    }
    println!("pan mean={:.2} {}", ms(t) / 12., memory());
}
