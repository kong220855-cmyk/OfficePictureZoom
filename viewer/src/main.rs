#![cfg_attr(not(any(test, feature = "bench")), windows_subsystem = "windows")]

#[cfg(feature = "bench")]
mod benchmark;
#[cfg(test)]
mod geometry_tests;
mod image;
mod paint;
mod vector;
mod wic;
#[cfg(not(feature = "bench"))]
mod window;

#[cfg(not(feature = "bench"))]
fn main() {
    // One bounded, inherited input stream. Never accept image paths, URLs or
    // commands. Closing the last window ends this process and all worker threads.
    let _ = run();
}

#[cfg(not(feature = "bench"))]
fn run() -> Result<(), String> {
    use std::io::Read;
    let args: Vec<_> = std::env::args().skip(1).collect();
    if !matches!(args.len(), 2 | 9) || args[0] != "--preview" {
        return Err("无效参数".into());
    }
    let length = args
        .last()
        .unwrap()
        .parse::<usize>()
        .map_err(|_| "无效长度")?;
    if !(16..=image::MAX_INPUT).contains(&length) {
        return Err("超出大小限制".into());
    }
    let mut transform = [0; 7];
    for (slot, token) in transform.iter_mut().zip(&args[1..args.len() - 1]) {
        *slot = token.parse().map_err(|_| "无效参数")?;
    }
    let mut bytes = vec![0; length];
    std::io::stdin()
        .lock()
        .read_exact(&mut bytes)
        .map_err(|_| "未收到完整图片")?;
    let source = image::Source::new(bytes, transform)?;
    window::show(source)
}

#[cfg(feature = "bench")]
fn main() {
    benchmark::run();
}
