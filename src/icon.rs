//! 앱 아이콘: 딥그린 바탕 위의 블록 세 개

/// 한 변이 `n` 픽셀인 RGBA 그림
pub fn rgba(n: u32) -> Vec<u8> {
    const GREEN: [f32; 3] = [11.0, 93.0, 59.0];
    let s = 64.0 / n as f32;
    // 둥근 사각형 안이면 1, 가장자리는 한 픽셀 너비로 부드럽게
    let inside = |x: f32, y: f32, r: [f32; 4], rad: f32| {
        let dx = (r[0] + rad - x).max(x - (r[2] - rad)).max(0.0);
        let dy = (r[1] + rad - y).max(y - (r[3] - rad)).max(0.0);
        ((rad - (dx * dx + dy * dy).sqrt()) / s + 0.5).clamp(0.0, 1.0)
    };
    let bars = [[15.0, 15.0, 49.0, 24.0], [23.0, 28.0, 49.0, 37.0], [15.0, 41.0, 41.0, 50.0]];
    let mut out = Vec::with_capacity((n * n * 4) as usize);
    for y in 0..n {
        for x in 0..n {
            let (fx, fy) = ((x as f32 + 0.5) * s, (y as f32 + 0.5) * s);
            let bar = bars.iter().map(|b| inside(fx, fy, *b, 3.0)).fold(0.0, f32::max);
            out.extend(GREEN.map(|c| (c + (255.0 - c) * bar) as u8));
            out.push((inside(fx, fy, [1.0, 1.0, 63.0, 63.0], 15.0) * 255.0) as u8);
        }
    }
    out
}

/// 여러 크기를 담은 Windows `.ico` 파일
pub fn ico() -> Vec<u8> {
    const SIZES: [u32; 7] = [16, 20, 24, 32, 48, 64, 256];
    let images: Vec<Vec<u8>> = SIZES.iter().map(|&n| dib(n)).collect();
    let mut out = vec![0, 0, 1, 0, SIZES.len() as u8, 0];
    let mut at = 6 + 16 * SIZES.len() as u32;
    for (n, img) in SIZES.iter().zip(&images) {
        // 256은 0으로 적는다.
        out.extend([*n as u8, *n as u8, 0, 0, 1, 0, 32, 0]);
        out.extend((img.len() as u32).to_le_bytes());
        out.extend(at.to_le_bytes());
        at += img.len() as u32;
    }
    out.extend(images.concat());
    out
}

/// 아이콘 안에 넣는 32비트 비트맵(아래 줄부터 BGRA, 뒤에 빈 마스크)
fn dib(n: u32) -> Vec<u8> {
    let mask = n.div_ceil(32) * 4 * n;
    let mut out = Vec::new();
    for v in [40, n, n * 2, 1 | 32 << 16, 0, n * n * 4 + mask, 0, 0, 0, 0] {
        out.extend(v.to_le_bytes());
    }
    for row in rgba(n).chunks((n * 4) as usize).rev() {
        for p in row.chunks(4) {
            out.extend([p[2], p[1], p[0], p[3]]);
        }
    }
    out.resize(out.len() + mask as usize, 0);
    out
}

#[cfg(test)]
mod tests {
    /// 저장소의 아이콘 파일이 그림 코드와 같은지 확인한다. 다르면 `EXMACRO_WRITE_ICON=1`로 다시 만든다.
    #[test]
    fn icon_file_is_current() {
        let path = concat!(env!("CARGO_MANIFEST_DIR"), "/assets/exmacro.ico");
        if std::env::var_os("EXMACRO_WRITE_ICON").is_some() {
            std::fs::write(path, super::ico()).unwrap();
        }
        assert!(std::fs::read(path).unwrap() == super::ico());
    }
}
