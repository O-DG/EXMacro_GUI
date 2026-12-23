//! MS-OVBA 2.4.1 압축 형식

use anyhow::{Result, bail};

const CHUNK: usize = 4096;

/// 현재 위치에서 오프셋/길이에 쓰는 비트 수: (length_mask, offset_shift, max_len)
fn token_params(pos: usize) -> (u16, u32, usize) {
    let mut bits = 4;
    while (1usize << bits) < pos {
        bits += 1;
    }
    let length_mask = 0xFFFFu16 >> bits;
    (length_mask, 16 - bits as u32, length_mask as usize + 3)
}

pub fn compress(data: &[u8]) -> Vec<u8> {
    let mut out = vec![1u8];
    for chunk in data.chunks(CHUNK) {
        let mut body = Vec::with_capacity(chunk.len());
        // 3바이트 해시 → 최근 위치 사슬
        let mut head = vec![usize::MAX; 4096];
        let mut prev = vec![usize::MAX; chunk.len()];
        let hash = |p: usize| {
            (chunk[p] as usize ^ ((chunk[p + 1] as usize) << 4) ^ ((chunk[p + 2] as usize) << 7)) & 0xFFF
        };
        let mut pos = 0;
        while pos < chunk.len() {
            let flag_at = body.len();
            body.push(0);
            for bit in 0..8 {
                if pos >= chunk.len() {
                    break;
                }
                let (_, shift, max_len) = token_params(pos);
                let (mut best_len, mut best_off) = (0, 0);
                if pos + 3 <= chunk.len() {
                    let mut cand = head[hash(pos)];
                    let mut tries = 64;
                    while cand != usize::MAX && tries > 0 {
                        let limit = max_len.min(chunk.len() - pos);
                        let len = (0..limit).take_while(|&k| chunk[cand + k] == chunk[pos + k]).count();
                        if len > best_len {
                            (best_len, best_off) = (len, pos - cand);
                        }
                        cand = prev[cand];
                        tries -= 1;
                    }
                }
                let step = if best_len >= 3 {
                    let token = (((best_off - 1) as u16) << shift) | (best_len - 3) as u16;
                    body.extend_from_slice(&token.to_le_bytes());
                    body[flag_at] |= 1 << bit;
                    best_len
                } else {
                    body.push(chunk[pos]);
                    1
                };
                for p in pos..pos + step {
                    if p + 3 <= chunk.len() {
                        let h = hash(p);
                        prev[p] = head[h];
                        head[h] = p;
                    }
                }
                pos += step;
            }
        }
        if body.len() > CHUNK {
            // 압축하면 더 커지는 블록은 원본 그대로 저장한다. 이때 길이는 항상 4096이어야 하므로
            // 마지막 블록이 짧으면 VBA 소스에 영향이 없는 공백으로 채운다.
            out.extend_from_slice(&(0x3000u16 | (CHUNK - 1) as u16).to_le_bytes());
            out.extend_from_slice(chunk);
            out.resize(out.len() + CHUNK - chunk.len(), b' ');
        } else {
            out.extend_from_slice(&(0xB000u16 | (body.len() - 1) as u16).to_le_bytes());
            out.extend_from_slice(&body);
        }
    }
    out
}

pub fn decompress(data: &[u8]) -> Result<Vec<u8>> {
    if data.first() != Some(&1) {
        bail!("VBA 압축 데이터의 시작 표시가 올바르지 않습니다");
    }
    let mut out = Vec::new();
    let mut i = 1;
    while i + 2 <= data.len() {
        let head = u16::from_le_bytes([data[i], data[i + 1]]);
        i += 2;
        let size = (head & 0x0FFF) as usize + 1;
        let end = (i + size).min(data.len());
        if (head >> 12) & 7 != 3 {
            bail!("VBA 압축 블록 서명이 올바르지 않습니다");
        }
        if head & 0x8000 == 0 {
            out.extend_from_slice(&data[i..end]);
            i = end;
            continue;
        }
        let start = out.len();
        while i < end {
            let flags = data[i];
            i += 1;
            for bit in 0..8 {
                if i >= end {
                    break;
                }
                if flags & (1 << bit) == 0 {
                    out.push(data[i]);
                    i += 1;
                } else {
                    if i + 2 > end {
                        bail!("VBA 압축 데이터가 중간에 끊겼습니다");
                    }
                    let token = u16::from_le_bytes([data[i], data[i + 1]]);
                    i += 2;
                    let (mask, shift, _) = token_params(out.len() - start);
                    let len = (token & mask) as usize + 3;
                    let off = (token >> shift) as usize + 1;
                    if off > out.len() - start {
                        bail!("VBA 압축 데이터의 참조 위치가 잘못되었습니다");
                    }
                    for _ in 0..len {
                        out.push(out[out.len() - off]);
                    }
                }
            }
        }
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn spec_example() {
        // MS-OVBA 3.2.3 예제
        let c = compress(&[b'a'; 73]);
        assert_eq!(c, [0x01, 0x03, 0xB0, 0x02, 0x61, 0x45, 0x00]);
        assert_eq!(decompress(&c).unwrap(), [b'a'; 73]);
    }

    #[test]
    fn round_trip() {
        let mut seed = 12345u32;
        let mut rnd = || {
            seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
            (seed >> 16) as u8
        };
        for len in [0usize, 1, 2, 3, 17, 4095, 4096, 4097, 9000, 20000] {
            let noise: Vec<u8> = (0..len).map(|_| rnd()).collect();
            let text: Vec<u8> = (0..len).map(|i| b"Dim x As Long\r\n"[(i * i / 7) % 15]).collect();
            for d in [noise, text] {
                let back = decompress(&compress(&d)).unwrap();
                assert!(back.starts_with(&d), "len {len}");
                assert!(back[d.len()..].iter().all(|b| *b == b' '), "len {len}");
            }
        }
    }
}
