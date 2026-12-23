//! PROJECT 스트림의 CMG/DPB/GC 값 (MS-OVBA 2.4.3 데이터 암호화)

/// 프로젝트 ID 문자열로 만드는 1바이트 키
fn project_key(project_id: &str) -> u8 {
    project_id.bytes().fold(0u8, |a, b| a.wrapping_add(b))
}

pub fn encrypt(project_id: &str, data: &[u8], seed: u8) -> String {
    let key = project_key(project_id);
    let version_enc = seed ^ 2;
    let key_enc = seed ^ key;
    let mut out = vec![seed, version_enc, key_enc];
    let (mut unenc1, mut enc1, mut enc2) = (key, key_enc, version_enc);
    let mut push = |b: u8, out: &mut Vec<u8>| {
        let e = b ^ enc2.wrapping_add(unenc1);
        out.push(e);
        enc2 = enc1;
        enc1 = e;
        unenc1 = b;
    };
    for _ in 0..(seed & 6) / 2 {
        push(7, &mut out);
    }
    for b in (data.len() as u32).to_le_bytes() {
        push(b, &mut out);
    }
    for &b in data {
        push(b, &mut out);
    }
    out.iter().map(|b| format!("{b:02X}")).collect()
}

pub fn decrypt(hex: &str) -> Option<Vec<u8>> {
    let raw: Vec<u8> = (0..hex.len() / 2).map(|i| u8::from_str_radix(hex.get(i * 2..i * 2 + 2)?, 16).ok()).collect::<Option<_>>()?;
    let [seed, version_enc, key_enc, rest @ ..] = raw.as_slice() else { return None };
    let (mut unenc1, mut enc1, mut enc2) = (seed ^ key_enc, *key_enc, *version_enc);
    let plain: Vec<u8> = rest
        .iter()
        .map(|&e| {
            let b = e ^ enc2.wrapping_add(unenc1);
            enc2 = enc1;
            enc1 = e;
            unenc1 = b;
            b
        })
        .collect();
    let skip = ((seed & 6) / 2) as usize;
    let len = u32::from_le_bytes(plain.get(skip..skip + 4)?.try_into().ok()?) as usize;
    plain.get(skip + 4..skip + 4 + len).map(<[u8]>::to_vec)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn round_trip() {
        let id = "{917DED54-440B-4FD1-A5C1-74ACF261E600}";
        for seed in [0u8, 0x15, 0x7E, 0xFF] {
            assert_eq!(decrypt(&encrypt(id, &[1, 2, 3, 4], seed)).unwrap(), [1, 2, 3, 4]);
        }
    }

    #[test]
    fn spec_example() {
        // MS-OVBA 3.1.7의 예제 값
        assert_eq!(decrypt("0705D8E3D8EDDBF1DBF1DBF1DBF1"), Some(vec![0, 0, 0, 0]));
        assert_eq!(decrypt("0E0CD1ECDFF4E7F5E7F5E7"), Some(vec![0]));
        assert_eq!(decrypt("1517CAF1D6F9D7F9D706"), Some(vec![0xFF]));
    }
}
