//! VBA 소스를 파일의 코드 페이지로 옮기기

use encoding_rs::Encoding;

pub fn encoding_for(codepage: u16) -> &'static Encoding {
    match codepage {
        949 => encoding_rs::EUC_KR,
        932 => encoding_rs::SHIFT_JIS,
        936 => encoding_rs::GBK,
        950 => encoding_rs::BIG5,
        874 => encoding_rs::WINDOWS_874,
        1250 => encoding_rs::WINDOWS_1250,
        1251 => encoding_rs::WINDOWS_1251,
        1253 => encoding_rs::WINDOWS_1253,
        1254 => encoding_rs::WINDOWS_1254,
        1255 => encoding_rs::WINDOWS_1255,
        1256 => encoding_rs::WINDOWS_1256,
        1257 => encoding_rs::WINDOWS_1257,
        1258 => encoding_rs::WINDOWS_1258,
        65001 => encoding_rs::UTF_8,
        _ => encoding_rs::WINDOWS_1252,
    }
}

pub fn encode(s: &str, enc: &'static Encoding) -> Vec<u8> {
    enc.encode(s).0.into_owned()
}

pub fn decode(b: &[u8], enc: &'static Encoding) -> String {
    enc.decode_without_bom_handling(b).0.into_owned()
}

fn fits(c: char, enc: &'static Encoding) -> bool {
    c.is_ascii() || {
        let mut buf = [0u8; 4];
        !enc.encode(c.encode_utf8(&mut buf)).2
    }
}

/// 식별자에 쓸 수 없는 글자는 `x` + 16진수로 바꾼다.
pub fn safe_ident(name: &str, enc: &'static Encoding) -> String {
    name.chars().map(|c| if fits(c, enc) { c.to_string() } else { format!("x{:X}", c as u32) }).collect()
}

/// 코드 페이지에 없는 글자를 문자열에서는 `ChrW`로, 이름에서는 16진수로, 주석에서는 `?`로 바꾼다.
pub fn make_safe(code: &str, enc: &'static Encoding) -> String {
    if code.chars().all(|c| fits(c, enc)) {
        return code.to_string();
    }
    let mut out = String::with_capacity(code.len());
    for (i, line) in code.split('\n').enumerate() {
        if i > 0 {
            out.push('\n');
        }
        let mut it = line.chars().peekable();
        while let Some(c) = it.next() {
            match c {
                '"' => {
                    let mut segs: Vec<String> = Vec::new();
                    let mut cur = String::new();
                    while let Some(c) = it.next() {
                        if c == '"' {
                            if it.peek() == Some(&'"') {
                                it.next();
                                cur.push_str("\"\"");
                                continue;
                            }
                            break;
                        }
                        if fits(c, enc) {
                            cur.push(c);
                        } else {
                            if !cur.is_empty() {
                                segs.push(format!("\"{}\"", std::mem::take(&mut cur)));
                            }
                            let mut buf = [0u16; 2];
                            for u in c.encode_utf16(&mut buf) {
                                segs.push(format!("ChrW(&H{u:X})"));
                            }
                        }
                    }
                    if !cur.is_empty() || segs.is_empty() {
                        segs.push(format!("\"{cur}\""));
                    }
                    if segs.len() == 1 {
                        out.push_str(&segs[0]);
                    } else {
                        // 우선순위가 바뀌지 않게 괄호로 묶고, 줄이 길어지면 이어 쓴다.
                        out.push('(');
                        for (k, chunk) in segs.chunks(20).enumerate() {
                            if k > 0 {
                                out.push_str(" & _\n        ");
                            }
                            out.push_str(&chunk.join(" & "));
                        }
                        out.push(')');
                    }
                }
                '\'' => {
                    out.push('\'');
                    out.extend(it.by_ref().map(|c| if fits(c, enc) { c } else { '?' }));
                }
                c if fits(c, enc) => out.push(c),
                c => out.push_str(&format!("x{:X}", c as u32)),
            }
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn keeps_encodable_korean() {
        let s = "MsgBox \"완료\" ' 끝";
        assert_eq!(make_safe(s, encoding_for(949)), s);
    }

    #[test]
    fn escapes_unencodable() {
        assert_eq!(make_safe("x = \"a🎉\"", encoding_for(949)), "x = (\"a\" & ChrW(&HD83C) & ChrW(&HDF89))");
        assert_eq!(
            make_safe("v_합 = \"합\"\"b\" ' 합", encoding_for(1252)),
            "v_xD569 = (ChrW(&HD569) & \"\"\"b\") ' ?"
        );
    }
}
