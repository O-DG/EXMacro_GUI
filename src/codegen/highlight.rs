//! 코드 미리보기용 간단한 구문 색칠

use super::Lang;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Tok {
    Plain,
    Keyword,
    Str,
    Comment,
    Number,
}

const VBA_KW: &[&str] = &[
    "and", "as", "boolean", "byref", "byval", "call", "case", "const", "dim", "do", "double", "each", "else", "elseif",
    "empty", "end", "error", "exit", "explicit", "false", "for", "function", "goto", "if", "in", "is", "like", "long",
    "loop", "new", "next", "not", "nothing", "object", "on", "option", "or", "private", "public", "redim", "resume",
    "select", "set", "step", "string", "sub", "then", "to", "true", "variant", "while", "with",
];
const JS_KW: &[&str] = &[
    "break", "case", "catch", "const", "continue", "else", "false", "for", "function", "if", "in", "instanceof", "let",
    "new", "null", "of", "return", "switch", "this", "throw", "true", "try", "typeof", "undefined", "while",
];

pub fn tokenize(code: &str, lang: Lang) -> Vec<(Tok, &str)> {
    let mut out = Vec::new();
    let mut i = 0;
    let line_end = |i: usize| code[i..].find('\n').map_or(code.len(), |p| i + p);
    while i < code.len() {
        let rest = &code[i..];
        let c = rest.chars().next().unwrap_or(' ');
        let (tok, end) = if (lang == Lang::Vba && c == '\'') || (lang == Lang::Gas && rest.starts_with("//")) {
            (Tok::Comment, line_end(i))
        } else if lang == Lang::Gas && rest.starts_with("/*") {
            (Tok::Comment, rest.find("*/").map_or(code.len(), |p| i + p + 2))
        } else if c == '"' || (lang == Lang::Gas && (c == '\'' || c == '`')) {
            let mut end = code.len();
            let mut it = rest.char_indices().skip(1);
            while let Some((p, ch)) = it.next() {
                if ch == '\\' && lang == Lang::Gas {
                    it.next();
                } else if ch == c {
                    end = i + p + 1;
                    break;
                } else if ch == '\n' && c != '`' {
                    end = i + p;
                    break;
                }
            }
            (Tok::Str, end)
        } else if c.is_alphabetic() || c == '_' {
            let n = rest.find(|c: char| !c.is_alphanumeric() && c != '_').unwrap_or(rest.len());
            let w = &rest[..n];
            let kw = match lang {
                Lang::Vba => VBA_KW.contains(&w.to_lowercase().as_str()),
                Lang::Gas => JS_KW.contains(&w),
            };
            (if kw { Tok::Keyword } else { Tok::Plain }, i + n)
        } else if c.is_ascii_digit() {
            let n = rest.find(|c: char| !c.is_ascii_alphanumeric() && c != '.').unwrap_or(rest.len());
            (Tok::Number, i + n)
        } else {
            (Tok::Plain, i + c.len_utf8())
        };
        let end = end.max(i + c.len_utf8());
        out.push((tok, &code[i..end]));
        i = end;
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn covers_all_text() {
        for lang in [Lang::Vba, Lang::Gas] {
            for code in ["Dim x ' 주석\nx = \"가\"\"나\" & 12", "// a\nconst s = `x\ny`; /* c */ 'q\\'z", "\"열린", "/*"] {
                let joined: String = tokenize(code, lang).iter().map(|t| t.1).collect();
                assert_eq!(joined, code);
            }
        }
    }
}
