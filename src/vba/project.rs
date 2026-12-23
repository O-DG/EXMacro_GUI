//! `vbaProject.bin` 만들기, 읽기, 모듈 추가·교체

use super::{compress, crypt, text};
use anyhow::{Context, Result, bail};
use encoding_rs::Encoding;
use std::collections::BTreeMap;
use std::io::{Cursor, Read, Write};

/// `dir` 스트림의 레코드 하나. VERSION(0x0009)만 빼면 모두 id·크기·데이터 형태다.
#[derive(Debug, Clone)]
struct Rec {
    id: u16,
    data: Vec<u8>,
}

fn parse_dir(d: &[u8]) -> Result<Vec<Rec>> {
    let mut out = Vec::new();
    let mut i = 0;
    while i + 6 <= d.len() {
        let id = u16::from_le_bytes([d[i], d[i + 1]]);
        let mut size = u32::from_le_bytes(d[i + 2..i + 6].try_into()?) as usize;
        if id == 0x0009 {
            size = 6; // 규격상 크기 칸은 4지만 실제 데이터는 6바이트다.
        }
        i += 6;
        let data = d.get(i..i + size).context("VBA dir 스트림이 손상되었습니다")?.to_vec();
        i += size;
        out.push(Rec { id, data });
    }
    Ok(out)
}

fn write_dir(recs: &[Rec]) -> Vec<u8> {
    let mut out = Vec::new();
    for r in recs {
        let size = if r.id == 0x0009 { 4 } else { r.data.len() as u32 };
        out.extend_from_slice(&r.id.to_le_bytes());
        out.extend_from_slice(&size.to_le_bytes());
        out.extend_from_slice(&r.data);
    }
    out
}

fn utf16(s: &str) -> Vec<u8> {
    s.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DocKind {
    Workbook,
    Worksheet,
    Chartsheet,
}

impl DocKind {
    fn clsid(self) -> &'static str {
        match self {
            DocKind::Workbook => "0{00020819-0000-0000-C000-000000000046}",
            DocKind::Worksheet => "0{00020820-0000-0000-C000-000000000046}",
            DocKind::Chartsheet => "0{00020821-0000-0000-C000-000000000046}",
        }
    }
}

#[derive(Debug, Clone)]
pub struct Module {
    pub name: String,
    stream: String,
    recs: Vec<Rec>,
    /// 압축을 푼 소스(코드 페이지 바이트)
    source: Vec<u8>,
}

impl Module {
    fn new(name: &str, source: Vec<u8>, is_document: bool, enc: &'static Encoding) -> Self {
        let r = |id, data| Rec { id, data };
        let mbcs = text::encode(name, enc);
        let recs = vec![
            r(0x0019, mbcs.clone()),
            r(0x0047, utf16(name)),
            r(0x001A, mbcs),
            r(0x0032, utf16(name)),
            r(0x001C, vec![]),
            r(0x0048, vec![]),
            r(0x0031, vec![0; 4]),
            r(0x001E, vec![0; 4]),
            r(0x002C, vec![0xFF, 0xFF]),
            r(if is_document { 0x0022 } else { 0x0021 }, vec![]),
            r(0x002B, vec![]),
        ];
        Module { name: name.into(), stream: name.into(), recs, source }
    }
}

#[derive(Debug)]
pub struct VbaProject {
    pub codepage: u16,
    head: Vec<Rec>,
    pub modules: Vec<Module>,
    /// PROJECT 스트림(글자)
    project: String,
    /// 그대로 보존하는 나머지 스트림(사용자 폼 등)
    others: BTreeMap<String, Vec<u8>>,
    /// 사용자 폼 저장소의 CLSID
    clsids: Vec<(std::path::PathBuf, uuid::Uuid)>,
}

fn guid() -> String {
    use std::hash::{BuildHasher, Hasher};
    let r = || std::collections::hash_map::RandomState::new().build_hasher().finish();
    let (a, b) = (r(), r());
    format!(
        "{{{:08X}-{:04X}-4{:03X}-{:04X}-{:012X}}}",
        a >> 32,
        (a >> 16) & 0xFFFF,
        a & 0xFFF,
        0x8000 | (b >> 48 & 0x3FFF),
        b & 0xFFFF_FFFF_FFFF
    )
}

fn crlf(s: &str) -> String {
    s.replace("\r\n", "\n").replace('\n', "\r\n")
}

impl VbaProject {
    pub fn encoding(&self) -> &'static Encoding {
        text::encoding_for(self.codepage)
    }

    /// 통합 문서와 시트의 코드 이름을 받아 새 프로젝트를 만든다.
    pub fn create(docs: &[(String, DocKind)], codepage: u16) -> Self {
        let enc = text::encoding_for(codepage);
        let r = |id, data| Rec { id, data };
        let mut head = vec![
            r(0x0001, 3u32.to_le_bytes().to_vec()), // 64비트 Windows
            r(0x0002, 0x0409u32.to_le_bytes().to_vec()),
            r(0x0014, 0x0409u32.to_le_bytes().to_vec()),
            r(0x0003, codepage.to_le_bytes().to_vec()),
            r(0x0004, b"VBAProject".to_vec()),
            r(0x0005, vec![]),
            r(0x0040, vec![]),
            r(0x0006, vec![]),
            r(0x003D, vec![]),
            r(0x0007, vec![0; 4]),
            r(0x0008, vec![0; 4]),
            r(0x0009, vec![1, 0, 0, 0, 1, 0]),
            r(0x000C, vec![]),
            r(0x003C, vec![]),
        ];
        for (name, libid) in [
            ("stdole", "*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation"),
            ("Office", "*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL#Microsoft Office 16.0 Object Library"),
        ] {
            head.push(r(0x0016, name.as_bytes().to_vec()));
            head.push(r(0x003E, utf16(name)));
            let mut d = (libid.len() as u32).to_le_bytes().to_vec();
            d.extend_from_slice(libid.as_bytes());
            d.extend_from_slice(&[0; 6]);
            head.push(r(0x000D, d));
        }
        let id = guid();
        let mut project = format!("ID=\"{id}\"\r\n");
        for (n, _) in docs {
            project += &format!("Document={n}/&H00000000\r\n");
        }
        project += "Name=\"VBAProject\"\r\nHelpContextID=\"0\"\r\nVersionCompatible32=\"393222000\"\r\n";
        project += &format!("CMG=\"{}\"\r\n", crypt::encrypt(&id, &[0; 4], 0x15));
        project += &format!("DPB=\"{}\"\r\n", crypt::encrypt(&id, &[0], 0x2A));
        project += &format!("GC=\"{}\"\r\n", crypt::encrypt(&id, &[0xFF], 0x3F));
        project += "\r\n[Host Extender Info]\r\n&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n";
        project += "\r\n[Workspace]\r\n";
        let modules = docs
            .iter()
            .map(|(n, k)| {
                let src = format!(
                    "Attribute VB_Name = \"{n}\"\r\nAttribute VB_Base = \"{}\"\r\nAttribute VB_GlobalNameSpace = False\r\n\
                     Attribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\n\
                     Attribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = True\r\n",
                    k.clsid()
                );
                Module::new(n, text::encode(&src, enc), true, enc)
            })
            .collect();
        VbaProject { codepage, head, modules, project, others: BTreeMap::new(), clsids: vec![] }
    }

    pub fn read(bin: &[u8]) -> Result<Self> {
        let mut cf = cfb::CompoundFile::open(Cursor::new(bin)).context("vbaProject.bin을 열 수 없습니다")?;
        let mut streams: BTreeMap<String, Vec<u8>> = BTreeMap::new();
        let clsids = cf
            .walk()
            .filter(|e| e.is_storage() && !e.clsid().is_nil())
            .map(|e| (e.path().to_path_buf(), *e.clsid()))
            .collect();
        let paths: Vec<_> = cf.walk().filter(|e| e.is_stream()).map(|e| e.path().to_path_buf()).collect();
        for p in paths {
            let mut buf = Vec::new();
            cf.open_stream(&p)?.read_to_end(&mut buf)?;
            streams.insert(p.to_string_lossy().replace('\\', "/"), buf);
        }
        let mut take = |name: &str| {
            let key = streams.keys().find(|k| k.eq_ignore_ascii_case(name)).cloned();
            key.and_then(|k| streams.remove(&k))
        };
        let dir = compress::decompress(&take("/VBA/dir").context("VBA dir 스트림이 없습니다")?)?;
        let project_raw = take("/PROJECT").context("PROJECT 스트림이 없습니다")?;
        take("/PROJECTwm");
        take("/VBA/_VBA_PROJECT");
        let recs = parse_dir(&dir)?;
        let codepage = recs
            .iter()
            .find(|r| r.id == 0x0003 && r.data.len() == 2)
            .map_or(1252, |r| u16::from_le_bytes([r.data[0], r.data[1]]));
        let enc = text::encoding_for(codepage);
        let split = recs.iter().position(|r| r.id == 0x000F).context("VBA 모듈 목록이 없습니다")?;
        let head = recs[..split].to_vec();
        let mut modules = Vec::new();
        let mut cur: Option<Module> = None;
        for r in &recs[split..] {
            match r.id {
                0x000F | 0x0013 | 0x0010 => continue,
                0x0019 => {
                    let name = text::decode(&r.data, enc);
                    cur = Some(Module { stream: name.clone(), name, recs: vec![], source: vec![] });
                }
                _ => {}
            }
            let Some(m) = cur.as_mut() else { continue };
            m.recs.push(r.clone());
            match r.id {
                0x0032 => {
                    let u: Vec<u16> = r.data.chunks_exact(2).map(|c| u16::from_le_bytes([c[0], c[1]])).collect();
                    m.stream = String::from_utf16_lossy(&u);
                }
                0x001A => m.stream = text::decode(&r.data, enc),
                0x002B => modules.extend(cur.take()),
                _ => {}
            }
        }
        for m in &mut modules {
            let raw = take(&format!("/VBA/{}", m.stream))
                .with_context(|| format!("VBA 모듈 '{}'을(를) 찾을 수 없습니다", m.name))?;
            let off = m
                .recs
                .iter_mut()
                .find(|r| r.id == 0x0031 && r.data.len() == 4)
                .map(|r| {
                    let off = u32::from_le_bytes([r.data[0], r.data[1], r.data[2], r.data[3]]) as usize;
                    r.data = vec![0; 4]; // 컴파일 캐시를 버리므로 소스가 맨 앞에 온다.
                    off
                })
                .unwrap_or(0);
            m.source = compress::decompress(raw.get(off..).context("VBA 모듈 위치가 잘못되었습니다")?)?;
        }
        // __SRP_* 는 컴파일 캐시라서 소스와 어긋나지 않게 버린다.
        streams.retain(|k, _| !k.to_ascii_uppercase().starts_with("/VBA/__SRP_"));
        Ok(VbaProject { codepage, head, modules, project: text::decode(&project_raw, enc), others: streams, clsids })
    }

    /// 보기 암호나 보호가 걸려 있는가?
    pub fn is_protected(&self) -> bool {
        let get = |k: &str| {
            self.project
                .lines()
                .find_map(|l| l.strip_prefix(k)?.trim().strip_prefix('"')?.strip_suffix('"'))
                .and_then(crypt::decrypt)
        };
        get("CMG=").is_some_and(|d| d.iter().any(|b| *b != 0)) || get("DPB=").is_some_and(|d| d.len() > 1)
    }

    pub fn module_source(&self, name: &str) -> Option<String> {
        let m = self.modules.iter().find(|m| m.name.eq_ignore_ascii_case(name))?;
        Some(text::decode(&m.source, self.encoding()))
    }

    /// 표준 모듈을 넣는다. 같은 이름이 있으면 소스만 바꾼다. 바꿨으면 `true`.
    pub fn set_module(&mut self, name: &str, code: &str) -> Result<bool> {
        let enc = self.encoding();
        let src = crlf(&format!("Attribute VB_Name = \"{name}\"\n{}", text::make_safe(code, enc)));
        let src = text::encode(&src, enc);
        if let Some(m) = self.modules.iter_mut().find(|m| m.name.eq_ignore_ascii_case(name)) {
            if !m.recs.iter().any(|r| r.id == 0x0021) {
                bail!("'{name}'은(는) 표준 모듈이 아니라서 바꿀 수 없습니다");
            }
            m.source = src;
            return Ok(true);
        }
        self.modules.push(Module::new(name, src, false, enc));
        // [Host Extender Info] 앞의 속성 부분, Name= 바로 앞에 모듈을 적는다.
        let line = format!("Module={name}\r\n");
        let at = self
            .project
            .find("\nName=")
            .map(|p| p + 1)
            .context("PROJECT 스트림 형식을 이해할 수 없습니다")?;
        self.project.insert_str(at, &line);
        Ok(false)
    }

    pub fn write(&self) -> Result<Vec<u8>> {
        let enc = self.encoding();
        let mut recs = self.head.clone();
        recs.push(Rec { id: 0x000F, data: (self.modules.len() as u16).to_le_bytes().to_vec() });
        recs.push(Rec { id: 0x0013, data: vec![0xFF, 0xFF] });
        for m in &self.modules {
            recs.extend(m.recs.iter().cloned());
        }
        recs.push(Rec { id: 0x0010, data: vec![] });

        let mut wm = Vec::new();
        for m in &self.modules {
            wm.extend(text::encode(&m.name, enc));
            wm.push(0);
            wm.extend(utf16(&m.name));
            wm.extend([0, 0]);
        }
        wm.extend([0, 0]);

        let mut cf = cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
        cf.create_storage("/VBA")?;
        let mut put = |path: &str, data: &[u8]| -> Result<()> {
            if let Some(parent) = std::path::Path::new(path).parent()
                && !cf.exists(parent)
            {
                cf.create_storage_all(parent)?;
            }
            cf.create_stream(path)?.write_all(data)?;
            Ok(())
        };
        // 버전 0xFFFF: 컴파일 캐시 없이 소스에서 다시 컴파일하게 한다.
        put("/VBA/_VBA_PROJECT", &[0xCC, 0x61, 0xFF, 0xFF, 0, 0, 0])?;
        put("/VBA/dir", &compress::compress(&write_dir(&recs)))?;
        for m in &self.modules {
            put(&format!("/VBA/{}", m.stream), &compress::compress(&m.source))?;
        }
        put("/PROJECTwm", &wm)?;
        put("/PROJECT", &text::encode(&self.project, enc))?;
        for (k, v) in &self.others {
            put(k, v)?;
        }
        for (p, id) in &self.clsids {
            if cf.exists(p) {
                cf.set_storage_clsid(p, *id)?;
            }
        }
        cf.flush()?;
        Ok(cf.into_inner().into_inner())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sample() -> VbaProject {
        VbaProject::create(
            &[("ThisWorkbook".into(), DocKind::Workbook), ("Sheet1".into(), DocKind::Worksheet)],
            949,
        )
    }

    #[test]
    fn create_write_read() {
        let mut p = sample();
        assert!(!p.set_module("EXMacro", "Public Sub 인사()\n    MsgBox \"안녕\"\nEnd Sub\n").unwrap());
        let q = VbaProject::read(&p.write().unwrap()).unwrap();
        assert_eq!(q.codepage, 949);
        assert!(!q.is_protected());
        let names: Vec<_> = q.modules.iter().map(|m| m.name.as_str()).collect();
        assert_eq!(names, ["ThisWorkbook", "Sheet1", "EXMacro"]);
        let src = q.module_source("exmacro").unwrap();
        assert!(src.starts_with("Attribute VB_Name = \"EXMacro\"\r\nPublic Sub 인사()\r\n"));
        assert_eq!(q.project.matches("Module=EXMacro").count(), 1);
    }

    #[test]
    fn replacing_keeps_other_modules() {
        let mut p = sample();
        p.set_module("Mine", "' keep").unwrap();
        p.set_module("EXMacro", "' one").unwrap();
        let mut q = VbaProject::read(&p.write().unwrap()).unwrap();
        assert!(q.set_module("EXMacro", "' two").unwrap());
        assert!(q.set_module("ThisWorkbook", "").is_err());
        let r = VbaProject::read(&q.write().unwrap()).unwrap();
        assert!(r.module_source("Mine").unwrap().contains("keep"));
        assert!(r.module_source("EXMacro").unwrap().contains("two"));
        assert_eq!(r.modules.len(), 4);
    }

    #[test]
    fn detects_password() {
        let mut p = sample();
        let id = guid();
        let i = p.project.find("DPB=").unwrap();
        let j = p.project[i..].find("\r\n").unwrap() + i;
        p.project.replace_range(i..j, &format!("DPB=\"{}\"", crypt::encrypt(&id, &[9; 29], 8)));
        assert!(p.is_protected());
    }
}
