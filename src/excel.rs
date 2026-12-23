//! 설치된 Excel을 COM으로 다룬다: 형식 변환, 매크로 실행.

use anyhow::Result;
use std::path::Path;

#[cfg(not(windows))]
mod imp {
    use super::*;
    pub fn convert_to_xlsm(_: &Path, _: &Path) -> Result<()> {
        anyhow::bail!("Windows에서만 지원합니다")
    }
    pub fn open_and_run(_: &Path, _: &str) -> Result<()> {
        anyhow::bail!("Windows에서만 지원합니다")
    }
    pub fn is_installed() -> bool {
        false
    }
}

#[cfg(windows)]
mod imp {
    use super::*;
    use anyhow::{Context, anyhow};
    use windows::Win32::System::Com::*;
    use windows::Win32::System::Ole::DISPID_PROPERTYPUT;
    use windows::Win32::System::Variant::VARIANT;
    use windows::core::{BSTR, GUID, HSTRING, PCWSTR};

    struct Com;
    impl Com {
        fn init() -> Result<Self> {
            unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED).ok()? };
            Ok(Com)
        }
    }
    impl Drop for Com {
        fn drop(&mut self) {
            unsafe { CoUninitialize() };
        }
    }

    struct Obj(IDispatch);

    impl Obj {
        fn invoke(&self, name: &str, flags: DISPATCH_FLAGS, args: &[VARIANT]) -> Result<VARIANT> {
            unsafe {
                let wide = HSTRING::from(name);
                let mut id = 0;
                self.0
                    .GetIDsOfNames(&GUID::zeroed(), &PCWSTR(wide.as_ptr()), 1, 0x0400, &mut id)
                    .with_context(|| format!("Excel에 {name} 기능이 없습니다"))?;
                let mut rev: Vec<VARIANT> = args.iter().rev().cloned().collect();
                let mut put = DISPID_PROPERTYPUT;
                let mut p = DISPPARAMS { rgvarg: rev.as_mut_ptr(), cArgs: rev.len() as u32, ..Default::default() };
                if flags == DISPATCH_PROPERTYPUT {
                    p.rgdispidNamedArgs = &mut put;
                    p.cNamedArgs = 1;
                }
                let mut out = VARIANT::default();
                let mut ex = EXCEPINFO::default();
                self.0
                    .Invoke(id, &GUID::zeroed(), 0x0400, flags, &p, Some(&mut out), Some(&mut ex), None)
                    .map_err(|e| {
                        let d = ex.bstrDescription.display().to_string();
                        anyhow!("Excel {name} 실패: {}", if d.is_empty() { e.message() } else { d })
                    })?;
                Ok(out)
            }
        }
        fn get(&self, name: &str) -> Result<Obj> {
            let v = self.invoke(name, DISPATCH_PROPERTYGET, &[])?;
            Ok(Obj(IDispatch::try_from(&v)?))
        }
        fn put(&self, name: &str, v: VARIANT) -> Result<()> {
            self.invoke(name, DISPATCH_PROPERTYPUT, &[v]).map(drop)
        }
        fn call(&self, name: &str, args: &[VARIANT]) -> Result<VARIANT> {
            self.invoke(name, DISPATCH_METHOD, args)
        }
    }

    fn s(p: impl AsRef<str>) -> VARIANT {
        VARIANT::from(BSTR::from(p.as_ref()))
    }

    fn full(p: &Path) -> Result<String> {
        Ok(std::path::absolute(p)?.to_string_lossy().into_owned())
    }

    fn start() -> Result<Obj> {
        unsafe {
            let id = CLSIDFromProgID(&HSTRING::from("Excel.Application")).context("Excel이 설치되어 있지 않습니다")?;
            Ok(Obj(CoCreateInstance(&id, None, CLSCTX_LOCAL_SERVER).context("Excel을 시작할 수 없습니다")?))
        }
    }

    pub fn is_installed() -> bool {
        unsafe { CLSIDFromProgID(&HSTRING::from("Excel.Application")).is_ok() }
    }

    pub fn convert_to_xlsm(src: &Path, dst: &Path) -> Result<()> {
        let _com = Com::init()?;
        let app = start()?;
        let run = || -> Result<()> {
            app.put("DisplayAlerts", VARIANT::from(false))?;
            // 변환만 하므로 원본의 매크로는 실행하지 않는다(msoAutomationSecurityForceDisable).
            app.put("AutomationSecurity", VARIANT::from(3i32))?;
            let v = app.get("Workbooks")?.call("Open", &[s(full(src)?), VARIANT::from(0i32), VARIANT::from(true)])?;
            let wb = Obj(IDispatch::try_from(&v)?);
            wb.call("SaveAs", &[s(full(dst)?), VARIANT::from(52i32)])?;
            wb.call("Close", &[VARIANT::from(false)])?;
            Ok(())
        };
        let r = run();
        let _ = app.call("Quit", &[]);
        r
    }

    /// 파일을 Excel 창에 열고 매크로를 실행한다. 창은 사용자가 이어서 쓰도록 열어 둔다.
    pub fn open_and_run(path: &Path, macro_name: &str) -> Result<()> {
        let _com = Com::init()?;
        let app = start()?;
        app.put("Visible", VARIANT::from(true))?;
        app.put("UserControl", VARIANT::from(true))?;
        let v = app.get("Workbooks")?.call("Open", &[s(full(path)?)])?;
        let wb = Obj(IDispatch::try_from(&v)?);
        let name = wb.invoke("Name", DISPATCH_PROPERTYGET, &[])?;
        let name = BSTR::try_from(&name)?.display().to_string().replace('\'', "''");
        app.call("Run", &[s(format!("'{name}'!{macro_name}"))])?;
        Ok(())
    }
}

pub fn is_installed() -> bool {
    imp::is_installed()
}

/// .xls/.xlsb/.csv를 .xlsm으로 바꾼다.
pub fn convert_to_xlsm(src: &Path, dst: &Path) -> Result<()> {
    imp::convert_to_xlsm(src, dst)
}

pub fn open_and_run(path: &Path, macro_name: &str) -> Result<()> {
    // COM으로 열면 Excel의 웹 파일 차단을 건너뛰게 되므로 여기서 직접 막는다.
    if crate::apply::has_zone(path) {
        anyhow::bail!("웹에서 받은 매크로 파일이라 바로 실행하지 않습니다. 파일 속성에서 '차단 해제'한 뒤 다시 시도하세요.");
    }
    imp::open_and_run(path, macro_name)
}
