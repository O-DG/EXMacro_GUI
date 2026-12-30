//! 설치된 Excel을 COM으로 다룬다: 형식 변환, 매크로 실행.

use anyhow::Result;
use std::path::{Path, PathBuf};
use std::sync::Arc;
use std::sync::atomic::{AtomicBool, Ordering};
use std::time::Duration;

/// 언제 그만둘지
#[derive(Clone)]
pub struct Limit {
    pub timeout: Duration,
    /// 참이 되면 멈춘다.
    pub cancel: Option<Arc<AtomicBool>>,
}

impl Limit {
    fn cancelled(&self) -> bool {
        self.cancel.as_ref().is_some_and(|c| c.load(Ordering::Relaxed))
    }
}

impl From<Duration> for Limit {
    fn from(timeout: Duration) -> Self {
        Limit { timeout, cancel: None }
    }
}

#[cfg(not(windows))]
mod imp {
    use super::*;
    pub fn convert_to_xlsm(_: &Path, _: &Path) -> Result<()> {
        anyhow::bail!("Windows에서만 지원합니다")
    }
    pub fn open_and_run(_: &Path, _: &str) -> Result<()> {
        anyhow::bail!("Windows에서만 지원합니다")
    }
    pub fn run_hidden(_: Hidden, _: Limit, _: impl FnMut(usize, &str) -> Result<()>) -> Result<()> {
        anyhow::bail!("Excel이 설치된 Windows에서만 지원합니다")
    }
    pub fn add_buttons(_: &Path, _: &str, _: &[(String, String)], _: Limit) -> Result<String> {
        anyhow::bail!("Excel이 설치된 Windows에서만 지원합니다")
    }
    pub fn export_pages(_: &Path, _: &[String], _: usize, _: &Path, _: Limit) -> Result<Vec<(String, PathBuf)>> {
        anyhow::bail!("Excel이 설치된 Windows에서만 지원합니다")
    }
    pub fn pdf_to_png(_: &[u8], _: u32) -> Result<Vec<u8>> {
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
    use std::sync::mpsc::RecvTimeoutError;
    use std::time::Instant;
    use windows::Win32::Foundation::{CloseHandle, HANDLE, WAIT_OBJECT_0};
    use windows::Win32::System::Com::*;
    use windows::Win32::System::Ole::DISPID_PROPERTYPUT;
    use windows::Win32::System::Threading::*;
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

    /// 부를 때 알리는 언어(미국 영어). 사용자의 언어로 부르면 그 안에서 도는 VBA까지 영향을 받아,
    /// 한국어 Excel에서 표시 형식 "General"을 받지 않는다. 단추로 실행할 때의 VBA는 늘 영어로 돈다.
    const ENGLISH: u32 = 0x0409;

    struct Obj(IDispatch);

    impl Obj {
        fn invoke(&self, name: &str, flags: DISPATCH_FLAGS, args: &[VARIANT]) -> Result<VARIANT> {
            unsafe {
                let wide = HSTRING::from(name);
                let mut id = 0;
                self.0
                    .GetIDsOfNames(&GUID::zeroed(), &PCWSTR(wide.as_ptr()), 1, ENGLISH, &mut id)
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
                    .Invoke(id, &GUID::zeroed(), ENGLISH, flags, &p, Some(&mut out), Some(&mut ex), None)
                    .map_err(|e| {
                        let d = ex.bstrDescription.display().to_string();
                        // 까닭을 적지 않은 오류: "Workbooks 클래스 중 Open 메서드에 오류가 있습니다."
                        if name == "Open" && d.contains("Open") {
                            return anyhow!("Excel이 파일을 열지 못했습니다. 파일이 손상되었을 수 있으니 Excel에서 직접 열어 확인하세요");
                        }
                        anyhow!("Excel {name} 실패: {}", if d.is_empty() { e.message() } else { d })
                    })?;
                Ok(out)
            }
        }
        fn get(&self, name: &str) -> Result<Obj> {
            let v = self.invoke(name, DISPATCH_PROPERTYGET, &[])?;
            Ok(Obj(IDispatch::try_from(&v)?))
        }
        fn item(&self, name: &str, key: VARIANT) -> Result<Obj> {
            Ok(Obj(IDispatch::try_from(&self.invoke(name, DISPATCH_PROPERTYGET, &[key])?)?))
        }
        fn number(&self, name: &str) -> Result<f64> {
            Ok(f64::try_from(&self.invoke(name, DISPATCH_PROPERTYGET, &[])?)?)
        }
        fn text(&self, name: &str) -> Result<String> {
            Ok(BSTR::try_from(&self.invoke(name, DISPATCH_PROPERTYGET, &[])?)?.display().to_string())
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
        let name = wb.text("Name")?.replace('\'', "''");
        app.call("Run", &[s(format!("'{name}'!{macro_name}"))])?;
        Ok(())
    }

    type OnWindow = unsafe extern "system" fn(isize, isize) -> i32;
    #[link(name = "user32")]
    unsafe extern "system" {
        fn GetWindowThreadProcessId(hwnd: isize, pid: *mut u32) -> u32;
        fn EnumWindows(f: OnWindow, data: isize) -> i32;
        fn EnumChildWindows(parent: isize, f: OnWindow, data: isize) -> i32;
        fn IsWindowVisible(hwnd: isize) -> i32;
        fn GetClassNameW(hwnd: isize, buf: *mut u16, len: i32) -> i32;
        fn SendMessageTimeoutW(hwnd: isize, msg: u32, w: usize, l: isize, flags: u32, ms: u32, out: *mut usize) -> isize;
    }

    fn class_of(hwnd: isize) -> String {
        let mut buf = [0u16; 64];
        let n = unsafe { GetClassNameW(hwnd, buf.as_mut_ptr(), buf.len() as i32) };
        String::from_utf16_lossy(&buf[..n.max(0) as usize])
    }

    fn text_of(hwnd: isize) -> String {
        const WM_GETTEXT: u32 = 13;
        const SMTO_ABORTIFHUNG: u32 = 2;
        let (mut buf, mut n) = ([0u16; 1024], 0usize);
        unsafe { SendMessageTimeoutW(hwnd, WM_GETTEXT, buf.len(), buf.as_mut_ptr() as isize, SMTO_ABORTIFHUNG, 200, &mut n) };
        String::from_utf16_lossy(&buf[..n.min(buf.len())])
    }

    /// 프로그램이 띄워 놓고 답을 기다리는 대화상자: (제목, 내용)
    fn open_dialog(pid: u32) -> Option<(String, String)> {
        unsafe extern "system" fn top(hwnd: isize, data: isize) -> i32 {
            let found = unsafe { &mut *(data as *mut (u32, isize)) };
            let mut pid = 0;
            unsafe { GetWindowThreadProcessId(hwnd, &mut pid) };
            if pid == found.0 && unsafe { IsWindowVisible(hwnd) } != 0 && class_of(hwnd) == "#32770" {
                found.1 = hwnd;
            }
            (found.1 == 0) as i32
        }
        unsafe extern "system" fn child(hwnd: isize, data: isize) -> i32 {
            if class_of(hwnd) == "Static" {
                let all = unsafe { &mut *(data as *mut String) };
                all.push_str(&text_of(hwnd));
                all.push(' ');
            }
            1
        }
        let (mut found, mut text) = ((pid, 0isize), String::new());
        unsafe {
            EnumWindows(top, &mut found as *mut _ as isize);
            if found.1 == 0 {
                return None;
            }
            EnumChildWindows(found.1, child, &mut text as *mut _ as isize);
        }
        Some((text_of(found.1), text.split_whitespace().collect::<Vec<_>>().join(" ")))
    }

    /// 이 프로그램이 띄운 Excel. 제한 시간이 지나거나 일이 끝나고도 남아 있으면 끝낸다.
    struct Process(HANDLE, u32);
    unsafe impl Send for Process {}
    unsafe impl Sync for Process {}

    impl Process {
        fn of(app: &Obj) -> Result<Self> {
            let hwnd = i32::try_from(&app.invoke("Hwnd", DISPATCH_PROPERTYGET, &[])?)?;
            let mut pid = 0;
            unsafe {
                GetWindowThreadProcessId(hwnd as isize, &mut pid);
                let h = OpenProcess(PROCESS_TERMINATE | PROCESS_SYNCHRONIZE, false, pid);
                Ok(Process(h.context("실행한 Excel을 확인할 수 없습니다")?, pid))
            }
        }
        fn ended(&self, wait_ms: u32) -> bool {
            unsafe { WaitForSingleObject(self.0, wait_ms) == WAIT_OBJECT_0 }
        }
        fn kill(&self) {
            let _ = unsafe { TerminateProcess(self.0, 1) };
        }
    }
    impl Drop for Process {
        fn drop(&mut self) {
            let _ = unsafe { CloseHandle(self.0) };
        }
    }

    /// 보이지 않는 Excel을 띄워 일을 시키고 반드시 끝낸다.
    fn with_excel(limit: Limit, work: impl FnOnce(&Obj) -> Result<()>) -> Result<()> {
        let _com = Com::init()?;
        let app = start()?;
        let process = match Process::of(&app) {
            Ok(p) => p,
            Err(e) => {
                let _ = app.call("Quit", &[]);
                return Err(e);
            }
        };
        let (done, finished) = std::sync::mpsc::channel::<()>();
        let (r, stopped) = std::thread::scope(|scope| {
            // 끝나지 않는 반복이나 예상하지 못한 창 때문에 멈추면 Excel을 끝내 호출을 풀어 준다.
            let (process, limit) = (&process, &limit);
            let watch = scope.spawn(move || {
                let end = Instant::now() + limit.timeout;
                let mut before = None;
                while finished.recv_timeout(Duration::from_millis(200)) == Err(RecvTimeoutError::Timeout) {
                    let window = open_dialog(process.1);
                    let why = match &window {
                        _ if limit.cancelled() => "실행을 취소했습니다".into(),
                        _ if Instant::now() >= end => {
                            format!("{}초 안에 끝나지 않아 멈췄습니다. 끝나지 않는 반복이 있는지 확인하세요", limit.timeout.as_secs())
                        }
                        // 화면이 없어 답할 사람도 없으므로, 창이 잠깐 스친 것이 아니면 멈춘 것이다.
                        Some((title, text)) if window == before => {
                            let what = if title.contains("Visual Basic") { "직접 작성한 코드에 오류가 있습니다" } else { "매크로가 창을 띄워 멈췄습니다" };
                            format!("{what}: {}", if text.is_empty() { title } else { text })
                        }
                        _ => {
                            before = window;
                            continue;
                        }
                    };
                    process.kill();
                    return Some(why);
                }
                None
            });
            let ready = app
                // 원본에 든 이벤트 매크로(Workbook_Open 등)는 실행하지 않는다.
                .put("EnableEvents", VARIANT::from(false))
                .and_then(|_| app.put("DisplayAlerts", VARIANT::from(false)));
            let r = ready.and_then(|_| work(&app));
            drop(done);
            (r, watch.join().unwrap_or(None))
        });
        if stopped.is_none() {
            let _ = app.call("Quit", &[]);
        }
        drop(app);
        if !process.ended(5000) {
            process.kill();
            process.ended(5000);
        }
        match stopped {
            Some(why) => Err(anyhow!(why)),
            None => r,
        }
    }

    fn open_book(app: &Obj, file: &Path, read_only: bool) -> Result<Obj> {
        let args = [s(full(file)?), VARIANT::from(0i32), VARIANT::from(read_only)];
        Ok(Obj(IDispatch::try_from(&app.get("Workbooks")?.call("Open", &args)?)?))
    }

    pub fn run_hidden(j: Hidden, limit: Limit, mut on_log: impl FnMut(usize, &str) -> Result<()>) -> Result<()> {
        with_excel(limit, |app| {
            let wb = open_book(app, j.file, false)?;
            // 도중에 꺼지더라도 Excel이 다음에 이 사본을 '복구된 파일'로 내놓지 않게 한다.
            let _ = wb.put("EnableAutoRecover", VARIANT::from(false));
            if let Some(b) = j.before {
                wb.call("SaveCopyAs", &[s(full(b)?)])?;
            }
            let name = wb.text("Name")?.replace('\'', "''");
            for (i, sub) in j.subs.iter().enumerate() {
                if let Some(n) = j.sheet {
                    let ws = wb.item("Worksheets", s(n)).with_context(|| format!("'{n}' 시트를 찾을 수 없습니다"))?;
                    ws.call("Activate", &[])?;
                }
                app.call("Run", &[s(format!("'{name}'!{sub}"))])?;
                let log = app.call("Run", &[s(format!("'{name}'!{}", j.take_log))])?;
                on_log(i, &BSTR::try_from(&log)?.display().to_string())?;
                app.put("DisplayAlerts", VARIANT::from(false))?;
            }
            app.call("Calculate", &[])?;
            let xlsm = j.result.extension().is_some_and(|e| e.eq_ignore_ascii_case("xlsm"));
            if !xlsm {
                // 매크로가 빠진 파일에 실행 단추만 남지 않게 한다.
                for i in 1..=wb.get("Worksheets")?.number("Count")? as i32 {
                    for (_, b) in buttons(&wb.item("Worksheets", VARIANT::from(i))?)? {
                        let _ = b.call("Delete", &[]);
                    }
                }
            }
            wb.call("SaveAs", &[s(full(j.result)?), VARIANT::from(if xlsm { 52i32 } else { 51 })])?;
            wb.call("Close", &[VARIANT::from(false)])?;
            Ok(())
        })
    }

    /// 단추의 이름 앞에 붙여, 다시 적용할 때 우리가 넣은 단추를 알아본다.
    const BUTTON: &str = "EXMacro ";

    /// 시트에 있는 우리 단추: (매크로, 도형)
    fn buttons(ws: &Obj) -> Result<Vec<(String, Obj)>> {
        let shapes = ws.get("Shapes")?;
        let mut list = vec![];
        for i in 1..=shapes.number("Count")? as i32 {
            let shape = Obj(IDispatch::try_from(&shapes.call("Item", &[VARIANT::from(i)])?)?);
            if let Some(id) = shape.text("Name")?.strip_prefix(BUTTON) {
                list.push((id.to_string(), shape));
            }
        }
        Ok(list)
    }

    pub fn add_buttons(file: &Path, sheet: &str, macros: &[(String, String)], limit: Limit) -> Result<String> {
        let mut place = String::new();
        with_excel(limit, |app| {
            // 단추만 넣으므로 매크로는 막는다.
            app.put("AutomationSecurity", VARIANT::from(3i32))?;
            let wb = open_book(app, file, false)?;
            let ws = match sheet {
                // 열었을 때 차트 시트가 보이면 첫 시트에 넣는다.
                "" => wb.get("ActiveSheet").and_then(|w| w.get("UsedRange").map(|_| w)).or_else(|_| wb.item("Worksheets", VARIANT::from(1i32))),
                n => wb.item("Worksheets", s(n)),
            };
            let ws = ws.with_context(|| format!("'{sheet}' 시트를 찾을 수 없습니다"))?;
            let (here, mut kept) = (ws.text("Name")?, vec![]);
            let locked = ws.invoke("ProtectDrawingObjects", DISPATCH_PROPERTYGET, &[])?;
            if bool::try_from(&locked).unwrap_or(false) {
                return Err(anyhow!("'{here}' 시트가 보호되어 있습니다"));
            }
            let book = wb.text("Name")?.replace('\'', "''");
            // 새로 넣을 자리: 앞서 넣은 단추의 오른쪽, 없으면 데이터의 오른쪽.
            // 첫 행에 나란히 두면 매크로가 데이터 행을 지워도 서로 겹치지 않는다.
            let used = ws.get("UsedRange")?;
            let count = app.get("WorksheetFunction")?.invoke("CountA", DISPATCH_METHOD, &[VARIANT::from(used.0.clone())])?;
            let empty = f64::try_from(&count)? == 0.0;
            let (mut left, mut top) = (if empty { 480.0 } else { used.number("Left")? + used.number("Width")? + 16.0 }, 6.0);
            for i in 1..=wb.get("Worksheets")?.number("Count")? as i32 {
                let sh = wb.item("Worksheets", VARIANT::from(i))?;
                let same = sh.text("Name")? == here;
                for (id, shape) in buttons(&sh)? {
                    // 없어진 매크로의 단추는 눌러도 오류만 난다.
                    if !macros.iter().any(|(_, m)| *m == id) {
                        shape.call("Delete", &[])?;
                        continue;
                    }
                    kept.push(id);
                    if same {
                        let right = shape.number("Left")? + shape.number("Width")? + 8.0;
                        if right > left {
                            (left, top) = (right, shape.number("Top")?);
                        }
                    }
                }
            }
            let shapes = ws.get("Shapes")?;
            for (name, id) in macros.iter().filter(|(_, id)| !kept.contains(id)) {
                let caption = format!("▶ {name}");
                // 한글은 영문보다 두 배쯤 넓다.
                let width: f64 = caption.chars().map(|c| if c.is_ascii() { 6.0 } else { 11.0 }).sum::<f64>() + 26.0;
                const ROUNDED: i32 = 5;
                let args = [VARIANT::from(ROUNDED), VARIANT::from(left), VARIANT::from(top), VARIANT::from(width), VARIANT::from(28.0)];
                let shape = Obj(IDispatch::try_from(&shapes.call("AddShape", &args)?)?);
                shape.put("Name", s(format!("{BUTTON}{id}")))?;
                // 문서 이름까지 적어야 같은 이름의 매크로가 든 다른 문서와 헷갈리지 않는다.
                shape.put("OnAction", s(format!("'{book}'!{id}")))?;
                // 열이 넓어지면 함께 밀려나 데이터를 가리지 않고, 행이 지워져도 찌그러지지 않는다(xlMove).
                shape.put("Placement", VARIANT::from(2i32))?;
                shape.get("DrawingObject")?.put("PrintObject", VARIANT::from(false))?;
                shape.get("Fill")?.get("ForeColor")?.put("RGB", VARIANT::from(0x3B5D0Bi32))?;
                shape.get("Line")?.put("Visible", VARIANT::from(0i32))?;
                let frame = shape.get("TextFrame2")?;
                frame.put("WordWrap", VARIANT::from(0i32))?;
                frame.put("VerticalAnchor", VARIANT::from(3i32))?;
                let text = frame.get("TextRange")?;
                text.put("Text", s(caption))?;
                text.get("ParagraphFormat")?.put("Alignment", VARIANT::from(2i32))?;
                let font = text.get("Font")?;
                font.put("Size", VARIANT::from(11.0))?;
                font.put("Bold", VARIANT::from(-1i32))?;
                font.get("Fill")?.get("ForeColor")?.put("RGB", VARIANT::from(0xFFFFFFi32))?;
                if place.is_empty() {
                    let address = shape.get("TopLeftCell")?.text("Address")?.replace('$', "");
                    place = format!("'{here}' 시트의 {address}");
                }
                left += width + 8.0;
            }
            wb.call("Save", &[])?;
            wb.call("Close", &[VARIANT::from(false)])?;
            Ok(())
        })?;
        Ok(place)
    }

    pub fn export_pages(file: &Path, only: &[String], max: usize, dir: &Path, limit: Limit) -> Result<Vec<(String, PathBuf)>> {
        let mut out = vec![];
        with_excel(limit, |app| {
            // 보기만 하므로 매크로는 막는다.
            app.put("AutomationSecurity", VARIANT::from(3i32))?;
            let wb = open_book(app, file, true)?;
            if let Some(n) = only.iter().find(|n| wb.item("Worksheets", s(n)).is_err()) {
                return Err(anyhow!("'{n}' 시트를 찾을 수 없습니다"));
            }
            for i in 1..=wb.get("Worksheets")?.number("Count")? as i32 {
                let ws = wb.item("Worksheets", VARIANT::from(i))?;
                let name = ws.text("Name")?;
                let wanted = only.is_empty() || only.iter().any(|n| n.to_lowercase() == name.to_lowercase());
                if out.len() == max || !wanted || ws.number("Visible")? != -1.0 {
                    continue;
                }
                let used = ws.get("UsedRange")?;
                let mut right = used.number("Left")? + used.number("Width")?;
                let charts = Obj(IDispatch::try_from(&ws.call("ChartObjects", &[])?)?);
                let count = charts.number("Count")? as i32;
                for k in 1..=count {
                    let c = Obj(IDispatch::try_from(&charts.call("Item", &[VARIANT::from(k)])?)?);
                    right = right.max(c.number("Left")? + c.number("Width")?);
                }
                if count == 0 && app.get("WorksheetFunction")?.invoke("CountA", DISPATCH_METHOD, &[VARIANT::from(used.0.clone())])
                    .ok().and_then(|v| f64::try_from(&v).ok()) == Some(0.0)
                {
                    continue; // 빈 시트는 인쇄할 것이 없어 실패한다.
                }
                let page = ws.get("PageSetup")?;
                page.put("Zoom", VARIANT::from(false))?;
                page.put("FitToPagesWide", VARIANT::from(1i32))?;
                page.put("FitToPagesTall", VARIANT::from(false))?;
                page.put("Orientation", VARIANT::from(if right > 520.0 { 2i32 } else { 1 }))?;
                let pdf = dir.join(format!("{i}.pdf"));
                let (yes, no, one) = (VARIANT::from(true), VARIANT::from(false), VARIANT::from(1i32));
                let args = [VARIANT::from(0i32), s(full(&pdf)?), VARIANT::from(0i32), no.clone(), yes, one.clone(), one, no];
                ws.call("ExportAsFixedFormat", &args).with_context(|| format!("'{name}' 시트를 그릴 수 없습니다"))?;
                out.push((name, pdf));
            }
            wb.call("Close", &[VARIANT::from(false)])?;
            Ok(())
        })?;
        Ok(out)
    }

    /// PDF의 첫 쪽을 PNG로 그린다. Windows에 든 PDF 기능을 쓴다.
    pub fn pdf_to_png(pdf: &[u8], width: u32) -> Result<Vec<u8>> {
        use windows::Data::Pdf::{PdfDocument, PdfPageRenderOptions};
        use windows::Storage::Streams::{DataReader, DataWriter, InMemoryRandomAccessStream};
        let draw = || -> Result<Vec<u8>> {
            unsafe { CoInitializeEx(None, COINIT_MULTITHREADED).ok()? };
            let input = InMemoryRandomAccessStream::new()?;
            let w = DataWriter::CreateDataWriter(&input)?;
            w.WriteBytes(pdf)?;
            w.StoreAsync()?.join()?;
            let page = PdfDocument::LoadFromStreamAsync(&input)?.join()?.GetPage(0)?;
            let (o, png) = (PdfPageRenderOptions::new()?, InMemoryRandomAccessStream::new()?);
            o.SetDestinationWidth(width)?;
            page.RenderWithOptionsToStreamAsync(&png, &o)?.join()?;
            let size = png.Size()? as u32;
            let r = DataReader::CreateDataReader(&png.GetInputStreamAt(0)?)?;
            r.LoadAsync(size)?.join()?;
            let mut out = vec![0; size as usize];
            r.ReadBytes(&mut out)?;
            Ok(out)
        };
        // 비동기 호출을 기다리므로 창 메시지가 필요 없는 별도 스레드에서 그린다.
        std::thread::scope(|t| t.spawn(draw).join().map_err(|_| anyhow!("그림을 만들지 못했습니다"))?)
    }
}

pub fn is_installed() -> bool {
    imp::is_installed()
}

/// .xls/.xlsb를 .xlsm으로 바꾼다.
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

/// 보이지 않는 Excel에 시킬 일
pub struct Hidden<'a> {
    pub file: &'a Path,
    /// 차례로 실행할 매크로
    pub subs: &'a [String],
    /// 매크로마다 실행 전에 열어 둘 시트
    pub sheet: Option<&'a str>,
    /// 매크로가 남긴 기록을 돌려주는 함수
    pub take_log: &'a str,
    /// 실행하기 직전의 문서를 남길 곳
    pub before: Option<&'a Path>,
    pub result: &'a Path,
}

/// 보이지 않는 Excel로 파일을 열어 매크로를 차례로 실행하고 저장한다.
/// 매크로 하나가 끝날 때마다 기록을 `on_log`에 넘기며, 오류를 돌려주면 저장하지 않고 멈춘다.
pub fn run_hidden(job: Hidden, limit: Limit, on_log: impl FnMut(usize, &str) -> Result<()>) -> Result<()> {
    imp::run_hidden(job, limit, on_log)
}

/// 매크로마다 `▶ 이름` 단추를 시트에 넣고 넣은 자리를 돌려준다. `macros`: (화면 이름, Sub 이름)
/// 앞서 넣은 단추는 사용자가 옮기거나 꾸몄을 수 있어 그대로 두고, 없어진 매크로의 단추만 지운다.
pub fn add_buttons(file: &Path, sheet: &str, macros: &[(String, String)], limit: Limit) -> Result<String> {
    imp::add_buttons(file, sheet, macros, limit)
}

/// 시트마다 첫 쪽을 PNG로 그린다: (시트 이름, 그림). 너비에 맞춰 줄이며, 파일은 바꾸지 않는다.
pub fn draw_sheets(file: &Path, only: &[String], max: usize, limit: Limit) -> Result<Vec<(String, Vec<u8>)>> {
    let dir = crate::run::TempDir::new()?;
    let pages = imp::export_pages(file, only, max, &dir.0, limit)?;
    pages.into_iter().map(|(n, p)| Ok((n, imp::pdf_to_png(&std::fs::read(p)?, 1200)?))).collect()
}
