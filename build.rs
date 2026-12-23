//! Windows 실행 파일에 아이콘과 버전 정보를 넣는다.

fn main() {
    println!("cargo:rerun-if-changed=assets/exmacro.ico");
    println!("cargo:rerun-if-changed=build.rs");
    #[cfg(windows)]
    if std::env::var("CARGO_CFG_TARGET_OS").as_deref() == Ok("windows") {
        let mut r = winresource::WindowsResource::new();
        r.set_icon("assets/exmacro.ico")
            .set_language(0x0412)
            .set("ProductName", "EXMacro")
            .set("FileDescription", "EXMacro - 엑셀·구글시트 매크로 저작도구");
        r.compile().expect("아이콘과 버전 정보를 넣지 못했습니다");
    }
}
