# EXMacro

엑셀 매크로를 코드 없이 **블록을 쌓아** 만드는 Windows 데스크톱 저작도구입니다. 하나의 매크로에서 **Excel VBA**와 **구글시트 Apps Script(JavaScript)** 코드를 함께 만들고, 파일에 바로 적용합니다. Rust로 만들었습니다.

![화면](docs/screenshot.png)

## 할 수 있는 일

- **블록 37종**: 값·수식, 서식, 정렬·중복 제거·필터·집계·차트, 시트 합치기/나누기, 반복·조건, 변수·계산, 메시지·입력, PDF 저장, 직접 작성한 코드
- **기본 템플릿 10종**과 연습용 샘플 파일
- **엑셀 파일 연결**: 시트와 열 제목을 읽어 와 목록에서 고르고, 표에서 끌어 범위를 넣습니다.
- **실시간 검사**: 잘못된 범위, 없는 시트, 정의하지 않은 변수 등을 실행 전에 알려 줍니다.
- **저장·내보내기**: `.exmacro`(편집용), `.bas`, `.gs`/`.js`, `.xlsm`
- 끌어서 순서 바꾸기, 되돌리기, 단축키(앱의 `?` 참고)

## 실행

```powershell
cargo run --release                          # 앱 실행
cargo run --release -- 매크로.exmacro 대상.xlsx   # 파일을 함께 열기
```

빌드 결과는 `target/release/exmacro.exe` 하나로 실행됩니다.

## 엑셀에 적용

`엑셀에 적용`에서 파일을 고르면 매크로를 넣은 `.xlsm`을 만듭니다.

- `vbaProject.bin`을 직접 만들어 넣으므로 **Excel이 없어도 되고, 'VBA 프로젝트 접근 신뢰' 보안 설정을 켤 필요도 없습니다.**
- `.xlsx` 원본은 그대로 두고, 이미 있는 파일을 바꿀 때는 `이름.bak-날짜.xlsm`으로 백업합니다.
- 기존 VBA가 있으면 그대로 두고 `EXMacro` 모듈만 추가하거나 바꿉니다.
- `.xls`, `.xlsb`, `.csv`는 설치된 Excel로 `.xlsm`으로 바꾼 뒤 적용합니다.
- `▶ 열고 실행`은 Excel을 열어 매크로를 바로 실행합니다.

적용할 수 없는 파일: 열기 암호가 있는 문서, VBA 프로젝트에 암호가 걸린 문서.

## 구글시트에 적용

구글은 외부 프로그램이 시트에 스크립트를 넣을 때 계정 로그인을 요구합니다. 그래서 두 가지 방법을 제공합니다.

1. **자동 적용**: Google의 공식 도구 [clasp](https://github.com/google/clasp)을 사용합니다. Node.js 20 이상이 필요하고, 처음 한 번 로그인과 [Apps Script API 사용 설정](https://script.google.com/home/usersettings)을 해야 합니다. 이후에는 단추 한 번으로 갱신되며 스크립트의 다른 파일은 건드리지 않습니다.
2. **직접 붙여 넣기**: 코드를 복사하고 시트를 열어 줍니다. 설치할 것이 없습니다.

적용 후 시트를 새로 고치면 위쪽에 매크로 메뉴가 생깁니다.

## 기본 템플릿

[`templates/`](templates)에 `.exmacro`, `.bas`, `.gs`, 샘플 데이터가 든 `.xlsm`이 있습니다.

| 번호 | 이름 | 하는 일 |
|---|---|---|
| 01 | 표 서식 꾸미기 | 제목 행 강조, 테두리, 열 너비 |
| 02 | 중복 행 제거 | 기준 열이 같은 행을 지우고 건수 알림 |
| 03 | 데이터 정리 | 빈 행·공백 제거, 글자를 숫자로 |
| 04 | 시트 합치기 | 모든 시트를 '통합' 시트로 |
| 05 | 지점별 시트 나누기 | 열 값마다 시트 생성 |
| 06 | 재고 부족 알림 | 두 열을 비교해 표시하고 건수 알림 |
| 07 | 품목별 집계와 차트 | 합계표, 정렬, 차트 |
| 08 | 금액 계산과 합계 | 수식 채우기, 총합계, 큰 금액 강조 |
| 09 | 월별 시트 만들기 | 양식 시트 복사와 날짜 입력 |
| 10 | PDF로 저장 | 정렬 후 날짜를 붙여 저장 |

## 범위와 치환 문법

| 쓰는 법 | 뜻 |
|---|---|
| `A1`, `A1:D10` | 고정 범위 |
| `A2:D` | 2행부터 마지막 데이터 행까지 |
| `*` | 전체 데이터 |
| `{변수}`, `{오늘}`, `{지금}` | 글자나 주소 안에 값 넣기 |
| `{행}`, `{열:B}` | '각 행마다 반복' 안에서 현재 행 번호, 현재 행의 B열 값 |

## 명령줄 도구

```powershell
exmacro-cli templates
exmacro-cli export 매크로.exmacro 결과.bas
exmacro-cli apply 매크로.exmacro 대상.xlsx
```

## 구조와 테스트

| 위치 | 내용 |
|---|---|
| `src/model.rs`, `src/validate.rs` | 블록 모델과 검사 |
| `src/codegen/` | VBA, Apps Script 생성기 |
| `src/vba/`, `src/xlsx.rs` | `vbaProject.bin`(MS-OVBA) 읽기/쓰기, 엑셀 파일 삽입 |
| `src/gsheet.rs`, `src/excel.rs` | clasp 연동, Excel COM |
| `src/app/` | 화면(egui) |

```powershell
cargo test                        # 단위, 화면 조작, 구글 업로드 흐름(clasp 대역)
pwsh tests/e2e/run.ps1 -Out kit   # 실제 Excel과 Apps Script 모의 환경의 결과 비교
pwsh tests/e2e/formats.ps1 -Cli target\debug\exmacro-cli.exe -Kit kit   # 파일 형식별 적용
```

Apps Script 쪽 결과는 모의 환경으로 확인합니다. 실제 구글 서버에서의 실행은 자동 테스트에 포함되지 않습니다.
