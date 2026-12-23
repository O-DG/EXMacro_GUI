# EXMacro

엑셀 매크로를 코드 없이 **블록을 쌓아** 만드는 Windows 데스크톱 저작도구입니다. 하나의 매크로에서 **Excel VBA**와 **구글시트 Apps Script(JavaScript)** 코드를 함께 만들고, 파일에 바로 적용합니다. Rust로 만들었습니다.

| 화이트 테마 | 블랙 테마 |
|---|---|
| ![화이트 테마](docs/screenshot.png) | ![블랙 테마](docs/screenshot-dark.png) |

## 할 수 있는 일

- **블록 37종**: 값·수식, 서식, 정렬·중복 제거·필터·집계·차트, 시트 합치기/나누기, 반복·조건, 변수·계산, 메시지·입력, PDF 저장, 직접 작성한 코드
- **기본 템플릿 15종**과 연습용 샘플 파일
- **엑셀 파일 연결**: 시트와 열 제목을 읽어 와 목록에서 고르고, 표에서 끌어 범위를 넣습니다.
- **실시간 검사**: 잘못된 범위, 없는 시트, 정의하지 않은 변수 등을 실행 전에 알려 줍니다.
- **저장·내보내기**: `.exmacro`(편집용), `.bas`, `.gs`/`.js`, `.xlsm`
- **화이트/블랙 테마**: 오른쪽 위 전환 버튼으로 바꾸며, 고른 테마는 다음 실행 때도 유지됩니다. 고르기 전에는 Windows의 앱 모드를 따릅니다.
- 끌어서 순서 바꾸기, 오른쪽 클릭 메뉴, 되돌리기, 단축키(앱의 `?` 참고)

## 설치

[릴리스 페이지](https://github.com/O-DG/EXMacro_GUI/releases/latest)에서 하나를 받으세요. Windows 10/11 64비트용이고 관리자 권한이 필요 없습니다.

| 파일 | 용도 |
|---|---|
| [`EXMacro-setup.exe`](https://github.com/O-DG/EXMacro_GUI/releases/latest/download/EXMacro-setup.exe) | 설치 프로그램(이 링크는 항상 최신 버전). 시작 메뉴와 바탕 화면 바로 가기, `.exmacro` 파일 연결, 제거 기능 포함 |
| `EXMacro-버전.exe` | 설치 없이 바로 실행하는 단일 파일 |
| `EXMacro-버전.mcpb` | Claude 데스크톱 확장. 두 번 눌러 설치 |

코드 서명을 하지 않아 처음 실행할 때 Windows SmartScreen 경고가 나올 수 있습니다. 직접 빌드했거나 받은 곳을 믿을 수 있을 때만 '추가 정보 > 실행'을 누르세요. `SHA256SUMS.txt`로 파일이 바뀌지 않았는지 확인할 수 있습니다.

### 자동 업데이트

앱을 켤 때 새 버전이 있는지 확인하고, 있으면 오른쪽 위에 내려받기 단추를 보여 줍니다. 단추를 누르면 바뀐 점을 보고 업데이트할 수 있습니다. 끝나면 열어 둔 파일과 함께 앱이 다시 켜집니다.

- 저장하지 않은 내용이 있으면 먼저 묻습니다. 누르기 전에는 아무것도 설치하지 않습니다.
- 내려받은 파일의 크기와 SHA-256이 릴리스 정보와 다르면 설치하지 않습니다.
- 확인할 때는 GitHub의 `latest.json`만 읽으며, 사용자나 매크로 정보는 보내지 않습니다. `? > 업데이트 확인`에서 끌 수 있습니다.
- Claude 확장(`.mcpb`)은 스스로 바꾸지 않으므로 새 파일을 받아 설치하세요.

### 소스에서 실행하고 배포 파일 만들기

```powershell
cargo run --release                               # 앱 실행
cargo run --release -- 매크로.exmacro 대상.xlsx     # 파일을 함께 열기
winget install JRSoftware.InnoSetup               # 설치 프로그램을 만들 때 한 번만
pwsh installer/build.ps1                          # dist 폴더에 배포 파일 만들기
```

### 새 버전 배포하기

1. `Cargo.toml`의 `version`을 올리고 `CHANGELOG.md`에 그 버전의 항목을 적습니다.
2. 커밋하고 push합니다.
3. 아래를 실행합니다. 점검, 테스트, 빌드를 거쳐 GitHub 릴리스를 만들고, 사용자 앱은 다음에 켤 때 새 버전을 알립니다.

```powershell
pwsh installer/release.ps1 -DryRun                # 올리지 않고 점검과 빌드만
pwsh installer/release.ps1                        # 배포
pwsh installer/release.ps1 -Repo 계정/공개저장소     # 소스와 다른 공개 저장소에 배포
```

**배포하는 저장소는 공개여야 합니다.** 비공개 저장소의 릴리스는 사용자가 내려받을 수 없어 업데이트도 동작하지 않으므로, 스크립트가 배포를 멈춥니다. GitHub CLI 로그인(`gh auth login`)이 필요합니다.

## AI 연결 (MCP)

Claude 같은 AI 앱에 연결하면 "재고가 부족한 행을 표시하는 매크로를 이 파일에 넣어 줘"처럼 부탁할 수 있습니다. `exmacro.exe --mcp`가 MCP 서버(stdio)로 동작하며, 앱의 `? > AI 연결 (MCP)`에서 경로가 채워진 설정을 복사할 수 있습니다.

- **Claude 데스크톱**: `.mcpb` 파일을 두 번 눌러 설치하거나, 설정 파일에 아래 내용을 넣습니다.
- **Claude Code**: `claude mcp add --scope user exmacro -- "C:\경로\exmacro.exe" --mcp`

```json
{ "mcpServers": { "exmacro": { "command": "C:\\경로\\exmacro.exe", "args": ["--mcp"] } } }
```

| 도구 | 하는 일 |
|---|---|
| `list_templates`, `get_template` | 기본 매크로 목록과 내용 |
| `get_block_reference` | 블록과 문법 설명서 |
| `inspect_workbook` | 엑셀 파일의 시트와 앞부분 데이터 읽기 |
| `validate_macro`, `generate_code` | 검사, VBA/Apps Script 코드 만들기 |
| `save_project`, `apply_to_excel` | 파일로 저장, 엑셀 파일에 넣기 |
| `open_in_editor` | EXMacro 앱에서 열어 확인 |

매크로 실행과 구글시트 올리기는 일부러 도구로 제공하지 않습니다. AI가 읽은 문서에 숨은 지시가 있더라도 코드가 저절로 실행되지 않게 하기 위해서입니다. 있던 파일은 허락(`overwrite`) 없이 덮어쓰지 않습니다. `inspect_workbook`으로 읽은 내용은 연결한 AI 앱에 전달됩니다.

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
| 11 | 다른 표에서 값 찾아 채우기 | VLOOKUP으로 상품명·단가를 채우고 없는 코드 표시. 글자/숫자가 섞인 코드도 찾음 |
| 12 | 두 명단 대조 | 두 시트를 비교해 신규·변경·빠짐을 색으로 표시 |
| 13 | 병합 풀고 빈칸 채우기 | 병합된 보고서 표를 정렬·집계할 수 있는 표로 |
| 14 | 월별 집계표 만들기 | 부서별 1~12월 합계표(SUMIFS) |
| 15 | 명단으로 명세서 여러 장 만들기 | 사람마다 양식을 복사해 값 채우기, 선택하면 PDF 저장 |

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
| `src/mcp.rs` | MCP 서버 |
| `src/update.rs` | 자동 업데이트 |
| `installer/` | 설치 프로그램과 배포 스크립트 |

```powershell
cargo test                        # 단위, 화면 조작, 구글 업로드 흐름(clasp 대역)
node tests/mcp_client.mjs target\release\exmacro.exe <sdk 폴더>   # 공식 MCP 클라이언트로 접속
pwsh tests/e2e/run.ps1 -Out kit   # 실제 Excel과 Apps Script 모의 환경의 결과 비교
pwsh tests/e2e/formats.ps1 -Cli target\debug\exmacro-cli.exe -Kit kit   # 파일 형식별 적용
```

Apps Script 쪽 결과는 모의 환경으로 확인합니다. 실제 구글 서버에서의 실행은 자동 테스트에 포함되지 않습니다.
