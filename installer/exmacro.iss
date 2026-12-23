; EXMacro 설치 프로그램. installer/build.ps1이 버전과 경로를 넘겨 빌드한다.
#ifndef AppVersion
  #error build.ps1로 빌드하세요
#endif

[Setup]
AppId={{6F0B6C0E-3B57-4C1B-9E5E-2D1A7C8E4F90}
AppName=EXMacro
AppVersion={#AppVersion}
AppVerName=EXMacro {#AppVersion}
AppPublisher=O-DG
AppPublisherURL=https://github.com/O-DG/EXMacro_GUI
VersionInfoVersion={#AppVersion}
; 관리자 권한 없이 현재 사용자에게만 설치한다.
PrivilegesRequired=lowest
DefaultDirName={autopf}\EXMacro
DisableProgramGroupPage=yes
DisableDirPage=auto
MinVersion=10.0
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
ChangesAssociations=yes
; 실행 중인 앱은 닫지 않고 아래 [Code]에서 옛 파일의 이름을 바꿔 비켜 준다.
CloseApplications=no
SetupMutex=EXMacroSetup
SetupIconFile=..\assets\exmacro.ico
UninstallDisplayIcon={app}\exmacro.exe
OutputDir={#OutDir}
; 최신 버전 내려받기 링크가 바뀌지 않도록 이름에 버전을 넣지 않는다.
OutputBaseFilename=EXMacro-setup
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern

[Languages]
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[CustomMessages]
korean.Associate=.exmacro 파일을 EXMacro로 열기
english.Associate=Open .exmacro files with EXMacro
korean.FileType=EXMacro 매크로
english.FileType=EXMacro macro
korean.InUse=exmacro.exe를 바꿀 수 없습니다. EXMacro를 닫고 다시 시도하세요.
english.InUse=Cannot replace exmacro.exe. Close EXMacro and try again.

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"
Name: "associate"; Description: "{cm:Associate}"

[Files]
Source: "{#Exe}"; DestDir: "{app}"; DestName: "exmacro.exe"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\EXMacro"; Filename: "{app}\exmacro.exe"
Name: "{autodesktop}\EXMacro"; Filename: "{app}\exmacro.exe"; Tasks: desktopicon

[Registry]
; 제거할 때는 아래에서 위로 지우므로 바깥 키를 먼저 적는다.
Root: HKA; Subkey: "Software\Classes\.exmacro"; Flags: uninsdeletekeyifempty; Tasks: associate
Root: HKA; Subkey: "Software\Classes\.exmacro\OpenWithProgids"; ValueType: string; ValueName: "EXMacro.File"; ValueData: ""; Flags: uninsdeletevalue uninsdeletekeyifempty; Tasks: associate
Root: HKA; Subkey: "Software\Classes\EXMacro.File"; ValueType: string; ValueName: ""; ValueData: "{cm:FileType}"; Flags: uninsdeletekey; Tasks: associate
Root: HKA; Subkey: "Software\Classes\EXMacro.File\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\exmacro.exe,0"; Tasks: associate
Root: HKA; Subkey: "Software\Classes\EXMacro.File\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\exmacro.exe"" ""%1"""; Tasks: associate

[Run]
Filename: "{app}\exmacro.exe"; Description: "{cm:LaunchProgram,EXMacro}"; Flags: nowait postinstall skipifsilent
; 앱의 자동 업데이트(src/update.rs)가 /relaunch=1 /open=파일 을 넘긴다.
Filename: "{app}\exmacro.exe"; Parameters: "--updated{code:OpenArg}"; Flags: nowait; Check: IsUpdate

[UninstallDelete]
Type: files; Name: "{app}\exmacro.old-*.exe"
Type: filesandordirs; Name: "{localappdata}\EXMacro\update"
Type: dirifempty; Name: "{localappdata}\EXMacro"
; 화면 테마 설정. 사용자가 만든 매크로 파일은 지우지 않는다.
Type: files; Name: "{userappdata}\EXMacro\settings.json"
Type: dirifempty; Name: "{userappdata}\EXMacro"

[Code]
var
  OldExe: String;

function IsUpdate: Boolean;
begin
  Result := ExpandConstant('{param:relaunch|0}') = '1';
end;

function OpenArg(Param: String): String;
begin
  Result := ExpandConstant('{param:open|}');
  if Result <> '' then
    Result := ' "' + Result + '"';
end;

{ 실행 중인 exe(열린 창, AI 앱이 띄운 MCP 서버)는 덮어쓸 수 없지만 이름은 바꿀 수 있다.
  남은 옛 파일은 앱이 다음에 켜질 때 지운다. 이름 규칙은 src/update.rs의 remove_old와 같다. }
function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  Exe: String;
begin
  Exe := ExpandConstant('{app}\exmacro.exe');
  if FileExists(Exe) then
  begin
    OldExe := ExpandConstant('{app}\exmacro.old-') + GetMD5OfString(GetDateTimeString('yyyymmddhhnnss', '-', ':')) + '.exe';
    if not RenameFile(Exe, OldExe) then
    begin
      OldExe := '';
      Result := CustomMessage('InUse');
    end;
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if (CurStep = ssPostInstall) and (OldExe <> '') then
    DeleteFile(OldExe);
end;

{ 설치를 마치지 못했으면 옛 파일을 되돌린다. }
procedure DeinitializeSetup;
begin
  if (OldExe <> '') and FileExists(OldExe) and not FileExists(ExpandConstant('{app}\exmacro.exe')) then
    RenameFile(OldExe, ExpandConstant('{app}\exmacro.exe'));
end;
