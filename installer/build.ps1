<#
.SYNOPSIS
  배포 파일을 dist 폴더에 만든다: 단일 실행 파일, 설치 프로그램, Claude 데스크톱 확장(.mcpb), 체크섬, 자동 업데이트 정보(latest.json)
.EXAMPLE
  pwsh installer/build.ps1
  pwsh installer/build.ps1 -Iscc C:\tools\inno\ISCC.exe -SkipBuild
.EXAMPLE
  pwsh installer/build.ps1 -Out C:\시험    # dist에 있는 파일은 그대로 두고 다른 폴더에 만들어 본다
#>
param([string]$Iscc, [switch]$SkipBuild, [string]$Out)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$dist = if ($Out) { $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Out) } else { Join-Path $root 'dist' }

if (-not $Iscc) {
    $Iscc = @((Get-Command iscc -ErrorAction Ignore).Source, "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
        "$env:ProgramFiles\Inno Setup 6\ISCC.exe", "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe") |
        Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
}
if (-not $Iscc) { throw 'Inno Setup 6이 필요합니다: winget install JRSoftware.InnoSetup' }

if (-not $SkipBuild) {
    # 배포 파일에 이 PC의 사용자 이름과 폴더가 남지 않게 한다. 환경 변수가 .cargo/config.toml의 rustflags를 대신하므로 crt-static도 적는다.
    $cargoHome = if ($env:CARGO_HOME) { $env:CARGO_HOME } else { "$HOME\.cargo" }
    $before = $env:CARGO_ENCODED_RUSTFLAGS
    $env:CARGO_ENCODED_RUSTFLAGS = @('-C', 'target-feature=+crt-static', "--remap-path-prefix=$cargoHome=cargo", "--remap-path-prefix=$root=exmacro",
        "--remap-path-prefix=$HOME=home") -join [char]0x1f
    try { cargo build --release --bin exmacro --manifest-path "$root\Cargo.toml" } finally { $env:CARGO_ENCODED_RUSTFLAGS = $before }
    if ($LASTEXITCODE) { throw '빌드하지 못했습니다' }
}
$exe = "$root\target\release\exmacro.exe"
$raw = [Text.Encoding]::Latin1.GetString([IO.File]::ReadAllBytes($exe))
if ($raw.Contains($HOME, 'OrdinalIgnoreCase')) { throw '실행 파일에 사용자 폴더 경로가 들어 있습니다. -SkipBuild 없이 다시 빌드하세요.' }
$version = (Get-Item $exe).VersionInfo.ProductVersion
$cargo = (Select-String -Path "$root\Cargo.toml" -Pattern '^version = "(.+)"').Matches[0].Groups[1].Value
if ($version -ne $cargo) { throw "실행 파일($version)과 Cargo.toml($cargo)의 버전이 다릅니다. 다시 빌드하세요." }

# CHANGELOG.md에서 이 버전의 항목을 앱의 업데이트 안내로 쓴다.
$section = [regex]::Match((Get-Content "$root\CHANGELOG.md" -Raw), "(?ms)^## $([regex]::Escape($version))\r?`$(.*?)(?=^## |\z)").Groups[1].Value
$notes = @([regex]::Matches($section, '(?m)^- (.+?)\r?$') | ForEach-Object { $_.Groups[1].Value })
if (-not $notes) { throw "CHANGELOG.md에 $version 버전의 항목이 없습니다" }

$null = New-Item -ItemType Directory -Force $dist
# 같은 버전의 이전 결과만 바꾼다.
Remove-Item "$dist\EXMacro-$version*" -Force
Copy-Item $exe "$dist\EXMacro-$version.exe"

& $Iscc /Qp "/DAppVersion=$version" "/DOutDir=$dist" "/DExe=$exe" "$PSScriptRoot\exmacro.iss"
if ($LASTEXITCODE) { throw '설치 프로그램을 만들지 못했습니다' }

# Claude 데스크톱 확장: manifest.json과 실행 파일을 묶은 zip
$tmp = Join-Path ([IO.Path]::GetTempPath()) "exmacro-mcpb-$PID"
$null = New-Item -ItemType Directory -Force "$tmp\server"
try {
    $m = Get-Content "$PSScriptRoot\mcpb-manifest.json" -Raw | ConvertFrom-Json
    $m.version = $version
    $m | ConvertTo-Json -Depth 10 | Set-Content "$tmp\manifest.json"
    Copy-Item $exe "$tmp\server\exmacro.exe"
    Compress-Archive "$tmp\*" "$tmp.zip" -Force
    Move-Item "$tmp.zip" "$dist\EXMacro-$version.mcpb" -Force
} finally { Remove-Item $tmp -Recurse -Force }

# 앱이 새 버전을 찾을 때 읽는 파일. src/update.rs의 Release와 같은 모양이다.
$asset = { param($name) @{ name = $name; size = (Get-Item "$dist\$name").Length; sha256 = (Get-FileHash "$dist\$name").Hash.ToLower() } }
[ordered]@{ version = $version; notes = $notes; setup = & $asset "EXMacro-setup.exe"; portable = & $asset "EXMacro-$version.exe" } |
    ConvertTo-Json | Set-Content "$dist\latest.json"

# sha256sum -c로도 확인할 수 있게 줄은 LF로 나눈다.
$sums = Get-ChildItem "$dist\EXMacro-setup.exe", "$dist\EXMacro-$version*" | ForEach-Object { "$((Get-FileHash $_).Hash.ToLower())  $($_.Name)`n" }
Set-Content "$dist\SHA256SUMS.txt" (-join $sums) -NoNewline
Get-ChildItem $dist | Format-Table Name, @{ n = 'MB'; e = { [math]::Round($_.Length / 1MB, 1) } } -AutoSize
