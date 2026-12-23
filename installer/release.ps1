<#
.SYNOPSIS
  배포: Cargo.toml의 버전으로 빌드하고 GitHub 릴리스를 만든다. 이미 설치한 사용자의 앱이 이 릴리스를 보고 업데이트한다.
.DESCRIPTION
  준비: Cargo.toml의 version을 올리고, CHANGELOG.md에 그 버전의 항목을 적고, 커밋해서 push한다.
.EXAMPLE
  pwsh installer/release.ps1 -DryRun    # 올리지 않고 점검과 빌드만
  pwsh installer/release.ps1
.PARAMETER Repo
  소스와 다른 공개 저장소에서 배포할 때 지정한다. 앱도 그 저장소에서 새 버전을 찾는다.
#>
param([string]$Repo, [string]$Iscc, [switch]$DryRun)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$cargo = Get-Content "$root\Cargo.toml" -Raw
$version = [regex]::Match($cargo, '(?m)^version = "(.+)"').Groups[1].Value
$source = [regex]::Match($cargo, '(?m)^repository = "https://github.com/(.+)"').Groups[1].Value
if (-not $Repo) { $Repo = $source }
$tag = "v$version"

function Stop-Release([string]$Why) {
    if ($DryRun) { Write-Warning $Why } else { throw $Why }
}
function Invoke-Git { $r = git -C $root @args; if ($LASTEXITCODE) { throw "git $args 실패" }; $r }

# 한 번 올린 버전은 사용자 앱이 바로 내려받으므로, 올리기 전에 모두 확인한다.
if (Invoke-Git status --porcelain) { Stop-Release '커밋하지 않은 변경이 있습니다.' }
Invoke-Git fetch --quiet origin
$head = Invoke-Git rev-parse HEAD
if (-not (Invoke-Git branch -r --contains $head)) { Stop-Release '현재 커밋을 GitHub에 push하지 않았습니다.' }
$info = gh repo view $Repo --json visibility | ConvertFrom-Json
if ($LASTEXITCODE) { throw "저장소를 볼 수 없습니다: $Repo (gh auth login)" }
if ($info.visibility -ne 'PUBLIC') {
    Stop-Release "$Repo 저장소가 비공개라서 사용자가 내려받거나 업데이트할 수 없습니다. 저장소를 공개하거나 -Repo로 공개 저장소를 지정하세요."
}
$tags = @(gh release list --repo $Repo --limit 100 --json tagName --jq '.[].tagName')
if ($LASTEXITCODE) { throw '릴리스 목록을 읽을 수 없습니다' }
if ($tags -contains $tag) { throw "$tag 릴리스가 이미 있습니다. Cargo.toml의 version을 올리세요." }
$newer = $tags | Where-Object { $_ -match '^v\d+\.\d+\.\d+$' -and [version]$_.Substring(1) -gt [version]$version }
if ($newer) { throw "더 높은 버전이 이미 있습니다: $($newer -join ', ')" }

cargo test --quiet --manifest-path "$root\Cargo.toml"
if ($LASTEXITCODE) { throw '테스트를 통과하지 못했습니다' }

$before = $env:EXMACRO_UPDATE_URL
try {
    $env:EXMACRO_UPDATE_URL = if ($Repo -ne $source) { "https://github.com/$Repo/releases" } else { $null }
    & "$PSScriptRoot\build.ps1" -Iscc $Iscc
} finally { $env:EXMACRO_UPDATE_URL = $before }

$dist = "$root\dist"
$files = @("$dist\EXMacro-setup.exe", "$dist\latest.json", "$dist\SHA256SUMS.txt") + (Get-ChildItem "$dist\EXMacro-$version*").FullName
$notes = (Get-Content "$dist\latest.json" -Raw | ConvertFrom-Json).notes | ForEach-Object { "- $_" }
if ($DryRun) {
    Write-Host "점검 끝. 올릴 곳: $Repo $tag"
    $files | ForEach-Object { Write-Host "  $(Split-Path $_ -Leaf)" }
    return
}
$notesFile = New-TemporaryFile
try {
    $notes | Set-Content $notesFile
    # 다른 저장소에는 이 커밋이 없으므로 기본 브랜치에 태그를 단다.
    $target = if ($Repo -eq $source) { @('--target', $head) } else { @() }
    # 파일을 모두 올린 뒤에 공개되므로, 중간에 실패해도 사용자 앱은 이전 버전을 본다.
    gh release create $tag @files --repo $Repo --title "EXMacro $version" --notes-file $notesFile @target
    if ($LASTEXITCODE) { throw '릴리스를 만들지 못했습니다' }
    Write-Host "설치 링크(항상 최신 버전): https://github.com/$Repo/releases/latest/download/EXMacro-setup.exe"
} finally { Remove-Item $notesFile }
