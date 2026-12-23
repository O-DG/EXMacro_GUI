# 종단 테스트: 템플릿을 실제 Excel과 Apps Script 모의 환경에서 실행해 결과를 비교한다.
# Excel이 설치된 Windows와 Node.js가 필요하다. 사용: pwsh tests/e2e/run.ps1 [-Out 폴더]
param([string]$Out = (Join-Path ([IO.Path]::GetTempPath()) "exmacro-e2e-$PID"), [int]$TimeoutSec = 90)
$ErrorActionPreference = 'Stop'
$root = Resolve-Path "$PSScriptRoot\..\.."
Push-Location $root
try { cargo run -q --example e2e_kit -- $Out; if ($LASTEXITCODE) { throw 'e2e_kit 실패' } } finally { Pop-Location }
Remove-Item "$Out\*.excel.txt", "$Out\excel.pid" -ErrorAction Ignore
$p = Start-Process pwsh -ArgumentList '-NoProfile', '-File', "`"$PSScriptRoot\excel_worker.ps1`"", '-Dir', "`"$Out`"" -PassThru -WindowStyle Hidden -RedirectStandardError "$Out\worker.err"
if (-not $p.WaitForExit($TimeoutSec * 1000)) {
    # 컴파일 오류 창 등으로 멈춘 경우: 이 테스트가 띄운 Excel만 끝낸다.
    Write-Host "시간 초과: $(Get-Content "$Out\current.txt")에서 멈췄습니다."
    $p.Kill()
    if (Test-Path "$Out\excel.pid") {
        Get-Process -Id (Get-Content "$Out\excel.pid") -ErrorAction Ignore | Where-Object Name -eq 'EXCEL' | Stop-Process -Force
    }
}
Get-Content "$Out\worker.err"
node "$PSScriptRoot\compare.mjs" $Out
exit $LASTEXITCODE
