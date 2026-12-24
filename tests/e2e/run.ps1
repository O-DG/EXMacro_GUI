# 종단 테스트: 템플릿을 실제 Excel과 Apps Script 모의 환경에서 실행해 결과를 비교한다.
# Excel이 설치된 Windows와 Node.js가 필요하다. 사용: pwsh tests/e2e/run.ps1 [-Out 폴더] [-Only 사례 이름 정규식] [-Parts 함께 띄울 Excel 수]
param([string]$Out = (Join-Path ([IO.Path]::GetTempPath()) "exmacro-e2e-$PID"), [string]$Only = '', [int]$Parts = 4, [int]$TimeoutSec = 180)
$ErrorActionPreference = 'Stop'
$root = Resolve-Path "$PSScriptRoot\..\.."
Push-Location $root
try { cargo run -q --example e2e_kit -- $Out; if ($LASTEXITCODE) { throw 'e2e_kit 실패' } } finally { Pop-Location }
$Out = (Resolve-Path $Out).Path
Remove-Item "$Out\*.excel.txt", "$Out\part*.*" -ErrorAction Ignore
$cases = Get-Content "$Out\cases.json" -Raw -Encoding utf8 | ConvertFrom-Json | Where-Object id -match $Only
ConvertTo-Json @($cases) -Depth 20 -Compress | Set-Content "$Out\cases.json" -Encoding utf8
# 같은 번호의 사례(01, m01, t01, s01)는 같은 파일을 만들므로 한 Excel에서 차례로 돌린다.
$groups = @($cases | Group-Object { $_.id -replace '^[mst]?(\d\d).*', '$1' })
$running = foreach ($i in 0..([Math]::Min($Parts, $groups.Count) - 1)) {
    $name = "$Out\part$i"
    $mine = for ($k = $i; $k -lt $groups.Count; $k += $Parts) { $groups[$k].Group }
    ConvertTo-Json @($mine | Select-Object id, macro) | Set-Content "$name.json" -Encoding utf8
    $p = Start-Process pwsh -ArgumentList '-NoProfile', '-File', "`"$PSScriptRoot\excel_worker.ps1`"", '-Dir', "`"$Out`"", '-Part', "part$i" -PassThru -WindowStyle Hidden -RedirectStandardError "$name.err"
    @{ Name = $name; Process = $p }
}
$until = (Get-Date).AddSeconds($TimeoutSec)
foreach ($r in $running) {
    if (-not $r.Process.WaitForExit([Math]::Max(0, [int]($until - (Get-Date)).TotalMilliseconds))) {
        # 컴파일 오류 창 등으로 멈춘 경우: 이 테스트가 띄운 Excel만 끝낸다.
        Write-Host "시간 초과: $(Get-Content "$($r.Name).txt")에서 멈췄습니다."
        $r.Process.Kill()
        if (Test-Path "$($r.Name).pid") {
            Get-Process -Id (Get-Content "$($r.Name).pid") -ErrorAction Ignore | Where-Object Name -eq 'EXCEL' | Stop-Process -Force
        }
    }
    Get-Content "$($r.Name).err"
}
node "$PSScriptRoot\compare.mjs" $Out
exit $LASTEXITCODE
