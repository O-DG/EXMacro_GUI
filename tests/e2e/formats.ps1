# Excel이 직접 저장한 여러 형식의 파일에 exmacro-cli로 적용하고, 다시 Excel에서 실행해 본다.
# 사용: pwsh tests/e2e/formats.ps1 -Cli target\debug\exmacro-cli.exe -Kit <run.ps1의 결과 폴더> [-Out 폴더]
param([Parameter(Mandatory)][string]$Cli, [Parameter(Mandatory)][string]$Kit, [string]$Out = (Join-Path ([IO.Path]::GetTempPath()) "exmacro-fmt-$PID"))
$ErrorActionPreference = 'Stop'
# exmacro-cli는 UTF-8로 적는다. 콘솔이 CP949면 한글 안내문을 잘못 읽는다.
[Console]::OutputEncoding = [Text.Encoding]::UTF8
# Excel은 C:/처럼 적은 경로를 열지 못한다.
$Out = (New-Item -ItemType Directory -Force $Out).FullName
$Kit = (Resolve-Path $Kit).Path
Remove-Item "$Out\*" -Recurse -Force
$bad = 0
function Check($name, $ok, $info = '') { if (-not $ok) { $script:bad++ }; Write-Host "$(if ($ok) { '통과' } else { '실패' })  $name $info" }
$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
try {
    # 재료: 수식·병합·차트가 든 문서를 Excel로 만들어 형식별로 저장
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = '데이터 & <1>'
    $i = 1
    foreach ($r in @('이름', '값', '합'), @('가', 3, '=B2*2'), @('나', 5, '=B3*2')) { $ws.Range("A${i}:C$i").Formula = $r; $i++ }
    $null = $wb.Worksheets.Add([Type]::Missing, $ws)
    $null = $ws.ChartObjects().Add(300, 10, 200, 120)
    $ws.Activate()
    $wb.SaveAs("$Out\book.xlsx", 51); $wb.SaveAs("$Out\bin.xlsb", 50); $wb.SaveAs("$Out\old.xls", 56); $wb.SaveAs("$Out\text.csv", 62)
    $wb.Close($false)
    # 기존 VBA(컴파일 캐시 포함)가 든 문서: Excel이 다시 저장하게 한다.
    $wb = $xl.Workbooks.Open("$Kit\02_remove_duplicates.xlsm")
    $null = $xl.Run("'$($wb.Name)'!EXTestDump")
    $wb.SaveAs("$Out\withvba.xlsm", 52)
    $wb.Close($false)

    & $Cli export-templates "$Out\tpl" | Out-Null
    $macro = "$Out\tpl\01_table_style.exmacro"
    foreach ($f in 'book.xlsx', 'withvba.xlsm', 'bin.xlsb', 'old.xls', 'text.csv') {
        $src = "$Out\$f"
        $dst = if ($f -eq 'withvba.xlsm') { $src } else { "$Out\$([IO.Path]::GetFileNameWithoutExtension($f)).xlsm" }
        $msg = (& $Cli apply $macro $src 2>&1) -join ' | '
        if ($LASTEXITCODE) { Check $f $false $msg; continue }
        $wb = $xl.Workbooks.Open($dst)
        try {
            $null = $xl.Run("'$($wb.Name)'!표_서식_꾸미기")
            $s = $wb.Worksheets.Item(1)
            $ok = $s.Range('A1').Font.Bold -eq $true
            if ($f -eq 'withvba.xlsm') { $ok = $ok -and "$($xl.Run("'$($wb.Name)'!EXTestDump"))".Contains('SHEET') -and (Test-Path "$Out\withvba.bak-*.xlsm") }
            else { $ok = $ok -and $s.Range('C3').Value2 -eq 10 }
            if ($f -in 'book.xlsx', 'old.xls', 'bin.xlsb') { $ok = $ok -and $s.ChartObjects().Count -eq 1 -and $wb.Worksheets.Count -eq 2 -and $s.Range('C3').Formula -eq '=B3*2' }
            # Excel이 다시 저장하고 열 수 있어야 구조가 온전한 것이다.
            $wb.SaveAs("$Out\again-$f.xlsm", 52)
            Check $f $ok
        } catch { Check $f $false $_.Exception.Message }
        $wb.Close($false)
    }
    # 열려 있는 파일에는 쓰지 않고, 원본과 백업 상태를 망가뜨리지 않아야 한다.
    $wb = $xl.Workbooks.Open("$Out\book.xlsm")
    $n = (Get-ChildItem $Out).Count
    $msg = (& $Cli apply $macro "$Out\book.xlsm" 2>&1) -join ' '
    Check '열린 파일' ($LASTEXITCODE -ne 0 -and $msg.Contains('닫아') -and (Get-ChildItem $Out).Count -eq $n) $msg
    $wb.Close($false)
    # 암호가 걸린 파일
    $wb = $xl.Workbooks.Open("$Out\book.xlsx"); $wb.SaveAs("$Out\locked.xlsx", 51, 'pw'); $wb.Close($false)
    $msg = (& $Cli apply $macro "$Out\locked.xlsx" 2>&1) -join ' '
    Check '암호 파일' ($LASTEXITCODE -ne 0 -and $msg.Contains('암호')) $msg
    # 웹에서 받은 매크로 파일: 표시를 유지하고 바로 실행은 거부한다.
    Copy-Item "$Out\withvba.xlsm" "$Out\web.xlsm"
    Set-Content "$Out\web.xlsm" -Stream Zone.Identifier "[ZoneTransfer]`r`nZoneId=3"
    $null = & $Cli apply $macro "$Out\web.xlsm" 2>&1
    $kept = [bool](Get-Item "$Out\web.xlsm" -Stream Zone.Identifier -ErrorAction Ignore)
    $msg = (& $Cli run "$Out\web.xlsm" 표_서식_꾸미기 2>&1) -join ' '
    Check '웹 파일 보호' ($kept -and $LASTEXITCODE -ne 0) $msg
} finally {
    $xl.Quit(); $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
# 앱의 '열고 실행': 새 Excel 창이 남으므로 이 테스트가 띄운 것만 닫는다.
$before = @(Get-Process EXCEL -ErrorAction Ignore | ForEach-Object Id)
$msg = (& $Cli run "$Out\text.xlsm" 표_서식_꾸미기 2>&1) -join ' '
Check '열고 실행' ($LASTEXITCODE -eq 0) $msg
Get-Process EXCEL -ErrorAction Ignore | Where-Object { $_.Id -notin $before -and $_.MainWindowTitle -like '*text.xlsm*' } | Stop-Process -Force
exit $bad
