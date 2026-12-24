# 실제 업무 파일에서 흔한 상태(필터, 표, 숨긴 행과 시트, 보호, 차트 시트)에서도 템플릿이 같은 결과를 내는지 실제 Excel로 확인한다.
# 사용: pwsh tests/e2e/variants.ps1 [-Exe target\debug\exmacro.exe] [-Out 폴더] [-Only 이름 일부] [-From 템플릿 id를 이름으로 한 엑셀 파일이 든 폴더]
param([string]$Exe = 'target\debug\exmacro.exe', [string]$Out = (Join-Path ([IO.Path]::GetTempPath()) "exmacro-variants-$PID"), [string]$Only = '', [string]$From = '')
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path "$PSScriptRoot\..\..").Path
$Exe = if ([IO.Path]::IsPathRooted($Exe)) { $Exe } else { Join-Path $root $Exe }
New-Item -ItemType Directory -Force "$Out\books", "$Out\results" | Out-Null
$Out = (Resolve-Path $Out).Path
Add-Type -Namespace Win -Name V -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
$xl = New-Object -ComObject Excel.Application
$procId = 0
[void][Win.V]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId)

function Add-Tables($wb) {
    foreach ($s in $wb.Worksheets) {
        $u = $s.UsedRange
        # 열이 둘 이상이고 첫 행이 모두 채워진 시트만 표로 만든다. 표 안에는 병합된 셀이 있을 수 없다.
        if ($u.Rows.Count -gt 1 -and $u.Columns.Count -gt 1 -and $xl.WorksheetFunction.CountA($u.Rows(1)) -eq $u.Columns.Count) {
            [void]$u.UnMerge()
            [void]$s.ListObjects.Add(1, $u, $null, 1)
        }
    }
}
# 모든 템플릿에서 볼 상태와, 다룰 일이 있는 템플릿에서만 볼 상태
$common = 'plain', 'filtered', 'tablefiltered', 'hidden'
$some = @{ empty = '^(06|07|10|13|15|17)'; protected = '^(03|04|09|17)'; chartsheet = '^01'; hiddensheet = '^(05|09|15|16)' }
$From = if ($From) { (Resolve-Path $From).Path } else { "$root\templates" }
Copy-Item "$root\templates\합칠 파일" "$Out\books" -Recurse -Force
try {
    $xl.DisplayAlerts = $false
    $xl.EnableEvents = $false
    foreach ($t in Get-ChildItem $From -Filter "*$Only*.xls?") {
        foreach ($v in $common + ($some.Keys | Where-Object { $t.BaseName -match $some[$_] })) {
            $wb = $xl.Workbooks.Open($t.FullName)
            $first = $wb.Worksheets.Item(1)
            switch ($v) {
                'filtered' {
                    foreach ($s in $wb.Worksheets) { if ($s.UsedRange.Rows.Count -gt 2) { [void]$s.UsedRange.AutoFilter(1, '=' + $s.Cells.Item(2, 1).Text) } }
                }
                'tablefiltered' {
                    Add-Tables $wb
                    foreach ($s in $wb.Worksheets) {
                        foreach ($lo in $s.ListObjects) { [void]$lo.Range.AutoFilter(1, '=' + $s.Cells.Item(2, 1).Text) }
                        $s.Activate(); [void]$s.Range('Z99').Select()
                    }
                    $first.Activate()
                }
                'hidden' { foreach ($s in $wb.Worksheets) { $n = $s.UsedRange.Rows.Count; if ($n -gt 1) { $s.Rows($n).Hidden = $true } } }
                'empty' { $n = $first.UsedRange.Rows.Count; if ($n -gt 1) { [void]$first.Range("2:$n").Delete() } }
                'protected' { $first.Protect() }
                'chartsheet' { $wb.Charts.Add().Activate() }
                'hiddensheet' {
                    $s = $wb.Worksheets.Add([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
                    $s.Name = '숨김'; $s.Visible = 0; $first.Activate()
                }
            }
            $wb.SaveAs("$Out\books\$($t.BaseName)__$v.xlsx", 51)
            $wb.Close($false)
        }
    }
} finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    $p = Get-Process -Id $procId -ErrorAction Ignore
    if ($p -and $p.ProcessName -eq 'EXCEL' -and -not $p.WaitForExit(5000)) { $p.Kill() }
}
node "$PSScriptRoot\variants.mjs" $Exe $Out
exit $LASTEXITCODE
