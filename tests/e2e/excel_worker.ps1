# 실제 Excel에서 각 .xlsm의 매크로를 실행하고 결과를 <id>.excel.txt로 저장한다.
param([Parameter(Mandatory)][string]$Dir)
$ErrorActionPreference = 'Stop'
Add-Type -Namespace Win -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
$xl = New-Object -ComObject Excel.Application
$procId = 0
[void][Win.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId)
Set-Content "$Dir\excel.pid" $procId
try {
    $xl.DisplayAlerts = $false
    foreach ($c in (Get-Content "$Dir\cases.json" -Raw -Encoding utf8 | ConvertFrom-Json)) {
        Set-Content "$Dir\current.txt" $c.id
        $wb = $xl.Workbooks.Open("$Dir\$($c.id).xlsm")
        try {
            # 두 번 실행해도 결과가 같아야 하는 매크로는 다시 실행해 본다(중복 차트·규칙 확인).
            [void]$xl.Run("'$($wb.Name)'!$($c.macro)")
            if ($c.id -match '^(01|06|07|08|1[1-5])') {
                $wb.Worksheets.Item(1).Activate()
                [void]$xl.Run("'$($wb.Name)'!$($c.macro)")
            }
            $dump = $xl.Run("'$($wb.Name)'!EXTestDump")
        } catch { $dump = "FAIL`t$($_.Exception.Message)`n" }
        [IO.File]::WriteAllText("$Dir\$($c.id).excel.txt", $dump)
        $wb.Close($false)
    }
    Set-Content "$Dir\current.txt" 'done'
} finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
