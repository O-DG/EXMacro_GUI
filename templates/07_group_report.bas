Attribute VB_Name = "EXMacro"
Option Explicit
' 품목별 집계와 차트 - EXMacro로 만든 매크로

' 품목(C열)별 수량(D열) 합계를 '집계' 시트에 만들고 많은 순으로 정렬해 차트를 그립니다.
Public Sub 품목별_집계와_차트()
    Dim wb As Workbook, ws As Worksheet

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet
    Application.ScreenUpdating = False

    EX_GroupSummary EX_Range(ws, "*"), 3, 4, "sum", True, EX_AddSheet(wb, "집계", "keep").Range("A1")
    Set ws = EX_Sheet(wb, "집계")
    ws.Activate
    With EX_Range(ws, "A1:B")
        .Sort Key1:=.Columns(2), Order1:=xlDescending, Header:=xlYes, Orientation:=xlTopToBottom
    End With
    With ws.Range("A1:B1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With
    EX_Range(ws, "A1:B").EntireColumn.AutoFit
    EX_Chart EX_Range(ws, "A1:B"), ws.Range("D2"), xlColumnClustered, "품목별 수량"

EX_Exit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox "매크로를 끝내지 못했습니다." & vbLf & Err.Description, vbExclamation, "품목별 집계와 차트"
    Resume EX_Exit
End Sub

' ---------- 도우미 함수 ----------

' 이름으로 시트를 찾는다. 없으면 알기 쉬운 오류를 낸다.
Private Function EX_Sheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Set EX_Sheet = EX_FindSheet(wb, sheetName)
    If EX_Sheet Is Nothing Then Err.Raise vbObjectError + 1, , "'" & sheetName & "' 시트를 찾을 수 없습니다."
End Function

Private Function EX_FindSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim sh As Worksheet
    For Each sh In wb.Worksheets
        If StrComp(sh.Name, sheetName, vbTextCompare) = 0 Then
            Set EX_FindSheet = sh
            Exit Function
        End If
    Next sh
End Function

' 시트를 추가한다. 이미 있으면 mode에 따라 그대로 쓰거나(keep) 비우거나(clear) 멈춘다(error).
Private Function EX_AddSheet(ByVal wb As Workbook, ByVal sheetName As String, ByVal mode As String) As Worksheet
    Dim sh As Worksheet
    Set sh = EX_FindSheet(wb, sheetName)
    If sh Is Nothing Then
        Set sh = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        sh.Name = sheetName
    ElseIf mode = "clear" Then
        sh.Cells.Clear
    ElseIf mode = "error" Then
        Err.Raise vbObjectError + 2, , "'" & sheetName & "' 시트가 이미 있습니다."
    End If
    Set EX_AddSheet = sh
End Function

' 데이터가 있는 마지막 행(byRow=True) 또는 열 번호. 빈 시트는 1.
Private Function EX_LastUsed(ByVal ws As Worksheet, ByVal byRow As Boolean) As Long
    Dim c As Range
    Set c = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
        SearchOrder:=IIf(byRow, xlByRows, xlByColumns), SearchDirection:=xlPrevious, MatchCase:=False)
    EX_LastUsed = 1
    If Not c Is Nothing Then EX_LastUsed = IIf(byRow, c.Row, c.Column)
End Function

' "*"는 전체 데이터, "A2:D"처럼 끝 행이 없으면 마지막 데이터 행까지로 바꾼다.
Private Function EX_Range(ByVal ws As Worksheet, ByVal addr As String) As Range
    Dim p() As String, lastRow As Long
    If addr = "*" Then
        Set EX_Range = ws.Range(ws.Cells(1, 1), ws.Cells(EX_LastUsed(ws, True), EX_LastUsed(ws, False)))
        Exit Function
    End If
    p = Split(addr, ":")
    If UBound(p) = 1 Then
        If Not p(1) Like "*[0-9]*" Then
            lastRow = EX_LastUsed(ws, True)
            If lastRow < ws.Range(p(0)).Row Then lastRow = ws.Range(p(0)).Row
            addr = addr & lastRow
        End If
    End If
    Set EX_Range = ws.Range(addr)
End Function

' 값을 글자로 바꾼다. 날짜는 yyyy-mm-dd 형식.
Private Function EX_Text(ByVal v As Variant) As String
    If IsError(v) Then
        EX_Text = "#오류"
    ElseIf VarType(v) = vbDate Then
        EX_Text = Format$(v, IIf(CDbl(v) = Int(CDbl(v)), "yyyy-mm-dd", "yyyy-mm-dd hh:nn"))
    ElseIf VarType(v) = vbBoolean Then
        EX_Text = IIf(v, "TRUE", "FALSE")
    Else
        EX_Text = CStr(v)
    End If
End Function

' "00123"이나 "=…" 같은 글자가 숫자·수식으로 바뀌지 않게 보호한다.
Private Function EX_Safe(ByVal v As Variant) As Variant
    EX_Safe = v
    If VarType(v) = vbString Then
        If IsNumeric(v) Or IsDate(v) Or v Like "[=+@'-]*" Then EX_Safe = "'" & v
    End If
End Function

' keyCol 값별로 valCol을 집계해 dst부터 두 열로 적는다.
Private Sub EX_GroupSummary(ByVal src As Range, ByVal keyCol As Long, ByVal valCol As Long, _
        ByVal func As String, ByVal header As Boolean, ByVal dst As Range)
    Dim keys As Object, data As Variant, out() As Variant, labelText As String
    Dim i As Long, k As String, n As Long, r As Long, v As Variant
    Dim total() As Double, cnt() As Long, nums() As Long, hi() As Double, lo() As Double
    Select Case func
        Case "sum": labelText = "합계"
        Case "count": labelText = "개수"
        Case "average": labelText = "평균"
        Case "max": labelText = "최댓값"
        Case "min": labelText = "최솟값"
    End Select
    Set keys = CreateObject("Scripting.Dictionary")
    n = src.Rows.Count
    ReDim total(1 To n): ReDim cnt(1 To n): ReDim nums(1 To n): ReDim hi(1 To n): ReDim lo(1 To n)
    ReDim out(0 To n, 1 To 2)
    data = src.Resize(n + 1).Value
    out(0, 1) = "항목"
    If header Then out(0, 1) = data(1, keyCol): labelText = EX_Text(data(1, valCol)) & " " & labelText
    out(0, 2) = labelText
    For i = IIf(header, 2, 1) To n
        k = Trim$(EX_Text(data(i, keyCol)))
        If Len(k) > 0 Then
            If Not keys.Exists(k) Then
                keys.Add k, keys.Count + 1
                out(keys.Count, 1) = EX_Safe(data(i, keyCol))
            End If
            r = keys(k)
            cnt(r) = cnt(r) + 1
            v = data(i, valCol)
            If Not IsError(v) Then
                If VarType(v) <> vbString And VarType(v) <> vbBoolean And Not IsEmpty(v) Then
                    v = CDbl(v)
                    If nums(r) = 0 Or v > hi(r) Then hi(r) = v
                    If nums(r) = 0 Or v < lo(r) Then lo(r) = v
                    nums(r) = nums(r) + 1
                    total(r) = total(r) + v
                End If
            End If
        End If
    Next i
    For r = 1 To keys.Count
        Select Case func
            Case "sum": out(r, 2) = total(r)
            Case "count": out(r, 2) = cnt(r)
            Case "average": If nums(r) > 0 Then out(r, 2) = total(r) / nums(r) Else out(r, 2) = 0
            Case "max": out(r, 2) = hi(r)
            Case "min": out(r, 2) = lo(r)
        End Select
    Next r
    ' 이전 집계 결과(이어진 행)를 지운다.
    Set dst = dst.Cells(1, 1)
    i = 0
    Do While Not IsEmpty(dst.Offset(i, 0).Value)
        i = i + 1
    Loop
    If i > 0 Then dst.Resize(i, 2).ClearContents
    dst.Resize(keys.Count + 1, 2).Value = out
End Sub

' 같은 자리에 이 매크로가 만든 차트가 있으면 새로 바꾼다.
Private Sub EX_Chart(ByVal src As Range, ByVal at As Range, ByVal kind As Long, ByVal titleText As String)
    Dim ws As Worksheet, co As ChartObject, i As Long, chartName As String
    Set ws = at.Worksheet
    chartName = "EX_" & at.Address(False, False)
    For i = ws.ChartObjects.Count To 1 Step -1
        If ws.ChartObjects(i).Name = chartName Then ws.ChartObjects(i).Delete
    Next i
    Set co = ws.ChartObjects.Add(at.Left, at.Top, 480, 288)
    co.Name = chartName
    co.Chart.ChartType = kind
    co.Chart.SetSourceData src
    co.Chart.HasTitle = (Len(titleText) > 0)
    If Len(titleText) > 0 Then co.Chart.ChartTitle.Text = titleText
End Sub
