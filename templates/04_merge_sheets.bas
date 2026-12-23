Attribute VB_Name = "EXMacro"
Option Explicit
' 시트 합치기 - EXMacro로 만든 매크로

' 모든 시트의 데이터를 '통합' 시트 하나에 모읍니다. 제목 행은 한 번만 넣습니다.
Public Sub 시트_합치기()
    Dim wb As Workbook, ws As Worksheet
    Dim v_건수 As Variant

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet
    Application.ScreenUpdating = False

    EX_MergeSheets wb, "통합", True
    Set ws = EX_Sheet(wb, "통합")
    ws.Activate
    With ws.Range("A1:C1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With
    EX_Range(ws, "*").EntireColumn.AutoFit
    v_건수 = EX_Stat(EX_Range(ws, "A2:A"), "count")
    MsgBox EX_Text(v_건수) & "행을 '통합' 시트에 모았습니다.", vbInformation, "시트 합치기"

EX_Exit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox "매크로를 끝내지 못했습니다." & vbLf & Err.Description, vbExclamation, "시트 합치기"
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

Private Function EX_Stat(ByVal rng As Range, ByVal func As String) As Double
    With Application.WorksheetFunction
        If func = "count" Then
            EX_Stat = .CountA(rng)
        ElseIf .Count(rng) > 0 Then
            Select Case func
                Case "sum": EX_Stat = .Sum(rng)
                Case "average": EX_Stat = .Average(rng)
                Case "max": EX_Stat = .Max(rng)
                Case "min": EX_Stat = .Min(rng)
            End Select
        End If
    End With
End Function

' 다른 모든 시트의 데이터를 한 시트에 이어 붙인다. header면 제목 행은 한 번만 넣는다.
Private Sub EX_MergeSheets(ByVal wb As Workbook, ByVal dstName As String, ByVal header As Boolean)
    Dim dst As Worksheet, sh As Worksheet, src As Range, nextRow As Long
    Set dst = EX_AddSheet(wb, dstName, "clear")
    nextRow = 1
    For Each sh In wb.Worksheets
        If sh.Name <> dst.Name Then
            If Application.WorksheetFunction.CountA(sh.Cells) > 0 Then
                Set src = EX_Range(sh, "*")
                If header And nextRow > 1 Then
                    If src.Rows.Count > 1 Then
                        Set src = src.Offset(1).Resize(src.Rows.Count - 1)
                    Else
                        Set src = Nothing
                    End If
                End If
                If Not src Is Nothing Then
                    src.Copy
                    dst.Cells(nextRow, 1).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
                    nextRow = nextRow + src.Rows.Count
                End If
            End If
        End If
    Next sh
    Application.CutCopyMode = False
End Sub
