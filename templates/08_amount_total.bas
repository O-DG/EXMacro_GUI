Attribute VB_Name = "EXMacro"
Option Explicit
' 금액 계산과 합계 - EXMacro로 만든 매크로

' 수량×단가 수식을 F열에 채우고 총합계를 H열에 적은 뒤, 큰 금액을 강조합니다.
Public Sub 금액_계산과_합계()
    Dim wb As Workbook, ws As Worksheet
    Dim v_총액 As Variant

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet
    Application.ScreenUpdating = False

    ws.Range("F1").Value = "금액"
    EX_Range(ws, "F2:F").Formula = "=D2*E2"
    With EX_Range(ws, "F2:F")
        .NumberFormat = "#,##0"
    End With
    v_총액 = EX_Stat(EX_Range(ws, "F2:F"), "sum")
    ws.Range("H1").Value = "총합계"
    ws.Range("H2").Value = v_총액
    With ws.Range("H1:H2")
        .Font.Bold = True
        .NumberFormat = "#,##0"
    End With
    EX_Highlight EX_Range(ws, "A2:F"), "=AND(ISNUMBER($F2),$F2>=1000000)", RGB(255, 214, 190)
    EX_Range(ws, "*").EntireColumn.AutoFit

EX_Exit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox "매크로를 끝내지 못했습니다." & vbLf & Err.Description, vbExclamation, "금액 계산과 합계"
    Resume EX_Exit
End Sub

' ---------- 도우미 함수 ----------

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

' 조건부 서식을 넣는다. 같은 규칙이 있으면 지우고 다시 만든다.
Private Sub EX_Highlight(ByVal rng As Range, ByVal formula As String, ByVal fill As Long)
    Dim i As Long, prev As Object
    Set prev = ActiveSheet
    ' 수식의 상대 위치가 활성 셀을 기준으로 해석되므로 첫 셀을 먼저 선택한다.
    rng.Worksheet.Activate
    rng.Cells(1, 1).Select
    For i = rng.FormatConditions.Count To 1 Step -1
        If rng.FormatConditions(i).Type = xlExpression Then
            If rng.FormatConditions(i).Formula1 = formula Then rng.FormatConditions(i).Delete
        End If
    Next i
    With rng.FormatConditions.Add(Type:=xlExpression, Formula1:=formula)
        .Interior.Color = fill
    End With
    prev.Activate
End Sub
