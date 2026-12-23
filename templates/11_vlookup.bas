Attribute VB_Name = "EXMacro"
Option Explicit
' 다른 표에서 값 찾아 채우기 - EXMacro로 만든 매크로

' 상품코드(B열)로 '상품표' 시트에서 상품명과 단가를 찾아 채우고 금액을 계산합니다. VLOOKUP을 몰라도 됩니다.
Public Sub 다른_표에서_값_찾아_채우기()
    Dim wb As Workbook, ws As Worksheet
    Dim v_없음 As Variant
    Dim sh1 As Worksheet
    Dim r2 As Long
    Dim last3 As Long

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet
    Application.ScreenUpdating = False

    ws.Range("D1").Value = "상품명"
    ws.Range("E1").Value = "단가"
    ws.Range("F1").Value = "금액"
    EX_Range(ws, "D2:D").Formula = "=IFERROR(VLOOKUP(TRIM($B2),'상품표'!$A:$C,2,FALSE),IFERROR(VLOOKUP(VALUE($B2),'상품표'!$A:$C,2,FALSE),""없음""))"
    EX_Range(ws, "E2:E").Formula = "=IFERROR(VLOOKUP(TRIM($B2),'상품표'!$A:$C,3,FALSE),IFERROR(VLOOKUP(VALUE($B2),'상품표'!$A:$C,3,FALSE),""없음""))"
    EX_Range(ws, "F2:F").Formula = "=IFERROR(C2*E2,0)"
    With EX_Range(ws, "E2:F")
        .NumberFormat = "#,##0"
    End With
    EX_Highlight EX_Range(ws, "A2:F"), "=AND($D2<>"""",$D2=""없음"")", RGB(255, 214, 190)
    With ws.Range("A1:F1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With
    EX_Range(ws, "*").EntireColumn.AutoFit
    v_없음 = 0
    Set sh1 = ws
    last3 = EX_LastRow(sh1, "B")
    For r2 = 2 To last3
        If EX_Test(sh1.Cells(r2, "D").Value, "=", "없음") Then
            v_없음 = EX_Num(v_없음) + 1
        End If
    Next r2
    MsgBox "값을 채웠습니다. '상품표'에 없는 코드는 " & EX_Text(v_없음) & "건입니다.", vbInformation, "다른 표에서 값 찾아 채우기"

EX_Exit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox "매크로를 끝내지 못했습니다." & vbLf & Err.Description, vbExclamation, "다른 표에서 값 찾아 채우기"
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

' 지정한 열에서 데이터가 있는 마지막 행. 없으면 0.
Private Function EX_LastRow(ByVal ws As Worksheet, ByVal col As String) As Long
    Dim c As Range
    Set c = ws.Columns(col).Find(What:="*", After:=ws.Cells(1, col), LookIn:=xlFormulas, LookAt:=xlPart, _
        SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    If Not c Is Nothing Then EX_LastRow = c.Row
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

' 계산에 쓸 숫자로 바꾼다. 빈 값은 0, 날짜는 그대로 둔다.
Private Function EX_Num(ByVal v As Variant) As Variant
    If IsError(v) Then Err.Raise vbObjectError + 3, , "오류 값이 든 셀은 계산할 수 없습니다."
    If VarType(v) = vbDate Then
        EX_Num = v
    ElseIf Len(Trim$(CStr(v))) = 0 Then
        EX_Num = 0#
    ElseIf IsNumeric(v) Then
        EX_Num = CDbl(v)
    Else
        Err.Raise vbObjectError + 3, , "'" & CStr(v) & "'은(는) 숫자가 아닙니다."
    End If
End Function

' 숫자나 날짜로 비교할 수 있으면 True와 함께 그 값을 돌려준다.
Private Function EX_Serial(ByVal v As Variant, ByRef n As Double) As Boolean
    If VarType(v) = vbBoolean Then Exit Function
    If VarType(v) = vbString Then
        If IsNumeric(v) Then
            n = CDbl(v): EX_Serial = True
        ElseIf v Like "####-##-##*" And IsDate(v) Then
            n = CDbl(CDate(v)): EX_Serial = True
        End If
    ElseIf IsNumeric(v) Or VarType(v) = vbDate Then
        n = CDbl(v): EX_Serial = True
    End If
End Function

' 두 값을 비교한다. 양쪽이 숫자/날짜면 크기로, 아니면 대소문자 구분 없이 글자로 비교한다.
Private Function EX_Test(ByVal a As Variant, ByVal op As String, ByVal b As Variant) As Boolean
    Dim s As String, t As String, x As Double, y As Double, c As Long
    If IsError(a) Or IsError(b) Then Exit Function
    s = EX_Text(a): t = EX_Text(b)
    Select Case op
        Case "empty": EX_Test = (Len(Trim$(s)) = 0): Exit Function
        Case "!empty": EX_Test = (Len(Trim$(s)) > 0): Exit Function
        Case "contains": EX_Test = (InStr(1, s, t, vbTextCompare) > 0): Exit Function
        Case "!contains": EX_Test = (InStr(1, s, t, vbTextCompare) = 0): Exit Function
        Case "starts": EX_Test = (StrComp(Left$(s, Len(t)), t, vbTextCompare) = 0): Exit Function
    End Select
    If (Len(s) = 0) <> (Len(t) = 0) Then
        EX_Test = (op = "<>")
        Exit Function
    End If
    If EX_Serial(a, x) And EX_Serial(b, y) And Len(s) > 0 Then
        c = Sgn(x - y)
    Else
        c = StrComp(s, t, vbTextCompare)
    End If
    Select Case op
        Case "=": EX_Test = (c = 0)
        Case "<>": EX_Test = (c <> 0)
        Case ">": EX_Test = (c > 0)
        Case ">=": EX_Test = (c >= 0)
        Case "<": EX_Test = (c < 0)
        Case "<=": EX_Test = (c <= 0)
    End Select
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
