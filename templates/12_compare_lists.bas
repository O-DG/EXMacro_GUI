Attribute VB_Name = "EXMacro"
Option Explicit
' 두 명단 대조 - EXMacro로 만든 매크로

' '지난달'과 '이번달' 시트를 사번(A열)으로 비교해 신규, 변경, 빠진 사람을 찾아 색으로 표시합니다.
Public Sub 두_명단_대조()
    Dim wb As Workbook, ws As Worksheet
    Dim v_신규 As Variant
    Dim v_변경 As Variant
    Dim v_빠짐 As Variant
    Dim sh1 As Worksheet
    Dim r2 As Long
    Dim last3 As Long
    Dim sh4 As Worksheet
    Dim r5 As Long
    Dim last6 As Long

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet
    Application.ScreenUpdating = False

    EX_Sheet(wb, "이번달").Range("D1").Value = "결과"
    EX_Sheet(wb, "지난달").Range("D1").Value = "결과"
    EX_Range(EX_Sheet(wb, "이번달"), "D2:D").Formula = "=IF($A2="""","""",IF(COUNTIF('지난달'!$A:$A,$A2)=0,""신규"",IFERROR(IF(VLOOKUP($A2,'지난달'!$A:$C,3,FALSE)<>$C2,""변경"",""유지""),""확인 필요"")))"
    EX_Range(EX_Sheet(wb, "지난달"), "D2:D").Formula = "=IF($A2="""","""",IF(COUNTIF('이번달'!$A:$A,$A2)=0,""빠짐"",""유지""))"
    EX_Highlight EX_Range(EX_Sheet(wb, "이번달"), "A2:D"), "=AND($D2<>"""",$D2=""신규"")", RGB(198, 239, 206)
    EX_Highlight EX_Range(EX_Sheet(wb, "이번달"), "A2:D"), "=AND($D2<>"""",$D2=""변경"")", RGB(255, 235, 156)
    EX_Highlight EX_Range(EX_Sheet(wb, "지난달"), "A2:D"), "=AND($D2<>"""",$D2=""빠짐"")", RGB(255, 214, 190)
    v_신규 = 0
    v_변경 = 0
    v_빠짐 = 0
    Set sh1 = EX_Sheet(wb, "이번달")
    last3 = EX_LastRow(sh1, "A")
    For r2 = 2 To last3
        If EX_Test(sh1.Cells(r2, "D").Value, "=", "신규") Then
            v_신규 = EX_Num(v_신규) + 1
        End If
        If EX_Test(sh1.Cells(r2, "D").Value, "=", "변경") Then
            v_변경 = EX_Num(v_변경) + 1
        End If
    Next r2
    Set sh4 = EX_Sheet(wb, "지난달")
    last6 = EX_LastRow(sh4, "A")
    For r5 = 2 To last6
        If EX_Test(sh4.Cells(r5, "D").Value, "=", "빠짐") Then
            v_빠짐 = EX_Num(v_빠짐) + 1
        End If
    Next r5
    Set ws = EX_Sheet(wb, "이번달")
    ws.Activate
    MsgBox "신규 " & EX_Text(v_신규) & "명, 변경 " & EX_Text(v_변경) & "명, 빠짐 " & EX_Text(v_빠짐) & "명입니다. 빠진 사람은 '지난달' 시트에 표시했습니다.", vbInformation, "두 명단 대조"

EX_Exit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox "매크로를 끝내지 못했습니다." & vbLf & Err.Description, vbExclamation, "두 명단 대조"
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
