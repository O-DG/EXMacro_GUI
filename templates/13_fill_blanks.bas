Attribute VB_Name = "EXMacro"
Option Explicit
' 병합 풀고 빈칸 채우기 - EXMacro로 만든 매크로

' A, B열의 병합을 풀고 빈칸을 바로 위 값으로 채워, 정렬·필터·집계를 할 수 있는 표로 바꿉니다.
Public Sub 병합_풀고_빈칸_채우기()
    Dim wb As Workbook, ws As Worksheet
    Dim v_위a As Variant
    Dim v_위b As Variant
    Dim v_채움 As Variant
    Dim sh1 As Worksheet
    Dim r2 As Long
    Dim last3 As Long

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet
    Application.ScreenUpdating = False

    ws.Range("A:B").UnMerge
    v_위a = ""
    v_위b = ""
    v_채움 = 0
    Set sh1 = ws
    last3 = EX_LastRow(sh1, "C")
    For r2 = 2 To last3
        If EX_Test(sh1.Cells(r2, "A").Value, "empty", "") Then
            EX_Range(ws, "A" & CStr(r2)).Value = v_위a
            v_채움 = EX_Num(v_채움) + 1
        Else
            v_위a = sh1.Cells(r2, "A").Value
        End If
        If EX_Test(sh1.Cells(r2, "B").Value, "empty", "") Then
            EX_Range(ws, "B" & CStr(r2)).Value = v_위b
            v_채움 = EX_Num(v_채움) + 1
        Else
            v_위b = sh1.Cells(r2, "B").Value
        End If
    Next r2
    MsgBox "빈칸 " & EX_Text(v_채움) & "개를 채웠습니다.", vbInformation, "병합 풀고 빈칸 채우기"

EX_Exit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox "매크로를 끝내지 못했습니다." & vbLf & Err.Description, vbExclamation, "병합 풀고 빈칸 채우기"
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
