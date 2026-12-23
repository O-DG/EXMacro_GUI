Attribute VB_Name = "EXMacro"
Option Explicit
' 데이터 정리 - EXMacro로 만든 매크로

' 빈 행을 지우고, 글자 앞뒤 공백을 없애고, 글자로 저장된 숫자를 숫자로 바꿉니다.
Public Sub 데이터_정리()
    Dim wb As Workbook, ws As Worksheet

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet
    Application.ScreenUpdating = False

    EX_DeleteEmptyRows EX_Range(ws, "*")
    EX_TextTransform EX_Range(ws, "*"), "trim"
    EX_TextTransform EX_Range(ws, "C2:C"), "number"
    EX_Replace EX_Range(ws, "B2:B"), "(주)", "㈜", False, False
    EX_Range(ws, "*").EntireColumn.AutoFit
    MsgBox "데이터를 정리했습니다.", vbInformation, "데이터 정리"

EX_Exit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox "매크로를 끝내지 못했습니다." & vbLf & Err.Description, vbExclamation, "데이터 정리"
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

' "00123"이나 "=…" 같은 글자가 숫자·수식으로 바뀌지 않게 보호한다.
Private Function EX_Safe(ByVal v As Variant) As Variant
    EX_Safe = v
    If VarType(v) = vbString Then
        If IsNumeric(v) Or IsDate(v) Or v Like "[=+@'-]*" Then EX_Safe = "'" & v
    End If
End Function

' 수식이 아닌 셀의 글자를 바꾼다. (한글 Excel의 Range.Replace는 조사를 자동으로 고쳐서 쓰지 않는다)
Private Sub EX_Replace(ByVal rng As Range, ByVal findText As String, ByVal newText As String, _
        ByVal wholeCell As Boolean, ByVal matchCase As Boolean)
    Dim c As Range, s As String, t As String, mode As Long
    If Len(findText) = 0 Then Exit Sub
    mode = IIf(matchCase, vbBinaryCompare, vbTextCompare)
    For Each c In rng.Cells
        If Not IsError(c.Value) And Not IsEmpty(c.Value) And VarType(c.Value) <> vbDate And Not c.HasFormula Then
            s = CStr(c.Value)
            If wholeCell Then
                t = IIf(StrComp(s, findText, mode) = 0, newText, s)
            Else
                t = Replace(s, findText, newText, 1, -1, mode)
            End If
            If t <> s Then
                If VarType(c.Value) = vbString Then c.Value = EX_Safe(t) Else c.Value = t
            End If
        End If
    Next c
End Sub

' 수식이 아닌 글자 셀만 다듬는다.
Private Sub EX_TextTransform(ByVal rng As Range, ByVal op As String)
    Dim c As Range, s As String, t As String
    For Each c In rng.Cells
        If VarType(c.Value) = vbString Then
            If Not c.HasFormula Then
                s = c.Value
                Select Case op
                    Case "trim": t = Trim$(Replace(s, ChrW(160), " "))
                    Case "upper": t = UCase$(s)
                    Case "lower": t = LCase$(s)
                    Case "number": t = Trim$(Replace(s, ChrW(160), " "))
                End Select
                If op = "number" Then
                    If Len(t) > 0 And IsNumeric(t) Then
                        If c.NumberFormat = "@" Then c.NumberFormat = "General"
                        c.Value = CDbl(t)
                    End If
                ElseIf t <> s Then
                    c.Value = EX_Safe(t)
                End If
            End If
        End If
    Next c
End Sub

Private Sub EX_DeleteEmptyRows(ByVal rng As Range)
    Dim i As Long, dead As Range
    For i = rng.Rows.Count To 1 Step -1
        If Application.WorksheetFunction.CountA(rng.Rows(i)) = 0 Then
            If dead Is Nothing Then
                Set dead = rng.Rows(i).EntireRow
            Else
                Set dead = Union(dead, rng.Rows(i).EntireRow)
            End If
        End If
    Next i
    If Not dead Is Nothing Then dead.Delete
End Sub
