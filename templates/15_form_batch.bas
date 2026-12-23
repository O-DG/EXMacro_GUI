Attribute VB_Name = "EXMacro"
Option Explicit
' 명단으로 명세서 여러 장 만들기 - EXMacro로 만든 매크로

' '명단'의 사람마다 '양식' 시트를 복사해 사번, 이름, 금액을 채운 급여 명세서를 한 장씩 만듭니다.
Public Sub 명단으로_명세서_여러_장_만들기()
    Dim wb As Workbook, ws As Worksheet
    Dim v_장수 As Variant
    Dim sh1 As Worksheet
    Dim r2 As Long
    Dim last3 As Long

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet
    Application.ScreenUpdating = False

    If MsgBox("명단의 사람마다 명세서 시트를 만듭니다. 전에 만든 같은 이름의 시트는 새로 바뀝니다. 계속할까요?", vbYesNo + vbQuestion, "명단으로 명세서 여러 장 만들기") <> vbYes Then GoTo EX_Exit
    v_장수 = 0
    Set sh1 = EX_Sheet(wb, "명단")
    last3 = EX_LastRow(sh1, "A")
    For r2 = 2 To last3
        EX_DeleteSheet wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)
        EX_CopySheet wb, EX_Sheet(wb, "양식"), EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B3").Value = sh1.Cells(r2, "A").Value
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B4").Value = sh1.Cells(r2, "B").Value
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B5").Value = sh1.Cells(r2, "C").Value
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B7").Value = sh1.Cells(r2, "D").Value
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B8").Value = sh1.Cells(r2, "E").Value
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B9").Value = sh1.Cells(r2, "F").Value
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B10").Formula = "=B7+B8-B9"
        With EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B7:B10")
            .NumberFormat = "#,##0"
        End With
        v_장수 = EX_Num(v_장수) + 1
    Next r2
    Set ws = EX_Sheet(wb, "명단")
    ws.Activate
    MsgBox "명세서 " & EX_Text(v_장수) & "장을 만들었습니다.", vbInformation, "명단으로 명세서 여러 장 만들기"

EX_Exit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox "매크로를 끝내지 못했습니다." & vbLf & Err.Description, vbExclamation, "명단으로 명세서 여러 장 만들기"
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

Private Sub EX_CopySheet(ByVal wb As Workbook, ByVal src As Worksheet, ByVal newName As String)
    If Not EX_FindSheet(wb, newName) Is Nothing Then
        Err.Raise vbObjectError + 2, , "'" & newName & "' 시트가 이미 있습니다."
    End If
    src.Copy After:=wb.Sheets(wb.Sheets.Count)
    wb.Sheets(wb.Sheets.Count).Name = newName
End Sub

Private Sub EX_DeleteSheet(ByVal wb As Workbook, ByVal sheetName As String)
    Dim sh As Worksheet
    Set sh = EX_FindSheet(wb, sheetName)
    If sh Is Nothing Then Exit Sub
    Application.DisplayAlerts = False
    sh.Delete
    Application.DisplayAlerts = True
End Sub

' 지정한 열에서 데이터가 있는 마지막 행. 없으면 0.
Private Function EX_LastRow(ByVal ws As Worksheet, ByVal col As String) As Long
    Dim c As Range
    Set c = ws.Columns(col).Find(What:="*", After:=ws.Cells(1, col), LookIn:=xlFormulas, LookAt:=xlPart, _
        SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    If Not c Is Nothing Then EX_LastRow = c.Row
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
