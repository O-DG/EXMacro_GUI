Attribute VB_Name = "EXMacro"
Option Explicit
' 월별 시트 만들기 - EXMacro로 만든 매크로

' '양식' 시트를 복사해 입력한 달의 새 시트를 만들고, 제목과 작성일을 채웁니다.
Public Sub 월별_시트_만들기()
    Dim wb As Workbook, ws As Worksheet
    Dim v_월 As Variant
    Dim ans1 As String

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet
    Application.ScreenUpdating = False

    ans1 = InputBox("어느 달의 시트를 만들까요? (예: 2026-02)", "월별 시트 만들기", "2026-02")
    If StrPtr(ans1) = 0 Then GoTo EX_Exit
    v_월 = ans1
    EX_CopySheet wb, EX_Sheet(wb, "양식"), EX_Text(v_월)
    Set ws = EX_Sheet(wb, EX_Text(v_월))
    ws.Activate
    ws.Range("A1").Value = "업무 보고서 (" & EX_Text(v_월) & ")"
    ws.Range("B2").Value = Date
    With ws.Range("B2")
        .NumberFormat = "yyyy-mm-dd"
    End With
    ws.Range("A5:C20").ClearContents
    MsgBox "'" & EX_Text(v_월) & "' 시트를 만들었습니다.", vbInformation, "월별 시트 만들기"

EX_Exit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox "매크로를 끝내지 못했습니다." & vbLf & Err.Description, vbExclamation, "월별 시트 만들기"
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
