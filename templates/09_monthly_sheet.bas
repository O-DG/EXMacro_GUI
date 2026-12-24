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
    Set ws = EX_Use(wb.ActiveSheet, True)
    Application.ScreenUpdating = False

    ans1 = InputBox("어느 달의 시트를 만들까요? (예: 2026-02)", "월별 시트 만들기", EX_Format(Date, "yyyy-mm"))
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
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox EX_Reason(wb, Err.Number, Err.Description), vbExclamation, "월별 시트 만들기"
    Resume EX_Exit
End Sub

' ---------- 도우미 함수 ----------

' 이름으로 시트를 찾는다. 없으면 알기 쉬운 오류를 낸다.
Private Function EX_Sheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Set EX_Sheet = EX_Use(EX_FindSheet(wb, sheetName))
    If EX_Sheet Is Nothing Then Err.Raise vbObjectError + 1, , "'" & sheetName & "' 시트를 찾을 수 없습니다."
End Function

' 시트를 처음 쓸 때 필터로 숨은 행을 모두 보이게 한다. 숨은 행에는 값이 들어가지 않고 정렬·복사에서도 빠지기 때문이다.
' 매크로를 시작할 때는 isStart를 True로 한다. 매크로가 건 필터는 그대로 둔다.
Private Function EX_Use(ByVal sh As Object, Optional ByVal isStart As Boolean = False) As Worksheet
    Static used As String
    If isStart Then used = "/"
    If sh Is Nothing Then Exit Function
    If Not TypeOf sh Is Worksheet Then
        Err.Raise vbObjectError + 5, , "지금 열린 '" & sh.Name & "'은(는) 차트 시트입니다. 데이터가 있는 시트를 연 뒤 다시 실행하세요."
    End If
    Set EX_Use = sh
    If InStr(1, used, "/" & sh.Name & "/", vbTextCompare) = 0 Then
        used = used & sh.Name & "/"
        EX_ShowAll sh
    End If
End Function

' 필터 조건만 지운다. 필터 단추는 그대로 둔다.
Private Sub EX_ShowAll(ByVal ws As Worksheet)
    Dim lo As ListObject
    If Not EX_Filtered(ws) Then Exit Sub
    On Error GoTo Locked
    If ws.AutoFilterMode Then
        If ws.AutoFilter.FilterMode Then ws.AutoFilter.ShowAllData
    End If
    For Each lo In ws.ListObjects
        If lo.ShowAutoFilter Then
            If lo.AutoFilter.FilterMode Then lo.AutoFilter.ShowAllData
        End If
    Next lo
    If ws.FilterMode Then ws.ShowAllData
    Exit Sub
Locked:
    Err.Raise vbObjectError + 6, , "'" & ws.Name & "' 시트에 필터가 걸려 있는데 풀 수 없습니다. 필터를 직접 지운 뒤 다시 실행하세요."
End Sub

' 필터로 숨은 행이 있는가?
Private Function EX_Filtered(ByVal ws As Worksheet) As Boolean
    Dim lo As ListObject
    EX_Filtered = ws.FilterMode
    For Each lo In ws.ListObjects
        If lo.ShowAutoFilter Then EX_Filtered = EX_Filtered Or lo.AutoFilter.FilterMode
    Next lo
End Function

' 실패한 까닭을 알기 쉽게 적는다. Excel의 오류는 시트 보호 때문일 때가 많아 보호된 시트도 알려 준다.
Private Function EX_Reason(ByVal wb As Workbook, ByVal errNumber As Long, ByVal errText As String) As String
    Dim sh As Object, names As String
    EX_Reason = "매크로를 끝내지 못했습니다." & vbLf & errText
    If errNumber <> 1004 Or wb Is Nothing Then Exit Function
    If InStr(errText, "병합") > 0 Then
        EX_Reason = EX_Reason & vbLf & "병합된 셀이 있습니다. '빈칸을 위 값으로 채우기' 블록으로 병합을 먼저 풀어 보세요."
    End If
    If InStr(errText, "배열의 일부") > 0 Then
        EX_Reason = EX_Reason & vbLf & "수식 하나로 여러 칸을 채운 표(=FILTER, =UNIQUE 등)는 정렬하거나 행을 지울 수 없습니다. 수식이 가져오는 원본을 바꾸거나, 다른 시트에 값만 복사해 쓰세요."
    End If
    For Each sh In wb.Sheets
        If sh.ProtectContents Then names = names & ", " & sh.Name
    Next sh
    If Len(names) > 0 Then
        EX_Reason = EX_Reason & vbLf & "보호된 시트: " & Mid$(names, 3) & vbLf & "[검토] 탭에서 시트 보호를 해제한 뒤 다시 실행해 보세요."
    End If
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

' 숨긴 양식 시트를 복사해도 새 시트는 보인다. (맨 뒤 시트가 숨겨져 있으면 복사본이 그 앞에 생기므로 순서로 찾지 않는다)
Private Sub EX_CopySheet(ByVal wb As Workbook, ByVal src As Worksheet, ByVal newName As String)
    Dim shown As Long
    If Not EX_FindSheet(wb, newName) Is Nothing Then
        Err.Raise vbObjectError + 2, , "'" & newName & "' 시트가 이미 있습니다."
    End If
    shown = src.Visible
    If shown <> xlSheetVisible Then src.Visible = xlSheetVisible
    src.Copy After:=wb.Sheets(wb.Sheets.Count)
    ActiveSheet.Name = newName
    If shown <> xlSheetVisible Then src.Visible = shown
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

' 숫자나 날짜를 정한 모양의 글자로 바꾼다. 다른 값은 그대로 둔다. (#,##0  000  0.0%  yyyy년 m월 d일  hh:mm  aaa는 요일)
Private Function EX_Format(ByVal v As Variant, ByVal f As String) As String
    Dim n As Double, d As Date, isDay As Boolean, i As Long, k As Long, ch As String, prev As String, t As String
    EX_Format = EX_Text(v)
    If IsEmpty(v) Then Exit Function
    If Not EX_Serial(v, n) Then Exit Function
    isDay = (VarType(v) = vbDate)
    If VarType(v) = vbString Then isDay = v Like "####-##-##*"
    If isDay = (f Like "*[0#]*") Then Exit Function
    If Not isDay Then
        t = Format$(n, f)
        If Not t Like "*[1-9]*" Then t = Replace(t, "-", "")
        EX_Format = t
        Exit Function
    End If
    d = CDate(n)
    EX_Format = ""
    i = 1
    Do While i <= Len(f)
        ch = Mid$(f, i, 1)
        k = 1
        Do While Mid$(f, i + k, 1) = ch
            k = k + 1
        Loop
        Select Case ch
            Case "y": t = Right$(CStr(Year(d)), k)
            Case "m": t = Format$(IIf(prev = "h", Minute(d), Month(d)), String$(k, "0"))
            Case "d": t = Format$(Day(d), String$(k, "0"))
            Case "h": t = Format$(Hour(d), String$(k, "0"))
            Case "s": t = Format$(Second(d), String$(k, "0"))
            Case "a": t = Mid$("일월화수목금토", Weekday(d), 1) & IIf(k = 4, "요일", "")
            Case Else: t = String$(k, ch)
        End Select
        If ch Like "[a-z]" Then prev = ch
        EX_Format = EX_Format & t
        i = i + k
    Loop
End Function

' 숫자나 날짜로 비교할 수 있으면 True와 함께 그 값을 돌려준다. 15자리가 넘는 번호는 끝자리를 잃으므로 글자로 본다.
Private Function EX_Serial(ByVal v As Variant, ByRef n As Double) As Boolean
    If VarType(v) = vbBoolean Then Exit Function
    If VarType(v) = vbString Then
        If IsNumeric(v) Then
            If Len(v) > 15 And Not v Like "*[!0-9]*" Then Exit Function
            n = CDbl(v): EX_Serial = True
        ElseIf v Like "####-##-##*" And IsDate(v) Then
            n = CDbl(CDate(v)): EX_Serial = True
        End If
    ElseIf IsNumeric(v) Or VarType(v) = vbDate Then
        n = CDbl(v): EX_Serial = True
    End If
End Function
