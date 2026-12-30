Attribute VB_Name = "EXMacro"
Option Explicit
' PDF로 저장 - EXMacro로 만든 매크로

' 현재 시트를 날짜순으로 정렬한 뒤 오늘 날짜를 붙인 PDF로 저장합니다.
Public Sub PDF로_저장()
    Dim wb As Workbook, ws As Worksheet

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = EX_Use(wb.ActiveSheet, True)
    Application.ScreenUpdating = False

    EX_Sort EX_Data(ws, "*"), Array(1), Array(True), True
    EX_Range(ws, "*").EntireColumn.AutoFit
    EX_ExportPdf wb, ws, ws.Name & "_" & EX_Text(Date), False
    MsgBox "PDF를 저장했습니다: " & ws.Name & "_" & EX_Text(Date) & ".pdf", vbInformation, "PDF로 저장"

EX_Exit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox EX_Reason(wb, Err.Number, Err.Description), vbExclamation, "PDF로 저장"
    Resume EX_Exit
End Sub

' ---------- 도우미 함수 ----------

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

' 데이터가 있는 마지막 행(byRow=True) 또는 열 번호. 빈 시트는 1.
Private Function EX_LastUsed(ByVal ws As Worksheet, ByVal byRow As Boolean) As Long
    EX_LastUsed = EX_Last(ws.Cells, byRow)
    If EX_LastUsed = 0 Then EX_LastUsed = 1
End Function

' 표의 마지막 데이터 행. 맨 아래의 합계 줄과 그 위의 빈 행은 뺀다.
Private Function EX_DataRow(ByVal tbl As Range) As Long
    Dim i As Long
    i = tbl.Rows.Count
    EX_DataRow = tbl.Row + i - 1
    If Len(EX_TotalName(tbl.Rows(i))) = 0 Then Exit Function
    Do While i > 0
        If Len(EX_TotalName(tbl.Rows(i))) = 0 Then If Application.WorksheetFunction.CountA(tbl.Rows(i)) > 0 Then Exit Do
        i = i - 1
    Loop
    EX_DataRow = tbl.Row + i - 1
End Function

' rng이 든 표를 rng의 첫 행부터 마지막 행까지 돌려준다. 시트에 표가 하나면 모든 열이고, 빈 열을 사이에 두고 길이가 다른 표가 나란히 있으면 rng의 열이 든 표만이다.
' rng의 열이 비었으면 왼쪽의 가까운 표를 따른다. 표가 아닌 덩어리(EX_TableRows)와 길이가 비슷한 덩어리(EX_Apart)는 빈 열로 나눠 꾸민 한 표로 본다.
Private Function EX_Table(ByVal rng As Range) As Range
    Dim all As Range, mine As Range, used() As Boolean, lo() As Long, hi() As Long
    Dim width As Long, n As Long, k As Long, c As Long, last As Long, a As Long, b As Long
    width = EX_LastUsed(rng.Worksheet, False)
    last = EX_LastUsed(rng.Worksheet, True)
    If last < rng.Row Then last = rng.Row
    Set all = rng.Worksheet.Cells(rng.Row, 1).Resize(last - rng.Row + 1, width)
    Set EX_Table = all
    ReDim used(0 To width): ReDim lo(1 To width): ReDim hi(1 To width)
    For c = 1 To width
        used(c) = Application.WorksheetFunction.CountA(all.Columns(c)) > 0
        ' 제목만 있고 비어 있는 열에서 끊기지 않게 바로 윗줄도 본다.
        If Not used(c) And rng.Row > 1 Then used(c) = Not IsEmpty(all.Cells(0, c).Value2)
    Next c
    a = rng.Column
    b = Application.WorksheetFunction.Min(width, a + rng.Columns.Count - 1)
    For c = a To b
        If used(c) Then k = c
    Next c
    For c = a To k ' rng에 든 열은 모두 한 표다.
        used(c) = True
    Next c
    k = 1
    For c = 1 To width
        If used(c) And Not used(c - 1) Then n = n + 1: lo(n) = c: If c <= a Then k = n
        If used(c) Then hi(n) = c
    Next c
    If n < 2 Then Exit Function
    Set mine = all.Columns(lo(k)).Resize(, hi(k) - lo(k) + 1)
    For a = k To 2 Step -1
        If EX_Apart(mine, all.Columns(lo(a - 1)).Resize(, hi(a - 1) - lo(a - 1) + 1)) Then Exit For
    Next a
    For b = k To n - 1
        If EX_Apart(mine, all.Columns(lo(b + 1)).Resize(, hi(b + 1) - lo(b + 1) + 1)) Then Exit For
    Next b
    If a = 1 And b = n Then Exit Function
    Set EX_Table = all.Columns(lo(a)).Resize(, hi(b) - lo(a) + 1)
    Set EX_Table = EX_Table.Resize(EX_Last(EX_Table, True) - rng.Row + 1)
End Function

' 나란한 두 덩어리가 서로 다른 표인가? 하나가 Ctrl+T로 만든 표이거나, 둘 다 표이고 합계 줄을 넣고 세든 빼고 세든 길이가 두 행 이상, 10% 넘게 달라야 한다.
Private Function EX_Apart(ByVal p As Range, ByVal q As Range) As Boolean
    Dim lo As ListObject, totals As Variant, m As Long, n As Long
    EX_Apart = True
    For Each lo In p.Worksheet.ListObjects
        If Not Intersect(lo.Range, Union(p.Rows(1), q.Rows(1))) Is Nothing Then Exit Function
    Next lo
    EX_Apart = False
    For Each totals In Array(True, False)
        m = EX_TableRows(p, totals)
        n = EX_TableRows(q, totals)
        If m = 0 Or n = 0 Or Abs(m - n) < 2 Or Abs(m - n) * 10 <= IIf(m > n, m, n) Then Exit Function
    Next totals
    EX_Apart = True
End Function

' 이어진 열들이 표면 행 수, 아니면 0. 두 열 이상이고 절반이 넘는 행에 값이 있어야 표다. totals가 False면 맨 아래의 합계 줄은 빼고 센다.
Private Function EX_TableRows(ByVal part As Range, ByVal totals As Boolean) As Long
    Dim c As Range, first As Long, last As Long, most As Long
    If part.Columns.Count < 2 Then Exit Function
    last = EX_Last(part, True) - part.Row + 1
    If last < 1 Then Exit Function
    With Application.WorksheetFunction
        first = 1
        Do While .CountA(part.Rows(first)) = 0
            first = first + 1
        Loop
        For Each c In part.Columns
            most = .Max(most, .CountA(c))
        Next c
    End With
    If most * 2 <= last - first Then Exit Function
    If Not totals Then last = EX_DataRow(part.Resize(last)) - part.Row + 1
    EX_TableRows = last
End Function

' 표의 한 행이 합계 줄이면 그 종류(합계, 소계, 평균 따위)를 돌려준다. '7월 합계'처럼 앞에 다른 말이 붙었으면 '~합계'다.
' 첫 칸에 그런 이름이 있거나, 뒤의 칸에 '합계' 따위만 적혀 있고 숫자도 든 행이다. 표(Ctrl+T)의 요약 행은 이름과 상관없이 합계 줄이다.
Private Function EX_TotalName(ByVal line As Range) As String
    Dim lo As ListObject, data As Variant, c As Long, t As String, found As String, later As Boolean, isNumber As Boolean, filled As Boolean, gap As Boolean
    For Each lo In line.Worksheet.ListObjects
        If lo.ShowTotals Then If Not Intersect(lo.TotalsRowRange, line) Is Nothing Then EX_TotalName = "합계": Exit Function
    Next lo
    data = line.Resize(, line.Columns.Count + 1).Value2
    For c = 1 To UBound(data, 2)
        t = ""
        If VarType(data(1, c)) = vbDouble Then filled = later: isNumber = True: later = True
        If VarType(data(1, c)) = vbString Then t = Trim$(data(1, c))
        If Len(t) > 0 Then
            If Left$(found, 1) = "?" Then Exit Function ' '회의 요약'처럼 다른 글자도 있는 행은 합계 줄이 아니다.
            ' 숫자가 든 행에서 빈칸을 두고 떨어져 있는 '합계'는 표 옆에 따로 적은 것이다.
            If Len(found) = 0 And Not (filled And gap) Then found = EX_TotalWord(t, later)
            If Len(found) > 0 And Not later And Left$(found, 1) <> "?" Then EX_TotalName = found: Exit Function
            later = True
        End If
        gap = Len(t) = 0 And (VarType(data(1, c)) = vbEmpty Or VarType(data(1, c)) = vbString)
    Next c
    If isNumber Then EX_TotalName = Replace(found, "?", "~")
End Function

' 합계 줄의 이름이면 그 종류를 돌려준다. '합계(원)'은 '합계', '7월 합계'는 '~합계', 분명하지 않은 '수입 계'와 '부산 요약'은 '?계'와 '?소계'다.
' exact면 '합계'처럼 그 말만 적은 것만 본다.
Private Function EX_TotalWord(ByVal s As String, ByVal exact As Boolean) As String
    Dim t As String, word As Variant, tail As Variant
    If Len(s) > 60 Then Exit Function
    For Each word In Array(vbCr, vbLf, vbTab, ChrW(160), ChrW(12288))
        s = Replace(s, word, " ")
    Next word
    s = LCase$(Application.WorksheetFunction.Trim(Replace(Replace(s, ":", ""), ChrW(65306), "")))
    If Not exact And s Like "*(*)" Then s = RTrim$(Left$(s, InStrRev(s, "(") - 1))
    t = Replace(s, " ", "")
    If Len(t) = 0 Or Len(t) > 20 Then Exit Function
    If exact Then
        If InStr("/합계/총계/총합계/소계/계/누계/total/subtotal/grandtotal/", "/" & t & "/") > 0 Then EX_TotalWord = t
        Exit Function
    End If
    If " " & s Like "* [산수염불탄질규효요원비]소계" Then Exit Function ' 산소계, 염소계 따위는 물질의 이름이다.
    For Each word In Array("총합계", "합계", "총계", "소계", "누계", "평균", "grandtotal", "subtotal", "total", "average")
        For Each tail In Array("", "금액", "액")
            If t Like "*" & word & tail Then EX_TotalWord = IIf(t = word & tail, "", "~") & word: Exit Function
        Next tail
    Next word
    If InStr("/계/총액/총금액/최댓값/최솟값/최대값/최소값/", "/" & t & "/") > 0 Then EX_TotalWord = t: Exit Function
    ' '회 계'처럼 띄어 쓴 낱말은 합계가 아니다. '요약'은 Excel의 부분합이 적는다.
    If s Like "*[! ][! ] 계" Then EX_TotalWord = "?계"
    If s Like "*? 요약" Then EX_TotalWord = "?소계"
End Function

' 범위에서 값이 있는 마지막 행 또는 열의 번호. 없으면 0.
Private Function EX_Last(ByVal rng As Range, ByVal byRow As Boolean) As Long
    Dim c As Range, kind As Variant, i As Long, n As Long
    ' 수식 하나의 결과가 흘러넘친 칸은 값으로만, 숨은 칸과 빈 글자를 낸 수식은 수식으로만 찾을 수 있다.
    For Each kind In Array(xlValues, xlFormulas)
        Set c = rng.Find(What:="*", After:=rng.Cells(1, 1), LookIn:=kind, LookAt:=xlPart, _
            SearchOrder:=IIf(byRow, xlByRows, xlByColumns), SearchDirection:=xlPrevious, MatchCase:=False)
        If Not c Is Nothing Then i = IIf(byRow, c.Row, c.Column)
        If i > EX_Last Then EX_Last = i
    Next kind
    If Not EX_Filtered(rng.Worksheet) Then Exit Function
    ' Find는 필터로 숨은 행을 건너뛰므로 그 뒤에 값이 더 있는지 끝에서부터 본다.
    With rng.Worksheet
        n = IIf(byRow, .UsedRange.Row + .UsedRange.Rows.Count, .UsedRange.Column + .UsedRange.Columns.Count) - 1
        For i = n To EX_Last + 1 Step -1
            If byRow Then Set c = Intersect(rng, .Rows(i)) Else Set c = Intersect(rng, .Columns(i))
            If Not c Is Nothing Then
                If Application.WorksheetFunction.CountA(c) > 0 Then EX_Last = i: Exit Function
            End If
        Next i
    End With
End Function

' "*"는 전체 데이터, "A2:D"처럼 끝 행이 없으면 그 표의 마지막 행까지로 바꾼다. by를 적으면 그 칸이 든 표를 따른다.
Private Function EX_Range(ByVal ws As Worksheet, ByVal addr As String, Optional ByVal by As String) As Range
    If addr = "*" Then
        Set EX_Range = ws.Range(ws.Cells(1, 1), ws.Cells(EX_LastUsed(ws, True), EX_LastUsed(ws, False)))
    ElseIf addr Like "*:*" And Not addr Like "*#" Then
        Set EX_Range = ws.Range(addr & ws.Range(Split(addr, ":")(0)).Row)
        If Len(by) = 0 Then by = EX_Range.Address
        Set EX_Range = EX_Range.Resize(EX_Table(ws.Range(by)).Rows.Count)
    Else
        Set EX_Range = ws.Range(addr)
    End If
End Function

' EX_Range에서 맨 아래의 합계 줄을 뺀 범위. 합계 줄까지 데이터로 보면 합계가 두 배가 되고 정렬할 때 섞인다. 끝 행을 적은 범위는 그대로 쓴다.
Private Function EX_Data(ByVal ws As Worksheet, ByVal addr As String, Optional ByVal by As String) As Range
    Dim n As Long
    Set EX_Data = EX_Range(ws, addr, by)
    If addr Like "*#" Then Exit Function
    If Len(by) = 0 Then by = EX_Data.Address
    n = EX_DataRow(EX_Table(ws.Range(by))) - EX_Data.Row + 1
    Set EX_Data = EX_Data.Resize(IIf(n < 1, 1, n))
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

' 열이 여러 개면 앞에 적은 열이 먼저다. up은 열마다 오름차순인지다. 숨은 행은 정렬에서 빠져 순서가 어긋나므로 먼저 모두 보이게 한다.
Private Sub EX_Sort(ByVal rng As Range, ByVal cols As Variant, ByVal up As Variant, ByVal header As Boolean)
    Dim i As Long
    EX_ShowAll rng.Worksheet
    rng.EntireRow.Hidden = False
    For i = UBound(cols) To 0 Step -1
        rng.Sort Key1:=rng.Columns(cols(i)), Order1:=IIf(up(i), xlAscending, xlDescending), _
            Header:=IIf(header, xlYes, xlNo), Orientation:=xlTopToBottom
    Next i
End Sub

' 문서가 든 폴더. OneDrive 문서는 인터넷 주소로 나오므로 이 컴퓨터에 동기화된 폴더를 찾는다. 모르면 빈 글자.
Private Function EX_Folder(ByVal wb As Workbook) As String
    Dim part() As String, root As Variant, path As String, found As String, i As Long, k As Long
    If Not LCase$(wb.Path) Like "http*" Then EX_Folder = wb.Path: Exit Function
    part = Split(Replace(wb.Path, "%20", " "), "/")
    On Error Resume Next
    For Each root In Array(Environ$("OneDriveConsumer"), Environ$("OneDriveCommercial"), Environ$("OneDrive"))
        ' 주소 앞부분(서버, 계정)의 길이는 서비스마다 다르므로 하나씩 줄이며 문서가 있는 곳을 찾는다.
        For i = 3 To UBound(part) + 1
            path = root
            For k = i To UBound(part)
                path = path & "\" & part(k)
            Next k
            found = ""
            If Len(root) > 0 Then found = Dir$(path & "\" & wb.Name)
            If Len(found) > 0 Then EX_Folder = path: Exit Function
        Next i
    Next root
End Function

' 문서와 같은 폴더에 PDF로 저장한다. 열이 여러 쪽으로 나뉘지 않게 너비를 한 쪽에 맞추고, 저장한 뒤 쪽 설정을 되돌린다.
Private Sub EX_ExportPdf(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal fileName As String, ByVal landscape As Boolean)
    Dim path As String, zoom As Variant, turn As Variant, shown As Long, errNumber As Long, errText As String
    path = EX_OutPath(wb, fileName, "pdf")
    shown = ws.Visible
    ' 프린터가 없으면 쪽 설정을 바꿀 수 없다. 그때는 지금 설정대로 저장한다.
    On Error Resume Next
    If shown <> xlSheetVisible Then ws.Visible = xlSheetVisible
    zoom = ws.PageSetup.Zoom
    turn = ws.PageSetup.Orientation
    If VarType(zoom) <> vbBoolean Then
        ws.PageSetup.Zoom = False
        ws.PageSetup.FitToPagesWide = 1
        ws.PageSetup.FitToPagesTall = False
    End If
    If landscape Then ws.PageSetup.Orientation = xlLandscape
    Err.Clear
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=path, OpenAfterPublish:=False
    errNumber = Err.Number
    errText = Err.Description
    If VarType(zoom) <> vbBoolean Then ws.PageSetup.Zoom = zoom
    If landscape Then ws.PageSetup.Orientation = turn
    If shown <> xlSheetVisible Then ws.Visible = shown
    On Error GoTo 0
    If errNumber <> 0 Then Err.Raise errNumber, , "PDF를 저장하지 못했습니다: " & path & vbLf & errText
End Sub

' 만든 파일을 둘 경로: 문서와 같은 폴더. 저장한 적 없는 문서면 기본 문서 폴더. 이름에 쓸 수 없는 글자는 바꾼다.
Private Function EX_OutPath(ByVal wb As Workbook, ByVal fileName As String, ByVal ext As String) As String
    Dim folder As String, c As Variant
    folder = EX_Folder(wb)
    If Len(folder) = 0 Then folder = Application.DefaultFilePath
    For Each c In Array("\", "/", "?", "*", ":", "<", ">", "|", """")
        fileName = Replace(fileName, c, "_")
    Next c
    EX_OutPath = folder & Application.PathSeparator & Trim$(fileName) & "." & ext
End Function
