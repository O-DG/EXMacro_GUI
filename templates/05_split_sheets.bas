Attribute VB_Name = "EXMacro"
Option Explicit
' 지점별 시트 나누기 - EXMacro로 만든 매크로

' 지점(B열) 값마다 시트를 만들어 해당하는 행을 나눠 담습니다.
Public Sub 지점별_시트_나누기()
    Dim wb As Workbook, ws As Worksheet

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet
    Application.ScreenUpdating = False

    If MsgBox("B열 값별로 시트를 나눕니다. 계속할까요?", vbYesNo + vbQuestion, "지점별 시트 나누기") <> vbYes Then GoTo EX_Exit
    EX_SplitByColumn wb, EX_Range(ws, "*"), 2, "지점_"
    MsgBox "시트를 나눴습니다.", vbInformation, "지점별 시트 나누기"

EX_Exit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox "매크로를 끝내지 못했습니다." & vbLf & Err.Description, vbExclamation, "지점별 시트 나누기"
    Resume EX_Exit
End Sub

' ---------- 도우미 함수 ----------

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

' "00123"이나 "=…" 같은 글자가 숫자·수식으로 바뀌지 않게 보호한다.
Private Function EX_Safe(ByVal v As Variant) As Variant
    EX_Safe = v
    If VarType(v) = vbString Then
        If IsNumeric(v) Or IsDate(v) Or v Like "[=+@'-]*" Then EX_Safe = "'" & v
    End If
End Function

' 시트 이름에 쓸 수 없는 글자를 바꾸고 31자로 자른다.
Private Function EX_SheetName(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", "?", "*", "[", "]", ":", "'")
        s = Replace(s, c, "_")
    Next c
    EX_SheetName = Left$(Trim$(s), 31)
End Function

' 첫 행을 제목으로 보고, keyCol 값마다 시트를 만들어 행을 나눠 담는다. 같은 이름의 시트는 비우고 다시 채운다.
Private Sub EX_SplitByColumn(ByVal wb As Workbook, ByVal src As Range, ByVal keyCol As Long, ByVal prefix As String)
    Dim groups As Object, names As Object, data As Variant, out() As Variant, key As Variant, idx As Variant
    Dim i As Long, c As Long, n As Long, sheetName As String, dst As Worksheet
    If src.Rows.Count < 2 Then Exit Sub
    Set groups = CreateObject("Scripting.Dictionary")
    Set names = CreateObject("Scripting.Dictionary")
    data = src.Resize(, src.Columns.Count + 1).Value
    For i = 2 To src.Rows.Count
        If Len(Trim$(EX_Text(data(i, keyCol)))) > 0 Then
            sheetName = EX_SheetName(prefix & Trim$(EX_Text(data(i, keyCol))))
            If StrComp(sheetName, src.Worksheet.Name, vbTextCompare) = 0 Then
                Err.Raise vbObjectError + 4, , "나눌 시트 이름이 원본 시트와 같습니다: " & sheetName
            End If
            If Not groups.Exists(LCase$(sheetName)) Then
                groups.Add LCase$(sheetName), New Collection
                names.Add LCase$(sheetName), sheetName
            End If
            groups(LCase$(sheetName)).Add i
        End If
    Next i
    For Each key In groups.Keys
        ReDim out(0 To groups(key).Count, 1 To src.Columns.Count)
        For c = 1 To src.Columns.Count
            out(0, c) = EX_Safe(data(1, c))
        Next c
        n = 0
        For Each idx In groups(key)
            n = n + 1
            For c = 1 To src.Columns.Count
                out(n, c) = EX_Safe(data(idx, c))
            Next c
        Next idx
        Set dst = EX_AddSheet(wb, names(key), "clear")
        dst.Cells(1, 1).Resize(n + 1, src.Columns.Count).Value = out
        For c = 1 To src.Columns.Count
            dst.Cells(2, c).Resize(n).NumberFormat = src.Cells(2, c).NumberFormat
        Next c
        dst.Columns.AutoFit
    Next key
    src.Worksheet.Activate
End Sub
