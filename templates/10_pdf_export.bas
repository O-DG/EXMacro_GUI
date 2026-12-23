Attribute VB_Name = "EXMacro"
Option Explicit
' PDF로 저장 - EXMacro로 만든 매크로

' 현재 시트를 날짜순으로 정렬한 뒤 오늘 날짜를 붙인 PDF로 저장합니다.
Public Sub PDF로_저장()
    Dim wb As Workbook, ws As Worksheet

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet
    Application.ScreenUpdating = False

    With EX_Range(ws, "*")
        .Sort Key1:=.Columns(1), Order1:=xlAscending, Header:=xlYes, Orientation:=xlTopToBottom
    End With
    EX_Range(ws, "*").EntireColumn.AutoFit
    EX_ExportPdf wb, ws, "판매보고서_" & Format$(Date, "yyyy-mm-dd")
    MsgBox "PDF를 저장했습니다: 판매보고서_" & Format$(Date, "yyyy-mm-dd") & ".pdf", vbInformation, "PDF로 저장"

EX_Exit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox "매크로를 끝내지 못했습니다." & vbLf & Err.Description, vbExclamation, "PDF로 저장"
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

' 문서와 같은 폴더에 저장한다. 저장한 적 없거나 온라인 문서면 기본 문서 폴더에 저장한다.
Private Sub EX_ExportPdf(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal fileName As String)
    Dim folder As String, c As Variant
    folder = wb.Path
    If Len(folder) = 0 Or LCase$(Left$(folder, 4)) = "http" Then folder = Application.DefaultFilePath
    For Each c In Array("\", "/", "?", "*", ":", "<", ">", "|", """")
        fileName = Replace(fileName, c, "_")
    Next c
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=folder & Application.PathSeparator & fileName & ".pdf", _
        OpenAfterPublish:=False
End Sub
