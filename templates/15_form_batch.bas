Attribute VB_Name = "EXMacro"
Option Explicit
' ¸í´ÜÀ¸·Î ¸í¼¼¼­ ¿©·¯ Àå ¸¸µé±â - EXMacro·Î ¸¸µç ¸ÅÅ©·Î

' '¸í´Ü'ÀÇ ÁÙ¸¶´Ù '¾ç½Ä' ½ÃÆ®¸¦ º¹»çÇØ, Á¦¸ñ°ú °°Àº ±ÛÀÚ ¿· Ä­À» Ã¤¿î ¸í¼¼¼­¸¦ ÇÑ Àå¾¿ ¸¸µì´Ï´Ù.
Public Sub ¸í´ÜÀ¸·Î_¸í¼¼¼­_¿©·¯_Àå_¸¸µé±â()
    Dim wb As Workbook, ws As Worksheet
    Dim v_Àå¼ö As Variant
    Dim sh1 As Worksheet
    Dim r2 As Long
    Dim last3 As Long

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = EX_Use(wb.ActiveSheet, True)
    Application.ScreenUpdating = False

    If MsgBox("'¸í´Ü'ÀÇ ÁÙ¸¶´Ù ½ÃÆ®¸¦ ¸¸µì´Ï´Ù. Àü¿¡ ¸¸µç °°Àº ÀÌ¸§ÀÇ ½ÃÆ®´Â »õ·Î ¹Ù²ò´Ï´Ù. °è¼ÓÇÒ±î¿ä?", vbYesNo + vbQuestion, "¸í´ÜÀ¸·Î ¸í¼¼¼­ ¿©·¯ Àå ¸¸µé±â") <> vbYes Then GoTo EX_Exit
    v_Àå¼ö = 0
    Set sh1 = EX_Sheet(wb, "¸í´Ü")
    last3 = EX_LastRow(sh1, "A", 2)
    For r2 = 2 To last3
        EX_DeleteSheet wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)
        EX_CopySheet wb, EX_Sheet(wb, "¾ç½Ä"), EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B3").Value = EX_Safe(sh1.Cells(r2, "A").Value)
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B4").Value = EX_Safe(sh1.Cells(r2, "B").Value)
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B5").Value = EX_Safe(sh1.Cells(r2, "C").Value)
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B7").Value = EX_Safe(sh1.Cells(r2, "D").Value)
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B8").Value = EX_Safe(sh1.Cells(r2, "E").Value)
        EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B9").Value = EX_Safe(sh1.Cells(r2, "F").Value)
        EX_Formula EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B10"), "=B7+B8-B9"
        With EX_Sheet(wb, EX_Text(sh1.Cells(r2, "A").Value) & "_" & EX_Text(sh1.Cells(r2, "B").Value)).Range("B7:B10")
            .NumberFormat = "#,##0"
        End With
        v_Àå¼ö = EX_Num(v_Àå¼ö) + 1
    Next r2
    Set ws = EX_Sheet(wb, "¸í´Ü")
    ws.Activate
    MsgBox EX_Text(v_Àå¼ö) & "ÀåÀ» ¸¸µé¾ú½À´Ï´Ù.", vbInformation, "¸í´ÜÀ¸·Î ¸í¼¼¼­ ¿©·¯ Àå ¸¸µé±â"

EX_Exit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox EX_Reason(wb, Err.Number, Err.Description), vbExclamation, "¸í´ÜÀ¸·Î ¸í¼¼¼­ ¿©·¯ Àå ¸¸µé±â"
    Resume EX_Exit
End Sub

' ---------- µµ¿ì¹Ì ÇÔ¼ö ----------

' ÀÌ¸§À¸·Î ½ÃÆ®¸¦ Ã£´Â´Ù. ¾øÀ¸¸é ¾Ë±â ½¬¿î ¿À·ù¸¦ ³½´Ù.
Private Function EX_Sheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Set EX_Sheet = EX_Use(EX_FindSheet(wb, sheetName))
    If EX_Sheet Is Nothing Then Err.Raise vbObjectError + 1, , "'" & sheetName & "' ½ÃÆ®¸¦ Ã£À» ¼ö ¾ø½À´Ï´Ù."
End Function

' ½ÃÆ®¸¦ Ã³À½ ¾µ ¶§ ÇÊÅÍ·Î ¼ûÀº ÇàÀ» ¸ðµÎ º¸ÀÌ°Ô ÇÑ´Ù. ¼ûÀº Çà¿¡´Â °ªÀÌ µé¾î°¡Áö ¾Ê°í Á¤·Ä¡¤º¹»ç¿¡¼­µµ ºüÁö±â ¶§¹®ÀÌ´Ù.
' ¸ÅÅ©·Î¸¦ ½ÃÀÛÇÒ ¶§´Â isStart¸¦ True·Î ÇÑ´Ù. ¸ÅÅ©·Î°¡ °Ç ÇÊÅÍ´Â ±×´ë·Î µÐ´Ù.
Private Function EX_Use(ByVal sh As Object, Optional ByVal isStart As Boolean = False) As Worksheet
    Static used As String
    If isStart Then used = "/"
    If sh Is Nothing Then Exit Function
    If Not TypeOf sh Is Worksheet Then
        Err.Raise vbObjectError + 5, , "Áö±Ý ¿­¸° '" & sh.Name & "'Àº(´Â) Â÷Æ® ½ÃÆ®ÀÔ´Ï´Ù. µ¥ÀÌÅÍ°¡ ÀÖ´Â ½ÃÆ®¸¦ ¿¬ µÚ ´Ù½Ã ½ÇÇàÇÏ¼¼¿ä."
    End If
    Set EX_Use = sh
    If InStr(1, used, "/" & sh.Name & "/", vbTextCompare) = 0 Then
        used = used & sh.Name & "/"
        EX_ShowAll sh
    End If
End Function

' ÇÊÅÍ Á¶°Ç¸¸ Áö¿î´Ù. ÇÊÅÍ ´ÜÃß´Â ±×´ë·Î µÐ´Ù.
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
    Err.Raise vbObjectError + 6, , "'" & ws.Name & "' ½ÃÆ®¿¡ ÇÊÅÍ°¡ °É·Á ÀÖ´Âµ¥ Ç® ¼ö ¾ø½À´Ï´Ù. ÇÊÅÍ¸¦ Á÷Á¢ Áö¿î µÚ ´Ù½Ã ½ÇÇàÇÏ¼¼¿ä."
End Sub

' ÇÊÅÍ·Î ¼ûÀº ÇàÀÌ ÀÖ´Â°¡?
Private Function EX_Filtered(ByVal ws As Worksheet) As Boolean
    Dim lo As ListObject
    EX_Filtered = ws.FilterMode
    For Each lo In ws.ListObjects
        If lo.ShowAutoFilter Then EX_Filtered = EX_Filtered Or lo.AutoFilter.FilterMode
    Next lo
End Function

' ½ÇÆÐÇÑ ±î´ßÀ» ¾Ë±â ½±°Ô Àû´Â´Ù. ExcelÀÇ ¿À·ù´Â ½ÃÆ® º¸È£ ¶§¹®ÀÏ ¶§°¡ ¸¹¾Æ º¸È£µÈ ½ÃÆ®µµ ¾Ë·Á ÁØ´Ù.
Private Function EX_Reason(ByVal wb As Workbook, ByVal errNumber As Long, ByVal errText As String) As String
    Dim sh As Object, names As String
    EX_Reason = "¸ÅÅ©·Î¸¦ ³¡³»Áö ¸øÇß½À´Ï´Ù." & vbLf & errText
    If errNumber <> 1004 Or wb Is Nothing Then Exit Function
    If InStr(errText, "º´ÇÕ") > 0 Then
        EX_Reason = EX_Reason & vbLf & "º´ÇÕµÈ ¼¿ÀÌ ÀÖ½À´Ï´Ù. 'ºóÄ­À» À§ °ªÀ¸·Î Ã¤¿ì±â' ºí·ÏÀ¸·Î º´ÇÕÀ» ¸ÕÀú Ç®¾î º¸¼¼¿ä."
    End If
    If InStr(errText, "¹è¿­ÀÇ ÀÏºÎ") > 0 Then
        EX_Reason = EX_Reason & vbLf & "¼ö½Ä ÇÏ³ª·Î ¿©·¯ Ä­À» Ã¤¿î Ç¥(=FILTER, =UNIQUE µî)´Â Á¤·ÄÇÏ°Å³ª ÇàÀ» Áö¿ï ¼ö ¾ø½À´Ï´Ù. ¼ö½ÄÀÌ °¡Á®¿À´Â ¿øº»À» ¹Ù²Ù°Å³ª, ´Ù¸¥ ½ÃÆ®¿¡ °ª¸¸ º¹»çÇØ ¾²¼¼¿ä."
    End If
    For Each sh In wb.Sheets
        If sh.ProtectContents Then names = names & ", " & sh.Name
    Next sh
    If Len(names) > 0 Then
        EX_Reason = EX_Reason & vbLf & "º¸È£µÈ ½ÃÆ®: " & Mid$(names, 3) & vbLf & "[°ËÅä] ÅÇ¿¡¼­ ½ÃÆ® º¸È£¸¦ ÇØÁ¦ÇÑ µÚ ´Ù½Ã ½ÇÇàÇØ º¸¼¼¿ä."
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

' ¼û±ä ¾ç½Ä ½ÃÆ®¸¦ º¹»çÇØµµ »õ ½ÃÆ®´Â º¸ÀÎ´Ù. (¸Ç µÚ ½ÃÆ®°¡ ¼û°ÜÁ® ÀÖÀ¸¸é º¹»çº»ÀÌ ±× ¾Õ¿¡ »ý±â¹Ç·Î ¼ø¼­·Î Ã£Áö ¾Ê´Â´Ù)
Private Sub EX_CopySheet(ByVal wb As Workbook, ByVal src As Worksheet, ByVal newName As String)
    Dim shown As Long
    If Not EX_FindSheet(wb, newName) Is Nothing Then
        Err.Raise vbObjectError + 2, , "'" & newName & "' ½ÃÆ®°¡ ÀÌ¹Ì ÀÖ½À´Ï´Ù."
    End If
    shown = src.Visible
    If shown <> xlSheetVisible Then src.Visible = xlSheetVisible
    src.Copy After:=wb.Sheets(wb.Sheets.Count)
    ActiveSheet.Name = newName
    If shown <> xlSheetVisible Then src.Visible = shown
End Sub

Private Sub EX_DeleteSheet(ByVal wb As Workbook, ByVal sheetName As String)
    Dim sh As Worksheet
    Set sh = EX_FindSheet(wb, sheetName)
    If sh Is Nothing Then Exit Sub
    Application.DisplayAlerts = False
    sh.Delete
    Application.DisplayAlerts = True
End Sub

' µ¥ÀÌÅÍ°¡ ÀÖ´Â ¸¶Áö¸· Çà(byRow=True) ¶Ç´Â ¿­ ¹øÈ£. ºó ½ÃÆ®´Â 1.
Private Function EX_LastUsed(ByVal ws As Worksheet, ByVal byRow As Boolean) As Long
    EX_LastUsed = EX_Last(ws.Cells, byRow)
    If EX_LastUsed = 0 Then EX_LastUsed = 1
End Function

' col¿­¿¡¼­ topÇàºÎÅÍ µ¥ÀÌÅÍ°¡ ÀÖ´Â ¸¶Áö¸· Çà. ¸Ç ¾Æ·¡ÀÇ ÇÕ°è ÁÙÀº »«´Ù. ¾øÀ¸¸é 0.
Private Function EX_LastRow(ByVal ws As Worksheet, ByVal col As String, ByVal top As Long) As Long
    Dim tbl As Range, key As Range
    Set tbl = EX_Table(ws.Cells(top, col))
    Set key = Intersect(tbl, ws.Columns(col))
    If Not key Is Nothing Then EX_LastRow = EX_Last(key, True)
    If EX_LastRow < top Then EX_LastRow = 0: Exit Function
    EX_LastRow = EX_DataRow(tbl.Resize(EX_LastRow - top + 1))
    Do While EX_LastRow >= top
        If Len(ws.Cells(EX_LastRow, col).Formula) > 0 Then Exit Do
        If Application.WorksheetFunction.CountBlank(ws.Cells(EX_LastRow, col)) = 0 Then Exit Do ' ¼ö½ÄÀÇ °á°ú°¡ Èê·¯³ÑÄ£ Ä­
        EX_LastRow = EX_LastRow - 1
    Loop
End Function

' Ç¥ÀÇ ¸¶Áö¸· µ¥ÀÌÅÍ Çà. ¸Ç ¾Æ·¡ÀÇ ÇÕ°è ÁÙ°ú ±× À§ÀÇ ºó ÇàÀº »«´Ù.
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

' rngÀÌ µç Ç¥¸¦ rngÀÇ Ã¹ ÇàºÎÅÍ ¸¶Áö¸· Çà±îÁö µ¹·ÁÁØ´Ù. ½ÃÆ®¿¡ Ç¥°¡ ÇÏ³ª¸é ¸ðµç ¿­ÀÌ°í, ºó ¿­À» »çÀÌ¿¡ µÎ°í ±æÀÌ°¡ ´Ù¸¥ Ç¥°¡ ³ª¶õÈ÷ ÀÖÀ¸¸é rngÀÇ ¿­ÀÌ µç Ç¥¸¸ÀÌ´Ù.
' rngÀÇ ¿­ÀÌ ºñ¾úÀ¸¸é ¿ÞÂÊÀÇ °¡±î¿î Ç¥¸¦ µû¸¥´Ù. Ç¥°¡ ¾Æ´Ñ µ¢¾î¸®(EX_TableRows)¿Í ±æÀÌ°¡ ºñ½ÁÇÑ µ¢¾î¸®(EX_Apart)´Â ºó ¿­·Î ³ª´² ²Ù¹Î ÇÑ Ç¥·Î º»´Ù.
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
        ' Á¦¸ñ¸¸ ÀÖ°í ºñ¾î ÀÖ´Â ¿­¿¡¼­ ²÷±âÁö ¾Ê°Ô ¹Ù·Î À­ÁÙµµ º»´Ù.
        If Not used(c) And rng.Row > 1 Then used(c) = Not IsEmpty(all.Cells(0, c).Value2)
    Next c
    a = rng.Column
    b = Application.WorksheetFunction.Min(width, a + rng.Columns.Count - 1)
    For c = a To b
        If used(c) Then k = c
    Next c
    For c = a To k ' rng¿¡ µç ¿­Àº ¸ðµÎ ÇÑ Ç¥´Ù.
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

' ³ª¶õÇÑ µÎ µ¢¾î¸®°¡ ¼­·Î ´Ù¸¥ Ç¥ÀÎ°¡? ÇÏ³ª°¡ Ctrl+T·Î ¸¸µç Ç¥ÀÌ°Å³ª, µÑ ´Ù Ç¥ÀÌ°í ÇÕ°è ÁÙÀ» ³Ö°í ¼¼µç »©°í ¼¼µç ±æÀÌ°¡ µÎ Çà ÀÌ»ó, 10% ³Ñ°Ô ´Þ¶ó¾ß ÇÑ´Ù.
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

' ÀÌ¾îÁø ¿­µéÀÌ Ç¥¸é Çà ¼ö, ¾Æ´Ï¸é 0. µÎ ¿­ ÀÌ»óÀÌ°í Àý¹ÝÀÌ ³Ñ´Â Çà¿¡ °ªÀÌ ÀÖ¾î¾ß Ç¥´Ù. totals°¡ False¸é ¸Ç ¾Æ·¡ÀÇ ÇÕ°è ÁÙÀº »©°í ¼¾´Ù.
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

' Ç¥ÀÇ ÇÑ ÇàÀÌ ÇÕ°è ÁÙÀÌ¸é ±× Á¾·ù(ÇÕ°è, ¼Ò°è, Æò±Õ µûÀ§)¸¦ µ¹·ÁÁØ´Ù. '7¿ù ÇÕ°è'Ã³·³ ¾Õ¿¡ ´Ù¸¥ ¸»ÀÌ ºÙ¾úÀ¸¸é '~ÇÕ°è'´Ù.
' Ã¹ Ä­¿¡ ±×·± ÀÌ¸§ÀÌ ÀÖ°Å³ª, µÚÀÇ Ä­¿¡ 'ÇÕ°è' µûÀ§¸¸ ÀûÇô ÀÖ°í ¼ýÀÚµµ µç ÇàÀÌ´Ù. Ç¥(Ctrl+T)ÀÇ ¿ä¾à ÇàÀº ÀÌ¸§°ú »ó°ü¾øÀÌ ÇÕ°è ÁÙÀÌ´Ù.
Private Function EX_TotalName(ByVal line As Range) As String
    Dim lo As ListObject, data As Variant, c As Long, t As String, found As String, later As Boolean, isNumber As Boolean, filled As Boolean, gap As Boolean
    For Each lo In line.Worksheet.ListObjects
        If lo.ShowTotals Then If Not Intersect(lo.TotalsRowRange, line) Is Nothing Then EX_TotalName = "ÇÕ°è": Exit Function
    Next lo
    data = line.Resize(, line.Columns.Count + 1).Value2
    For c = 1 To UBound(data, 2)
        t = ""
        If VarType(data(1, c)) = vbDouble Then filled = later: isNumber = True: later = True
        If VarType(data(1, c)) = vbString Then t = Trim$(data(1, c))
        If Len(t) > 0 Then
            If Left$(found, 1) = "?" Then Exit Function ' 'È¸ÀÇ ¿ä¾à'Ã³·³ ´Ù¸¥ ±ÛÀÚµµ ÀÖ´Â ÇàÀº ÇÕ°è ÁÙÀÌ ¾Æ´Ï´Ù.
            ' ¼ýÀÚ°¡ µç Çà¿¡¼­ ºóÄ­À» µÎ°í ¶³¾îÁ® ÀÖ´Â 'ÇÕ°è'´Â Ç¥ ¿·¿¡ µû·Î ÀûÀº °ÍÀÌ´Ù.
            If Len(found) = 0 And Not (filled And gap) Then found = EX_TotalWord(t, later)
            If Len(found) > 0 And Not later And Left$(found, 1) <> "?" Then EX_TotalName = found: Exit Function
            later = True
        End If
        gap = Len(t) = 0 And (VarType(data(1, c)) = vbEmpty Or VarType(data(1, c)) = vbString)
    Next c
    If isNumber Then EX_TotalName = Replace(found, "?", "~")
End Function

' ÇÕ°è ÁÙÀÇ ÀÌ¸§ÀÌ¸é ±× Á¾·ù¸¦ µ¹·ÁÁØ´Ù. 'ÇÕ°è(¿ø)'Àº 'ÇÕ°è', '7¿ù ÇÕ°è'´Â '~ÇÕ°è', ºÐ¸íÇÏÁö ¾ÊÀº '¼öÀÔ °è'¿Í 'ºÎ»ê ¿ä¾à'Àº '?°è'¿Í '?¼Ò°è'´Ù.
' exact¸é 'ÇÕ°è'Ã³·³ ±× ¸»¸¸ ÀûÀº °Í¸¸ º»´Ù.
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
        If InStr("/ÇÕ°è/ÃÑ°è/ÃÑÇÕ°è/¼Ò°è/°è/´©°è/total/subtotal/grandtotal/", "/" & t & "/") > 0 Then EX_TotalWord = t
        Exit Function
    End If
    If " " & s Like "* [»ê¼ö¿°ºÒÅºÁú±ÔÈ¿¿ä¿øºñ]¼Ò°è" Then Exit Function ' »ê¼Ò°è, ¿°¼Ò°è µûÀ§´Â ¹°ÁúÀÇ ÀÌ¸§ÀÌ´Ù.
    For Each word In Array("ÃÑÇÕ°è", "ÇÕ°è", "ÃÑ°è", "¼Ò°è", "´©°è", "Æò±Õ", "grandtotal", "subtotal", "total", "average")
        For Each tail In Array("", "±Ý¾×", "¾×")
            If t Like "*" & word & tail Then EX_TotalWord = IIf(t = word & tail, "", "~") & word: Exit Function
        Next tail
    Next word
    If InStr("/°è/ÃÑ¾×/ÃÑ±Ý¾×/ÃÖ´ñ°ª/ÃÖ¼Ú°ª/ÃÖ´ë°ª/ÃÖ¼Ò°ª/", "/" & t & "/") > 0 Then EX_TotalWord = t: Exit Function
    ' 'È¸ °è'Ã³·³ ¶ç¾î ¾´ ³¹¸»Àº ÇÕ°è°¡ ¾Æ´Ï´Ù. '¿ä¾à'Àº ExcelÀÇ ºÎºÐÇÕÀÌ Àû´Â´Ù.
    If s Like "*[! ][! ] °è" Then EX_TotalWord = "?°è"
    If s Like "*? ¿ä¾à" Then EX_TotalWord = "?¼Ò°è"
End Function

' ¹üÀ§¿¡¼­ °ªÀÌ ÀÖ´Â ¸¶Áö¸· Çà ¶Ç´Â ¿­ÀÇ ¹øÈ£. ¾øÀ¸¸é 0.
Private Function EX_Last(ByVal rng As Range, ByVal byRow As Boolean) As Long
    Dim c As Range, kind As Variant, i As Long, n As Long
    ' ¼ö½Ä ÇÏ³ªÀÇ °á°ú°¡ Èê·¯³ÑÄ£ Ä­Àº °ªÀ¸·Î¸¸, ¼ûÀº Ä­°ú ºó ±ÛÀÚ¸¦ ³½ ¼ö½ÄÀº ¼ö½ÄÀ¸·Î¸¸ Ã£À» ¼ö ÀÖ´Ù.
    For Each kind In Array(xlValues, xlFormulas)
        Set c = rng.Find(What:="*", After:=rng.Cells(1, 1), LookIn:=kind, LookAt:=xlPart, _
            SearchOrder:=IIf(byRow, xlByRows, xlByColumns), SearchDirection:=xlPrevious, MatchCase:=False)
        If Not c Is Nothing Then i = IIf(byRow, c.Row, c.Column)
        If i > EX_Last Then EX_Last = i
    Next kind
    If Not EX_Filtered(rng.Worksheet) Then Exit Function
    ' Find´Â ÇÊÅÍ·Î ¼ûÀº ÇàÀ» °Ç³Ê¶Ù¹Ç·Î ±× µÚ¿¡ °ªÀÌ ´õ ÀÖ´ÂÁö ³¡¿¡¼­ºÎÅÍ º»´Ù.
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

' °ªÀ» ±ÛÀÚ·Î ¹Ù²Û´Ù. ³¯Â¥´Â yyyy-mm-dd Çü½Ä.
Private Function EX_Text(ByVal v As Variant) As String
    If IsError(v) Then
        EX_Text = "#¿À·ù"
    ElseIf VarType(v) = vbDate Then
        EX_Text = Format$(v, IIf(CDbl(v) = Int(CDbl(v)), "yyyy-mm-dd", "yyyy-mm-dd hh:nn"))
    ElseIf VarType(v) = vbBoolean Then
        EX_Text = IIf(v, "TRUE", "FALSE")
    Else
        EX_Text = CStr(v)
    End If
End Function

' °è»ê¿¡ ¾µ ¼ýÀÚ·Î ¹Ù²Û´Ù. ºó °ªÀº 0, ³¯Â¥´Â ±×´ë·Î µÐ´Ù.
Private Function EX_Num(ByVal v As Variant) As Variant
    If IsError(v) Then Err.Raise vbObjectError + 3, , "¿À·ù °ªÀÌ µç ¼¿Àº °è»êÇÒ ¼ö ¾ø½À´Ï´Ù."
    If VarType(v) = vbDate Then
        EX_Num = v
    ElseIf Len(Trim$(CStr(v))) = 0 Then
        EX_Num = 0#
    ElseIf IsNumeric(v) Then
        EX_Num = CDbl(v)
    Else
        Err.Raise vbObjectError + 3, , "'" & CStr(v) & "'Àº(´Â) ¼ýÀÚ°¡ ¾Æ´Õ´Ï´Ù."
    End If
End Function

' "00123", "50%", "=¡¦" °°Àº ±ÛÀÚ°¡ ¼ýÀÚ¡¤³¯Â¥¡¤¼ö½ÄÀ¸·Î ¹Ù²îÁö ¾Ê°Ô º¸È£ÇÑ´Ù.
Private Function EX_Safe(ByVal v As Variant) As Variant
    EX_Safe = v
    If VarType(v) <> vbString Then Exit Function
    ' ¸¹Àº Ä­¿¡ ¾²¹Ç·Î °¡º­¿î °Ë»çºÎÅÍ ÇÑ´Ù.
    If Not v Like "[=+@'#-]*" Then
        If v Like "*#*" Then
            If v Like "*[A-Za-z°¡-ÆR]*" Then If Not IsNumeric(v) Then If Not IsDate(v) Then Exit Function
        ElseIf Len(v) < 4 Or Len(v) > 5 Then
            Exit Function
        ElseIf LCase$(v) <> "true" And LCase$(v) <> "false" Then
            Exit Function
        End If
    End If
    EX_Safe = "'" & v
End Function

' ¼ö½ÄÀ» ³Ö´Â´Ù. ÅØ½ºÆ® Çü½ÄÀÎ Ä­¿¡¼­´Â ¼ö½ÄÀÌ °è»êµÇÁö ¾Ê°í ±ÛÀÚ·Î ³²À¸¹Ç·Î ¸ÕÀú Ç¬´Ù.
Private Sub EX_Formula(ByVal rng As Range, ByVal f As String, Optional ByVal numFormat As String)
    Dim o As Object, c As Range, was As String, over As Boolean
    EX_NotText rng
    On Error GoTo Refused
    rng.Formula = f
    On Error GoTo 0
    ' Microsoft 365¿¡¼­ Formula·Î ³ÖÀº =SUM(IF(A2:A9=¡¦))ÀÌ³ª =UNIQUE(¡¦)¿¡´Â @°¡ ºÙ¾î Ã¹ °ª¸¸ ¼ÀÇÑ´Ù. ±×·± ¼ö½ÄÀº Ä­¿¡ Á÷Á¢ ÀûÀº °ÍÃ³·³ Formula2·Î ³Ö´Â´Ù.
    Set o = rng
    On Error Resume Next ' Excel 2019±îÁö´Â Formula2°¡ ¾ø´Ù.
    was = o.Cells(1, 1).Formula2
    If UBound(Split(was, "@")) > UBound(Split(f, "@")) Then
        o.Formula2 = f
        ' ¿©·¯ Çà¿¡ Ã¤¿ö ¾Æ·¡ Ä­¿¡ ¸·È÷¸é @¸¦ ºÙ¿© Ä­¸¶´Ù °ªÀ» ÇÏ³ª¾¿ µÐ´Ù. Ç¥(Ctrl+T) ¾È¿¡¼­´Â ¿·À¸·Îµµ ³ÑÄ¥ ¼ö ¾ø´Ù.
        For Each c In rng.Cells
            If IsError(c.Value) Then over = (c.Value = CVErr(2045))
            If over Or rng.ListObject Is Nothing Then Exit For
        Next
        If over And (rng.Cells.Count > 1 Or Not rng.ListObject Is Nothing) Then rng.Formula = f
        ' ³ÑÄ£ Ä­¿¡µµ Ç¥½Ã Çü½ÄÀ» ³Ö´Â´Ù.
        Set c = Nothing
        Set c = o.Cells(1, 1).SpillingToRange
        If c Is Nothing Then
        ElseIf rng.Cells.Count = 1 Then
            Set rng = c
        Else
            Set rng = rng.Resize(, c.Columns.Count)
        End If
    End If
    On Error GoTo 0
    ' =A2Ã³·³ Ä­ ÇÏ³ª¸¸ °¡¸®Å°´Â ¼ö½ÄÀº ±× Ä­ÀÇ ÅØ½ºÆ® Çü½Ä±îÁö µû¶ó°£´Ù.
    If numFormat <> "" Then rng.NumberFormat = numFormat Else EX_NotText rng
    Exit Sub
Refused:
    ' º¸È£µÈ ½ÃÆ®Ã³·³ ±î´ßÀ» ¾Ë·Á ÁÖ´Â ¿À·ù´Â ±×´ë·Î º¸ÀÎ´Ù.
    If InStr(Err.Description, "ÀÀ¿ë ÇÁ·Î±×·¥ Á¤ÀÇ ¿À·ù") = 0 Then Err.Raise Err.Number, , Err.Description
    Err.Raise vbObjectError + 13, , "¿Ã¹Ù¸¥ ¼ö½ÄÀÌ ¾Æ´Õ´Ï´Ù: " & f & vbLf & "°ýÈ£¿Í µû¿ÈÇ¥ÀÇ Â¦, ½°Ç¥, ½ÃÆ® ÀÌ¸§À» È®ÀÎÇÏ¼¼¿ä."
End Sub

' ÅØ½ºÆ® Çü½ÄÀÎ Ä­¸¸ ÀÏ¹Ý Çü½ÄÀ¸·Î ¹Ù²Û´Ù. ¼¯¿© ÀÖÀ¸¸é ¹Ý¾¿ ³ª´² Ã£´Â´Ù.
Private Sub EX_NotText(ByVal rng As Range)
    Dim half As Long
    If Not IsNull(rng.NumberFormat) Then
        If rng.NumberFormat = "@" Then rng.NumberFormat = "General"
    ElseIf rng.Columns.Count > 1 Then
        half = rng.Columns.Count \ 2
        EX_NotText rng.Resize(, half)
        EX_NotText rng.Offset(, half).Resize(, rng.Columns.Count - half)
    Else
        half = rng.Rows.Count \ 2
        EX_NotText rng.Resize(half)
        EX_NotText rng.Offset(half).Resize(rng.Rows.Count - half)
    End If
End Sub
