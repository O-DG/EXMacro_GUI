Attribute VB_Name = "EXMacro"
Option Explicit
' ¿Ï·áµÈ Çà ¿Å±â±â - EXMacro·Î ¸¸µç ¸ÅÅ©·Î

' »óÅÂ(D¿­)ÀÌ '¿Ï·á'ÀÎ ÇàÀ» '¿Ï·á' ½ÃÆ® ¸Ç ¾Æ·¡·Î ¿Å±â°í ¿øº»¿¡¼­ Áö¿ó´Ï´Ù. ³¡³­ ÀÏÀ» µû·Î º¸°üÇÒ ¶§ ¾¹´Ï´Ù.
Public Sub ¿Ï·áµÈ_Çà_¿Å±â±â()
    Dim wb As Workbook, ws As Worksheet
    Dim v_°Ç¼ö As Variant

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = EX_Use(wb.ActiveSheet, True)
    Application.ScreenUpdating = False

    v_°Ç¼ö = EX_MatchRows(wb, EX_Data(ws, "*"), Array(4, "=", "¿Ï·á"), False, "¿Ï·á", True, True)
    MsgBox EX_Text(v_°Ç¼ö) & "°ÇÀ» '¿Ï·á' ½ÃÆ®·Î ¿Å°å½À´Ï´Ù.", vbInformation, "¿Ï·áµÈ Çà ¿Å±â±â"

EX_Exit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox EX_Reason(wb, Err.Number, Err.Description), vbExclamation, "¿Ï·áµÈ Çà ¿Å±â±â"
    Resume EX_Exit
End Sub

' ---------- µµ¿ì¹Ì ÇÔ¼ö ----------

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

' ½ÃÆ®¸¦ Ãß°¡ÇÑ´Ù. ÀÌ¹Ì ÀÖÀ¸¸é mode¿¡ µû¶ó ±×´ë·Î ¾²°Å³ª(keep) ºñ¿ì°Å³ª(clear) ¸ØÃá´Ù(error).
Private Function EX_AddSheet(ByVal wb As Workbook, ByVal sheetName As String, ByVal mode As String) As Worksheet
    Dim sh As Worksheet
    Set sh = EX_FindSheet(wb, sheetName)
    If sh Is Nothing Then
        Set sh = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        sh.Name = sheetName
    ElseIf mode = "clear" Then
        sh.Cells.Clear
    ElseIf mode = "error" Then
        Err.Raise vbObjectError + 2, , "'" & sheetName & "' ½ÃÆ®°¡ ÀÌ¹Ì ÀÖ½À´Ï´Ù."
    End If
    Set EX_AddSheet = EX_Use(sh)
End Function

' µ¥ÀÌÅÍ°¡ ÀÖ´Â ¸¶Áö¸· Çà(byRow=True) ¶Ç´Â ¿­ ¹øÈ£. ºó ½ÃÆ®´Â 1.
Private Function EX_LastUsed(ByVal ws As Worksheet, ByVal byRow As Boolean) As Long
    EX_LastUsed = EX_Last(ws.Cells, byRow)
    If EX_LastUsed = 0 Then EX_LastUsed = 1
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

' rowÇàºÎÅÍ nÇà. wholeÀÌ ¾Æ´Ï¸é ÀÌ Ç¥ÀÇ Ä­¸¸ÀÌ´Ù. ¿·¿¡ ÀÖ´Â ´Ù¸¥ Ç¥ÀÇ ÇàÀ» ÇÔ²² Áö¿ì°Å³ª ¹ÐÁö ¾ÊÀ¸·Á¸é EX_Besideº¸´Ù ¾Æ·¡¿¡¼­¸¸ Çà ÀüÃ¼¸¦ ¾´´Ù.
Private Function EX_Line(ByVal tbl As Range, ByVal row As Long, ByVal n As Long, ByVal whole As Boolean) As Range
    Set EX_Line = tbl.Worksheet.Rows(row).Resize(n)
    If Not whole Then Set EX_Line = Intersect(EX_Line, tbl.EntireColumn)
End Function

' Ç¥ÀÇ ¿ÞÂÊ°ú ¿À¸¥ÂÊ ¿­¿¡ °ªÀÌ ÀÖ´Â ¸¶Áö¸· Çà. ¾øÀ¸¸é 0
Private Function EX_Beside(ByVal tbl As Range) As Long
    Dim ws As Worksheet, c As Long, last As Long, right As Long
    Set ws = tbl.Worksheet
    c = tbl.Column + tbl.Columns.Count
    last = EX_LastUsed(ws, False)
    If tbl.Column > 1 Then EX_Beside = EX_Last(ws.Range(ws.Columns(1), ws.Columns(tbl.Column - 1)), True)
    If last >= c Then right = EX_Last(ws.Range(ws.Columns(c), ws.Columns(last)), True)
    If right > EX_Beside Then EX_Beside = right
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

' "*"´Â ÀüÃ¼ µ¥ÀÌÅÍ, "A2:D"Ã³·³ ³¡ ÇàÀÌ ¾øÀ¸¸é ±× Ç¥ÀÇ ¸¶Áö¸· Çà±îÁö·Î ¹Ù²Û´Ù. by¸¦ ÀûÀ¸¸é ±× Ä­ÀÌ µç Ç¥¸¦ µû¸¥´Ù.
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

' EX_Range¿¡¼­ ¸Ç ¾Æ·¡ÀÇ ÇÕ°è ÁÙÀ» »« ¹üÀ§. ÇÕ°è ÁÙ±îÁö µ¥ÀÌÅÍ·Î º¸¸é ÇÕ°è°¡ µÎ ¹è°¡ µÇ°í Á¤·ÄÇÒ ¶§ ¼¯ÀÎ´Ù. ³¡ ÇàÀ» ÀûÀº ¹üÀ§´Â ±×´ë·Î ¾´´Ù.
Private Function EX_Data(ByVal ws As Worksheet, ByVal addr As String, Optional ByVal by As String) As Range
    Dim n As Long
    Set EX_Data = EX_Range(ws, addr, by)
    If addr Like "*#" Then Exit Function
    If Len(by) = 0 Then by = EX_Data.Address
    n = EX_DataRow(EX_Table(ws.Range(by))) - EX_Data.Row + 1
    Set EX_Data = EX_Data.Resize(IIf(n < 1, 1, n))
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

' ¼ýÀÚ³ª ³¯Â¥·Î ºñ±³ÇÒ ¼ö ÀÖÀ¸¸é True¿Í ÇÔ²² ±× °ªÀ» µ¹·ÁÁØ´Ù. 15ÀÚ¸®°¡ ³Ñ´Â ¹øÈ£´Â ³¡ÀÚ¸®¸¦ ÀÒÀ¸¹Ç·Î ±ÛÀÚ·Î º»´Ù.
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

' µÎ °ªÀ» ºñ±³ÇÑ´Ù. ¾çÂÊÀÌ ¼ýÀÚ/³¯Â¥¸é Å©±â·Î, ¾Æ´Ï¸é ´ë¼Ò¹®ÀÚ ±¸ºÐ ¾øÀÌ ±ÛÀÚ·Î ºñ±³ÇÑ´Ù. b°¡ ³¯Â¥»ÓÀÌ¸é aÀÇ ½Ã°¢Àº º¸Áö ¾Ê´Â´Ù.
Private Function EX_Test(ByVal a As Variant, ByVal op As String, ByVal b As Variant) As Boolean
    Dim s As String, t As String, x As Double, y As Double, c As Long, m As Boolean, n As Boolean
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
    If Len(s) > 0 Then
        If t Like "####-##-##" And s Like "####-##-##[ T]*" Then s = Left$(s, 10): a = s
        m = EX_Serial(a, x): n = EX_Serial(b, y)
        If m And n Then
            If CStr(x) <> CStr(y) Then c = Sgn(x - y) ' 0.1 + 0.2¿Í 0.3Àº °°´Ù
        ElseIf m <> n And op Like "[<>]*" And op <> "<>" Then
            Exit Function ' ±ÛÀÚ´Â ¼ýÀÚº¸´Ù Å©Áöµµ ÀÛÁöµµ ¾Ê´Ù
        Else
            c = StrComp(s, t, vbTextCompare)
        End If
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

' dataÀÇ rÇàÀÌ Á¶°Ç¿¡ ¸Â´Â°¡? rules´Â ¿­, ºñ±³, °ªÀ» Â÷·Ê·Î ÀûÀº ¹è¿­ÀÌ°í, either¸é ÇÏ³ª¸¸ ¸Â¾Æµµ µÈ´Ù.
Private Function EX_Meets(ByRef data As Variant, ByVal r As Long, ByRef rules As Variant, ByVal either As Boolean) As Boolean
    Dim i As Long
    For i = 0 To UBound(rules) Step 3
        EX_Meets = EX_Test(data(r, rules(i)), rules(i + 1), rules(i + 2))
        If EX_Meets = either Then Exit Function
    Next i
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

' °ª°ú Ç¥½Ã Çü½ÄÀ» ¿Å±ä´Ù. Å¬¸³º¸µå´Â ´Ù¸¥ ÇÁ·Î±×·¥°ú ÇÔ²² ¾²´Â °÷ÀÌ¶ó °ÅÄ¡Áö ¾Ê´Â´Ù(¿©·¯ ÆÄÀÏÀ» ´Ù·ç¸é ExcelÀÌ ¸ØÃß±âµµ ÇÑ´Ù).
Private Sub EX_Values(ByVal src As Range, ByVal dst As Range)
    Dim data As Variant, r As Long, c As Long
    data = src.Resize(, src.Columns.Count + 1).Value2
    For c = 1 To src.Columns.Count
        For r = 1 To src.Rows.Count
            If VarType(data(r, c)) = vbString Then data(r, c) = EX_Safe(data(r, c))
        Next r
    Next c
    dst.Cells(1, 1).Resize(src.Rows.Count, src.Columns.Count).Value2 = data
    EX_NumberFormat src, dst.Cells(1, 1)
End Sub

' Ç¥½Ã Çü½ÄÀ» ¿Å±ä´Ù. ¼¯¿© ÀÖÀ¸¸é ¹Ý¾¿ ³ª´², °°Àº °Í³¢¸® ÇÑ ¹ø¿¡ Àû´Â´Ù.
Private Sub EX_NumberFormat(ByVal src As Range, ByVal dst As Range)
    Dim half As Long
    If Not IsNull(src.NumberFormat) Then
        dst.Resize(src.Rows.Count, src.Columns.Count).NumberFormat = src.NumberFormat
    ElseIf src.Columns.Count > 1 Then
        half = src.Columns.Count \ 2
        EX_NumberFormat src.Resize(, half), dst
        EX_NumberFormat src.Offset(, half).Resize(, src.Columns.Count - half), dst.Offset(, half)
    Else
        half = src.Rows.Count \ 2
        EX_NumberFormat src.Resize(half), dst
        EX_NumberFormat src.Offset(half).Resize(src.Rows.Count - half), dst.Offset(half)
    End If
End Sub

' Ä­¸¶´Ù ÀûÈù °ªÀÌ³ª ¼ö½ÄÀÇ ¹è¿­. ÇÑ Ä­ÀÌ¾îµµ ¹è¿­ÀÌ µÇ°Ô ÇÑ ¿­À» ´õ ÀÐ´Â´Ù.
' ¼ö½Ä ÇÏ³ªÀÇ °á°ú°¡ Èê·¯³ÑÄ£ Ä­Àº ÀûÈù °ÍÀÌ ¾ø¾îµµ ºóÄ­ÀÌ ¾Æ´Ï°í µ¤¾î¾²¸é ¼ö½ÄÀÌ ±úÁö¹Ç·Î vbNullChar·Î °¡¸°´Ù.
Private Function EX_Written(ByVal rng As Range) As Variant
    Dim data As Variant, r As Long, c As Long
    data = rng.Resize(, rng.Columns.Count + 1).Formula
    If EX_Spill(rng) Then
        For c = 1 To rng.Columns.Count
            For r = 1 To rng.Rows.Count
                If Len(data(r, c)) = 0 Then If EX_Spill(rng.Cells(r, c)) Then data(r, c) = vbNullChar
            Next r
        Next c
    End If
    EX_Written = data
End Function

' ¼ö½Ä ÇÏ³ªÀÇ °á°ú°¡ ¿©·¯ Ä­À¸·Î Èê·¯³ÑÄ£ °÷ÀÌ ÀÖ´Â°¡? Excel 2019±îÁö´Â ±×·± ¼ö½Äµµ HasSpillµµ ¾ø¾î ¿À·ù¸¦ ³Ñ±ä´Ù.
Private Function EX_Spill(ByVal rng As Range) As Boolean
    Dim o As Object
    Set o = rng
    On Error Resume Next
    EX_Spill = IIf(IsNull(o.HasSpill), True, o.HasSpill)
End Function

' ¼ö½Ä ÇÏ³ª·Î ¿©·¯ Ä­À» Ã¤¿î Ç¥¿¡¼­, ±× ¼ö½ÄÀÌ µç ÇàÀ» Áö¿ì¸é Ç¥°¡ ÅëÂ°·Î »ç¶óÁö°í ³ª¸ÓÁö ÇàÀº Áö¿öµµ ´Ù½Ã Ã¤¿öÁø´Ù. ±×·± ÇàÀÌ ÀÖÀ¸¸é ¸ØÃá´Ù.
Private Sub EX_Removable(ByVal tbl As Range, ByRef dead() As Boolean)
    Dim was As Variant, i As Long, c As Long, own As Boolean, first As Boolean
    If Not EX_Spill(tbl) Then Exit Sub
    was = EX_Written(tbl)
    For i = 1 To UBound(dead)
        If dead(i) Then
            own = False
            first = False
            For c = 1 To tbl.Columns.Count
                If Len(was(i, c)) > 0 And was(i, c) <> vbNullChar Then own = True
                If Left$(was(i, c), 1) = "=" Then If EX_Spill(tbl.Cells(i, c)) Then first = True
            Next c
            If first Or Not own Then Err.Raise vbObjectError + 12, , tbl.Row + i - 1 & "ÇàÀº ¼ö½Ä ÇÏ³ª·Î ¿©·¯ Ä­À» Ã¤¿î °÷(=FILTER, =UNIQUE µî)ÀÌ¶ó Áö¿ï ¼ö ¾ø½À´Ï´Ù." & vbLf & _
                "¼ö½ÄÀÌ °¡Á®¿À´Â ¿øº»¿¡¼­ Áö¿ì°Å³ª, ´Ù¸¥ ½ÃÆ®¿¡ °ª¸¸ º¹»çÇØ ¾²¼¼¿ä."
        End If
    Next i
End Sub

' dead(i)°¡ TrueÀÎ ÇàÀ» ¾Æ·¡¿¡¼­ºÎÅÍ ¹­¾î¼­ Áö¿î´Ù. Ç¥(Ctrl+T)°¡ ÀÖÀ¸¸é ÀÌ¾îÁø Çà¸¸ ÇÑ ¹ø¿¡ Áö¿ï ¼ö ÀÖ´Ù. Çà ÀüÃ¼¸¦ Áö¿ì´Â °ÍÀÌ ÈÎ¾À ºü¸£´Ù.
Private Sub EX_DeleteRows(ByVal rng As Range, ByRef dead() As Boolean)
    Dim tbl As Range, line As Range, part As Range, more As Range, i As Long, limit As Long, side As Long
    EX_ShowAll rng.Worksheet
    Set tbl = EX_Table(rng)
    If EX_Gather(tbl, dead) Then Exit Sub
    side = EX_Beside(tbl)
    limit = IIf(rng.Worksheet.ListObjects.Count > 0, 1, 100)
    For i = UBound(dead) To 1 Step -1
        If dead(i) Then
            Set line = EX_Line(tbl, rng.Row + i - 1, 1, rng.Row + i - 1 > side)
            Set more = line
            If Not part Is Nothing Then
                If part.Columns.Count = line.Columns.Count Then Set more = Union(part, line)
                If more.Areas.Count > limit Or part.Columns.Count <> line.Columns.Count Then
                    part.Delete Shift:=xlUp
                    Set more = line
                End If
            End If
            Set part = more
        End If
    Next i
    If Not part Is Nothing Then part.Delete Shift:=xlUp
End Sub

' Áö¿ï ÇàÀÌ ¸¹ÀÌ Èð¾îÁ® ÀÖÀ¸¸é ¸Ç ¾Æ·¡·Î ¸ð¾Æ ÇÑ ¹ø¿¡ Áö¿î´Ù. 10¸¸ Çà¿¡¼­ ¼ö½Ê ÃÊ°¡ 1ÃÊ·Î ÁØ´Ù.
' ³²´Â ÇàÀÇ ¼ø¼­´Â ±×´ë·Î´Ù. ÇàÀ» ¿Å±â¸é ´Þ¶óÁö´Â °ÍÀÌ ÀÖ´Â Ç¥(EX_Movable)¸é ÇÏÁö ¾Ê°í False¸¦ µ¹·ÁÁØ´Ù.
Private Function EX_Gather(ByVal tbl As Range, ByRef dead() As Boolean) As Boolean
    Dim body As Range, mark As Range, order() As Variant, first As Long, n As Long, runs As Long, i As Long
    For i = UBound(dead) To 1 Step -1
        If dead(i) Then
            If first <> i + 1 Then runs = runs + 1
            first = i
            n = n + 1
        End If
    Next i
    If runs < 200 Or tbl.Column + tbl.Columns.Count > tbl.Worksheet.Columns.Count Then Exit Function
    Set body = tbl.Rows(first).Resize(UBound(dead) - first + 1)
    Set mark = body.Columns(body.Columns.Count).Offset(0, 1)
    If Application.WorksheetFunction.CountA(mark) > 0 Then Exit Function
    If Not EX_Movable(body) Then Exit Function
    ReDim order(1 To body.Rows.Count, 1 To 1)
    For i = first To UBound(dead)
        order(i - first + 1, 1) = IIf(dead(i), i + UBound(dead), i)
    Next i
    mark.Value2 = order
    body.Resize(, body.Columns.Count + 1).Sort Key1:=mark, Order1:=xlAscending, Header:=xlNo, Orientation:=xlTopToBottom
    mark.ClearContents
    i = body.Row + body.Rows.Count - n
    EX_Line(tbl, i, n, i > EX_Beside(tbl)).Delete Shift:=xlUp
    EX_Gather = True
End Function

' ÇàÀÇ ÀÚ¸®¸¦ ¹Ù²ãµµ ´Þ¶óÁö´Â °ÍÀÌ ¾ø´Â°¡? º´ÇÕ, ¸Þ¸ð, ¸µÅ©, ±×¸², Çà¸¶´Ù ´Ù¸¥ ³ôÀÌ¿Í Å×µÎ¸®, ´Ù¸¥ ÇàÀ» º¸´Â ¼ö½ÄÀÌ ÀÖÀ¸¸é False
Private Function EX_Movable(ByVal body As Range) As Boolean
    Dim ws As Worksheet, sh As Worksheet, item As Object, area As Range, used As Range, c As Range
    Dim f As Variant, one As String, i As Long, rest As Double
    Set ws = body.Worksheet
    If ws.ListObjects.Count + ws.PivotTables.Count + ws.Comments.Count + ws.Hyperlinks.Count > 0 Or ws.Shapes.Count > 50 Then Exit Function
    If IIf(IsNull(body.MergeCells), True, body.MergeCells) Or IsNull(body.RowHeight) Then Exit Function
    ' xlInsideHorizontal µûÀ§´Â ¼¯¿© ÀÖ¾îµµ ÇÑ °¡Áö·Î ¾Ë·Á ÁØ´Ù.
    If IsNull(body.Borders.LineStyle) Or IsNull(body.Borders.Weight) Then Exit Function
    For Each item In ws.Shapes
        If Not Intersect(ws.Range(item.TopLeftCell, item.BottomRightCell), body) Is Nothing Then Exit Function
    Next item
    For Each item In ws.Parent.Names
        If item.Visible And InStr(1, item.RefersTo, ws.Name, vbTextCompare) > 0 And Not item.Name Like "*Print_*" Then Exit Function
    Next item
    ' ¸î Çà¿¡¸¸ °Ç Á¶°ÇºÎ ¼­½Ä°ú µ¥ÀÌÅÍ À¯È¿¼º °Ë»ç´Â ÇàÀ» µû¶ó°¡Áö ¾Ê´Â´Ù.
    For i = 1 To ws.Cells.FormatConditions.Count
        For Each area In ws.Cells.FormatConditions(i).AppliesTo.Areas
            If Not EX_Spans(area, body) Then Exit Function
        Next area
    Next i
    On Error Resume Next
    Set used = ws.Cells.SpecialCells(xlCellTypeAllValidation)
    On Error GoTo 0
    If Not used Is Nothing Then
        For Each area In used.Areas
            If Not EX_Spans(area, body) Then Exit Function
        Next area
    End If
    For Each sh In ws.Parent.Worksheets
        If Not sh Is ws Then
            If Not sh.UsedRange.Find(What:=Replace(Replace(ws.Name, "~", "~~"), "'", "''") & "*!", LookIn:=xlFormulas, LookAt:=xlPart, MatchCase:=False) Is Nothing Then Exit Function
        End If
    Next sh
    EX_Movable = True
    If Not IIf(IsNull(ws.UsedRange.HasFormula), True, ws.UsedRange.HasFormula) Then Exit Function
    EX_Movable = False
    ' ¿­¸¶´Ù °°Àº ¼ö½ÄÀÌ°í, ±× ¼ö½ÄÀÌ ÀÚ±â Çà¸¸ º¸¸é ¿Å°Üµµ µÈ´Ù.
    Set used = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
    rest = used.CountLarge
    For Each c In body.Columns
        If IIf(IsNull(c.HasFormula), True, c.HasFormula) Then
            f = c.FormulaR1C1
            one = ""
            For i = 1 To UBound(f)
                If Left$(f(i, 1), 1) = "=" Then
                    If Len(one) = 0 Then one = f(i, 1): If Not EX_OwnRow(one) Then Exit Function
                    If f(i, 1) <> one Then Exit Function
                    rest = rest - 1
                End If
            Next i
        End If
    Next c
    If rest > 100 Then Exit Function
    ' Ç¥ÀÇ ¾Æ·¡¿¡¼­´Â Ç¥ ÀüÃ¼¸¦ ´õÇÏ´Â ÇÕ°è¸¸ ±¦Âú´Ù.
    If rest > 0 Then Set used = Intersect(used, ws.Range(ws.Rows(body.Row + body.Rows.Count), ws.Rows(ws.Rows.Count)))
    If rest > 0 And Not used Is Nothing Then
        For Each c In used.Cells
            one = c.FormulaR1C1
            If one Like "=SUM(R[[]-*]C:R[[]-*]C)" Then
                If c.Row + Val(Mid$(one, 8)) <= body.Row And c.Row + Val(Mid$(one, InStr(one, ":") + 3)) >= body.Row + body.Rows.Count - 1 Then rest = rest - 1
            End If
        Next c
    End If
    EX_Movable = rest = 0
End Function

' area°¡ bodyÀÇ ¸ðµç Çà¿¡ °ÉÄ¡°Å³ª ¾Æ¿¹ ´êÁö ¾Ê´Â°¡?
Private Function EX_Spans(ByVal area As Range, ByVal body As Range) As Boolean
    EX_Spans = True
    If Intersect(area, body) Is Nothing Then Exit Function
    EX_Spans = Intersect(area, body).Rows.Count = body.Rows.Count
End Function

' R1C1·Î ÀûÀº ¼ö½ÄÀÌ ÀÌ ½ÃÆ®¿¡¼­´Â ÀÚ±â Çà¸¸ º¸´Â°¡? ´Ù¸¥ ½ÃÆ®´Â $A$2:$B$9Ã³·³ °íÁ¤ÇÑ °÷¸¸ ±¦Âú´Ù.
Private Function EX_OwnRow(ByVal f As String) As Boolean
    Dim part() As String, i As Long, k As Long
    part = Split(f, "!")
    For i = 1 To UBound(part)
        If Not part(i) Like "R#*" And Not part(i) Like "C#*" Then Exit Function
        If part(i) Like "R#*" Then Mid$(part(i), 1, 1) = " "
        k = InStr(part(i), ":R")
        If k > 0 And k < 16 Then Mid$(part(i), k + 1, 1) = " "
    Next i
    f = Join(part, "!")
    EX_OwnRow = Not f Like "*R#*" And Not f Like "*R[[]*"
End Function

' Ã¹ ÇàÀ» Á¦¸ñÀ¸·Î º¸°í Á¶°Ç(EX_Meets)¿¡ ¸Â´Â ÇàÀ» sheetName ½ÃÆ®·Î º¹»çÇÑ´Ù. remove¸é ¿øº»¿¡¼­ Áö¿î´Ù. ¸ÂÀº Çà ¼ö¸¦ µ¹·ÁÁØ´Ù.
Private Function EX_MatchRows(ByVal wb As Workbook, ByVal src As Range, ByVal rules As Variant, ByVal either As Boolean, _
        ByVal sheetName As String, ByVal append As Boolean, ByVal remove As Boolean) As Long
    Dim data As Variant, dead() As Boolean, hits As New Collection, tbl As Range, dst As Worksheet, prev As Object, i As Long, at As Long
    If StrComp(sheetName, src.Worksheet.Name, vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 4, , "º¸³¾ ½ÃÆ®°¡ ¿øº»°ú °°½À´Ï´Ù: " & sheetName
    End If
    Set tbl = EX_Table(src)
    data = src.Resize(, src.Columns.Count + 1).Value
    ReDim dead(1 To src.Rows.Count)
    For i = 2 To src.Rows.Count
        If EX_Meets(data, i, rules, either) Then
            at = Application.WorksheetFunction.CountA(src.Rows(i))
            If at > 0 Then hits.Add i: dead(i) = True
            If at > 0 And remove And Len(sheetName) > 0 Then If Application.WorksheetFunction.CountA(tbl.Rows(i)) > at Then _
                Err.Raise vbObjectError + 11, , "¿Å±æ Çà(" & src.Row + i - 1 & "Çà)ÀÇ ´Ù¸¥ ¿­¿¡µµ µ¥ÀÌÅÍ°¡ ÀÖ¾î, ÀÌ ¹üÀ§¸¸ ¿Å±â¸é ±× °ªÀÌ »ç¶óÁý´Ï´Ù. ¹üÀ§¸¦ Ç¥ ÀüÃ¼·Î ³ÐÈ÷¼¼¿ä."
        End If
    Next i
    EX_MatchRows = hits.Count
    If remove Then EX_Removable tbl, dead
    If Len(sheetName) > 0 Then
        Set prev = ActiveSheet
        Set dst = EX_AddSheet(wb, sheetName, IIf(append, "keep", "clear"))
        at = EX_NextRow(dst, hits.Count, EX_TitleRow(dst, EX_Titles(src)))
        If at = 1 Then EX_Values src.Rows(1), dst.Cells(1, 1): at = 2
        data = src.Resize(, src.Columns.Count + 1).Value2
        If hits.Count > 0 Then EX_PutRows src, data, hits, dst, at, EX_ColumnMap(src, dst)
        dst.Columns.AutoFit
        prev.Activate
    End If
    If Not remove Or hits.Count = 0 Then Exit Function
    i = src.Rows.Count
    If hits.Count = i - 1 Then
        ' µ¥ÀÌÅÍ ÇàÀÌ ÇÏ³ªµµ ¾È ³²À¸¸é ¾Æ·¡ÀÇ ÇÕ°è ¼ö½ÄÀÌ #REF!°¡ µÇ¹Ç·Î ÇÑ ÇàÀº ºñ¿ö¼­ ³²±ä´Ù.
        If tbl.Rows.Count > i Then src.Rows(i).ClearContents: dead(i) = False
    End If
    EX_DeleteRows src, dead
End Function

' »õ Çà n°³¸¦ ÀûÀ» Ã¹ Çà. ¸Ç ¾Æ·¡¿¡ ÇÕ°è ÁÙÀÌ ÀÖÀ¸¸é ±× À§¿¡ ÀÚ¸®¸¦ ¸¸µé°í ÇÕ°è ¼ö½Äµµ »õ Çà±îÁö ´õÇÏ°Ô ÇÑ´Ù. titleRow´Â Á¦¸ñ Çà(¾øÀ¸¸é 0)
Private Function EX_NextRow(ByVal ws As Worksheet, ByVal n As Long, ByVal titleRow As Long) As Long
    Dim tbl As Range, last As Long, r As Long, t As Long, at As Long, i As Long, spare As Boolean, whole As Boolean, c As Range, line As Range
    EX_NextRow = 1
    If EX_Last(ws.Cells, True) = 0 Then Exit Function
    Set tbl = EX_Table(ws.Cells(IIf(titleRow > 0, titleRow, 1), 1))
    last = tbl.Row + tbl.Rows.Count - 1
    r = EX_DataRow(tbl)
    EX_NextRow = last + 1
    If r = last Or r < tbl.Row Or n = 0 Then Exit Function
    EX_NextRow = r + 1
    t = r + 1
    Do While Application.WorksheetFunction.CountA(tbl.Rows(t - tbl.Row + 1)) = 0
        t = t + 1
    Loop
    Set line = tbl.Rows(t - tbl.Row + 1).Resize(last - t + 1)
    ' ÇÕ°è ¼ö½ÄÀÌ ´õÇÏ´Â ºó ÇàÀÌ ÀÖÀ¸¸é °Å±âºÎÅÍ ¾´´Ù. ´õÇÏÁö ¾Ê´Â ºó ÇàÀº ±×´ë·Î µÐ´Ù.
    spare = t > r + 1
    For Each c In line.Rows(1).Cells
        For i = r To t - 2
            If c.HasFormula Then If c.Formula & " " Like "*[A-Z$]" & i & "[!0-9:]*" Then spare = False
        Next i
    Next c
    If spare Then n = n - (t - 1 - r)
    If n < 1 Then Exit Function
    at = r
    If spare Or r = 1 Or r <= titleRow Then at = r + 1
    whole = at > EX_Beside(tbl)
    EX_Line(tbl, at, n, whole).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromRightOrBelow
    If at = t Then EX_Line(tbl, at, n, whole).ClearFormats: Exit Function ' µ¥ÀÌÅÍ ÇàÀÌ ¾ø´ø Ç¥
    If at = r Then
        ' ¸¶Áö¸· µ¥ÀÌÅÍ Çà ¾Õ¿¡ ³Ö°í ±× ÇàÀ» À§·Î ¿Å±â¸é ÇÕ°è ¼ö½ÄÀÇ ¹üÀ§°¡ ÇÔ²² ´Ã¾î³­´Ù.
        EX_Line(tbl, r + n, 1, whole).Copy Destination:=EX_Line(tbl, r, 1, whole)
        EX_Line(tbl, r + n, 1, whole).ClearContents
    End If
    EX_Widen line, at + n, at
End Function

' ¹üÀ§ÀÇ Ã¹ Çà¿¡ ÇàÀ» ³¢¿ö ³ÖÀ¸¸é ±× ¹üÀ§¸¦ ´õÇÏ´Â ¼ö½ÄÀÌ »õ ÇàÀ» »©³õ´Â´Ù. rngÀÇ ¼ö½Ä¿¡¼­ rowÇàºÎÅÍÀÎ ¹üÀ§¸¦ firstÇàºÎÅÍ·Î ³ÐÈù´Ù.
Private Sub EX_Widen(ByVal rng As Range, ByVal row As Long, ByVal first As Long)
    Dim c As Range, f As String, p As Long, q As Long, col As String, func As Variant
    For Each c In rng.Cells
        If c.HasFormula Then
            f = c.Formula
            p = InStr(f, row & ":")
            Do While p > 1
                q = p - 1
                Do While Mid$(f, q, 1) Like "[A-Z$]"
                    q = q - 1
                Loop
                ' ¾Õ¿¡ ¿­ ÀÌ¸§ÀÌ ¾øÀ¸¸é ´õ ±ä ¼ýÀÚÀÇ ³¡ÀÚ¸®´Ù. ´Ù¸¥ ½ÃÆ®ÀÇ ¹üÀ§´Â ±×´ë·Î µÐ´Ù.
                If q < p - 1 And Mid$(f, q, 1) <> "!" Then f = Left$(f, p - 1) & first & Mid$(f, p + Len(CStr(row)))
                p = InStr(p + 1, f, row & ":")
            Loop
            ' SUM(B5)Ã³·³ ÇÑ Ä­¸¸ ÀûÀº ¼ö½Ä
            col = Split(c.Address(True, False), "$")(0)
            For Each func In Array("SUM(", "AVERAGE(", "COUNT(", "COUNTA(", "MAX(", "MIN(", "SUBTOTAL(9,", "SUBTOTAL(109,")
                f = Replace(f, func & col & row & ")", func & col & first & ":" & col & row & ")")
            Next func
            If f <> c.Formula Then c.Formula = f
        End If
    Next c
End Sub

' Ã¹ ÇàÀÇ Á¦¸ñµé
Private Function EX_Titles(ByVal rng As Range) As Collection
    Dim c As Range
    Set EX_Titles = New Collection
    For Each c In rng.Rows(1).Cells
        EX_Titles.Add Trim$(EX_Text(c.Value))
    Next c
End Function

' srcÀÇ ¿­¸¶´Ù dst¿¡¼­ Á¦¸ñÀÌ °°Àº ¿­ÀÇ ¹øÈ£¸¦ Ã£´Â´Ù. dst¿¡ ¾ø´Â Á¦¸ñÀº ¸Ç µÚ¿¡ »õ ¿­·Î ³Ö´Â´Ù. dst¿¡ Á¦¸ñ ÇàÀÌ ¾øÀ¸¸é Ã¹ ¿­ºÎÅÍ Â÷·Ê·Î µÐ´Ù.
' Á¦¸ñµµ °ªµµ ¾ø´Â ¿­Àº 0ÀÌ´Ù.
Private Function EX_ColumnMap(ByVal src As Range, ByVal dst As Worksheet) As Variant
    Dim map() As Long, taken() As Boolean, names As Collection, top As Long, last As Long, width As Long, c As Long, k As Long
    width = EX_LastUsed(dst, False)
    last = width
    ReDim map(1 To src.Columns.Count): ReDim taken(1 To width)
    Set names = EX_Titles(src)
    top = EX_TitleRow(dst, names)
    For c = 1 To src.Columns.Count
        If top = 0 Then
            map(c) = c
        ElseIf Application.WorksheetFunction.CountA(src.Columns(c)) > 0 Then
            For k = 1 To width
                If map(c) = 0 And Not taken(k) Then If Trim$(EX_Text(dst.Cells(top, k).Value)) = names(c) Then map(c) = k: taken(k) = True
            Next k
            If map(c) = 0 Then
                last = last + 1
                map(c) = last
                If Len(names(c)) > 0 Then EX_Values src.Cells(1, c), dst.Cells(top, last)
            End If
        End If
    Next c
    EX_ColumnMap = map
End Function

' names¿Í °°Àº Á¦¸ñÀÌ °¡Àå ¸¹Àº ÇàÀ» ¾Õ 20Çà¿¡¼­ Ã£´Â´Ù. ±× Çà°ú names °¡¿îµ¥ ÀûÀº ÂÊÀÇ Àý¹ÝÀÌ ¾È ¸ÂÀ¸¸é 0
Private Function EX_TitleRow(ByVal ws As Worksheet, ByVal names As Collection) As Long
    Dim data As Variant, title As Variant, t As String, r As Long, c As Long, n As Long, most As Long, cells As Long, titles As Long, last As Long
    For Each title In names
        If Len(title) > 0 Then titles = titles + 1
    Next title
    If titles = 0 Then Exit Function
    last = EX_LastUsed(ws, False)
    data = ws.Cells(1, 1).Resize(20, last + 1).Value
    For r = 1 To 20
        n = 0: cells = 0
        For c = 1 To last
            t = Trim$(EX_Text(data(r, c)))
            If Len(t) > 0 Then
                cells = cells + 1
                For Each title In names
                    If title = t Then n = n + 1: Exit For
                Next title
            End If
        Next c
        If n > most And n * 2 >= IIf(cells < titles, cells, titles) Then most = n: EX_TitleRow = r
    Next r
End Function

' src(°ªÀº data)¿¡¼­ °í¸¥ ÇàÀ» dstÀÇ atÇàºÎÅÍ Àû´Â´Ù. mapÀº srcÀÇ ¿­¸¶´Ù ÀûÀ» ¿­ÀÇ ¹øÈ£·Î, ¾øÀ¸¸é Ã¹ ¿­ºÎÅÍ Â÷·Ê·Î Àû´Â´Ù.
Private Sub EX_PutRows(ByVal src As Range, ByRef data As Variant, ByVal picked As Collection, ByVal dst As Worksheet, ByVal at As Long, Optional ByVal map As Variant)
    Dim out() As Variant, f As Variant, one As String, idx As Variant, n As Long, c As Long, k As Long, r As Long, first As Long
    If picked.Count = 0 Then Exit Sub
    ReDim out(1 To picked.Count, 1 To 1)
    For c = 1 To src.Columns.Count
        k = c
        If Not IsMissing(map) Then k = map(c)
        If k > 0 Then
            n = 0
            For Each idx In picked
                n = n + 1
                out(n, 1) = EX_Safe(data(idx, c))
            Next idx
            dst.Cells(at, k).Resize(n).Value2 = out
            ' Á¦¸ñ ¾Æ·¡ÀÇ Ç¥½Ã Çü½ÄÀÌ ¸ðµÎ °°À¸¸é ÇÑ ¹ø¿¡, ¼¯¿© ÀÖÀ¸¸é °°Àº °Í³¢¸® ÀÌ¾î¼­ ¿Å±ä´Ù.
            f = src.Columns(c).Offset(1).Resize(src.Rows.Count - 1).NumberFormat
            If Not IsNull(f) Then dst.Cells(at, k).Resize(n).NumberFormat = f
            If IsNull(f) Then
                r = at
                first = at
                For Each idx In picked
                    f = src.Cells(idx, c).NumberFormat
                    If r > at And f <> one Then dst.Range(dst.Cells(first, k), dst.Cells(r - 1, k)).NumberFormat = one: first = r
                    one = f
                    r = r + 1
                Next idx
                dst.Range(dst.Cells(first, k), dst.Cells(r - 1, k)).NumberFormat = one
            End If
        End If
    Next c
End Sub
