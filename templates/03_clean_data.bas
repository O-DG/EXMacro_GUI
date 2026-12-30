Attribute VB_Name = "EXMacro"
Option Explicit
' µ¥ÀÌÅÍ Á¤¸® - EXMacro·Î ¸¸µç ¸ÅÅ©·Î

' ºó Çà°ú ±ÛÀÚ ¾ÕµÚ °ø¹éÀ» ¾ø¾Ö°í, ±ÛÀÚ·Î ÀúÀåµÈ ¼ýÀÚ¿Í ³¯Â¥¸¦ °è»êÇÒ ¼ö ÀÖ°Ô ¹Ù²ß´Ï´Ù.
Public Sub µ¥ÀÌÅÍ_Á¤¸®()
    Dim wb As Workbook, ws As Worksheet

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = EX_Use(wb.ActiveSheet, True)
    Application.ScreenUpdating = False

    EX_DeleteEmptyRows EX_Range(ws, "*")
    EX_TextTransform EX_Range(ws, "*"), "trim"
    EX_ToNumbers EX_Range(ws, "D2:D")
    EX_ToDates EX_Range(ws, "C2:C")
    EX_Replace EX_Range(ws, "B2:B"), "(ÁÖ)", "¢ß", False, False
    EX_Range(ws, "*").EntireColumn.AutoFit
    MsgBox "µ¥ÀÌÅÍ¸¦ Á¤¸®Çß½À´Ï´Ù.", vbInformation, "µ¥ÀÌÅÍ Á¤¸®"

EX_Exit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox EX_Reason(wb, Err.Number, Err.Description), vbExclamation, "µ¥ÀÌÅÍ Á¤¸®"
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

' ¼ö½ÄÀÌ ¾Æ´Ñ ¼¿ÀÇ ±ÛÀÚ¸¦ ¹Ù²Û´Ù. (ÇÑ±Û ExcelÀÇ Range.Replace´Â Á¶»ç¸¦ ÀÚµ¿À¸·Î °íÃÄ¼­ ¾²Áö ¾Ê´Â´Ù)
Private Sub EX_Replace(ByVal rng As Range, ByVal findText As String, ByVal newText As String, _
        ByVal wholeCell As Boolean, ByVal matchCase As Boolean)
    Dim data As Variant, form() As String, r As Long, c As Long, s As String, t As String, mode As Long
    If Len(findText) = 0 Then Exit Sub
    mode = IIf(matchCase, vbBinaryCompare, vbTextCompare)
    data = rng.Resize(, rng.Columns.Count + 1).Value ' ÇÑ Ä­ÀÌ¾îµµ ¹è¿­ÀÌ µÈ´Ù.
    ReDim form(1 To rng.Rows.Count, 1 To rng.Columns.Count)
    For c = 1 To rng.Columns.Count
        For r = 1 To rng.Rows.Count
            If Not IsError(data(r, c)) And Not IsEmpty(data(r, c)) And VarType(data(r, c)) <> vbDate Then
                s = CStr(data(r, c))
                If wholeCell Then
                    t = IIf(StrComp(s, findText, mode) = 0, newText, s)
                Else
                    t = Replace(s, findText, newText, 1, -1, mode)
                End If
                If t <> s Then
                    form(r, c) = "="
                    If VarType(data(r, c)) = vbString Then data(r, c) = EX_Safe(t) Else data(r, c) = t
                End If
            End If
        Next r
    Next c
    EX_Put rng, data, form
End Sub

' ¼ö½ÄÀÌ ¾Æ´Ñ ±ÛÀÚ ¼¿¸¸ ´Ùµë´Â´Ù.
Private Sub EX_TextTransform(ByVal rng As Range, ByVal op As String)
    Dim data As Variant, form() As String, r As Long, c As Long, s As String, t As String
    data = rng.Resize(, rng.Columns.Count + 1).Value2
    ReDim form(1 To rng.Rows.Count, 1 To rng.Columns.Count)
    For c = 1 To rng.Columns.Count
        For r = 1 To rng.Rows.Count
            If VarType(data(r, c)) = vbString Then
                s = data(r, c)
                Select Case op
                    Case "trim": t = Trim$(Replace(s, ChrW(160), " "))
                    Case "upper": t = UCase$(s)
                    Case "lower": t = LCase$(s)
                End Select
                If t <> s Then form(r, c) = "=": data(r, c) = EX_Safe(t)
            End If
        Next r
    Next c
    EX_Put rng, data, form
End Sub

' ±ÛÀÚ·Î ÀúÀåµÈ ¼ýÀÚ¸¦ ¼ýÀÚ·Î ¹Ù²Û´Ù. ¾Ë¾Æº¼ ¼ö ¾ø´Â ±ÛÀÚ¿Í ¼ö½ÄÀº ±×´ë·Î µÐ´Ù.
Private Sub EX_ToNumbers(ByVal rng As Range)
    Dim data As Variant, form() As String, r As Long, c As Long, v As Variant
    data = rng.Resize(, rng.Columns.Count + 1).Value2
    ReDim form(1 To rng.Rows.Count, 1 To rng.Columns.Count)
    For c = 1 To rng.Columns.Count
        For r = 1 To rng.Rows.Count
            If VarType(data(r, c)) = vbString Then
                v = EX_TextNumber(data(r, c), form(r, c))
                If IsEmpty(v) Then form(r, c) = "" Else data(r, c) = v
            End If
        Next r
    Next c
    EX_Put rng, data, form
End Sub

' ±ÛÀÚ³ª 20260105 °°Àº ¼ýÀÚ·Î ÀúÀåµÈ ³¯Â¥¸¦ ³¯Â¥·Î ¹Ù²Û´Ù. ¾Ë¾Æº¼ ¼ö ¾ø´Â ±ÛÀÚ¿Í ¼ö½ÄÀº ±×´ë·Î µÐ´Ù.
Private Sub EX_ToDates(ByVal rng As Range)
    Dim data As Variant, form() As String, r As Long, c As Long, v As Variant
    data = rng.Resize(, rng.Columns.Count + 1).Value2
    ReDim form(1 To rng.Rows.Count, 1 To rng.Columns.Count)
    For c = 1 To rng.Columns.Count
        For r = 1 To rng.Rows.Count
            v = data(r, c)
            If VarType(v) = vbDouble Then If v = Int(v) And v >= 19010101 And v <= 99991231 Then v = CStr(v)
            If VarType(v) = vbString Then
                v = EX_TextDate(v, form(r, c))
                If IsEmpty(v) Then form(r, c) = "" Else data(r, c) = v
            End If
        Next r
    Next c
    EX_Put rng, data, form
End Sub

' ¹Ù²ï Ä­¸¸ Àû´Â´Ù. formÀº Ä­¸¶´Ù ºó ±ÛÀÚ¸é ±×´ë·Î µÑ Ä­, "="ÀÌ¸é °ª¸¸ ¹Ù²Ü Ä­, ¾Æ´Ï¸é ±× °ª¿¡ ¾î¿ï¸®´Â Ç¥½Ã Çü½ÄÀÌ´Ù.
' ÇÑ Ä­¾¿ ÀûÀ¸¸é ¿À·¡ °É¸®¹Ç·Î À§¾Æ·¡·Î ÀÌ¾îÁø Ä­Àº ÇÑ ¹ø¿¡ Àû´Â´Ù. ¼ö½ÄÀº ±×´ë·Î µÐ´Ù.
Private Sub EX_Put(ByVal rng As Range, ByRef data As Variant, ByRef form() As String)
    Dim out() As Variant, was As Variant, r As Long, c As Long, n As Long, k As Long, most As Long, lo As Long, hi As Long, i As Variant
    was = EX_Written(rng)
    most = IIf(EX_Filtered(rng.Worksheet), 1, rng.Rows.Count) ' ¿©·¯ Ä­¿¡ ÇÑ²¨¹ø¿¡ ÀûÀ¸¸é ÇÊÅÍ·Î ¼ûÀº ÇàÀÌ ºüÁø´Ù.
    For c = 1 To rng.Columns.Count
        For r = 1 To rng.Rows.Count
            n = 0
            Do While r + n <= rng.Rows.Count And n < most
                If Len(form(r, c)) = 0 Or form(r + n, c) <> form(r, c) Then Exit Do
                If was(r + n, c) = vbNullChar Then Exit Do
                If Left$(was(r + n, c), 1) = "=" Then If rng.Cells(r + n, c).HasFormula Then Exit Do
                n = n + 1
            Loop
            If n > 0 Then
                ReDim out(1 To n, 1 To 1)
                lo = r: hi = r
                For k = r To r + n - 1
                    out(k - r + 1, 1) = data(k, c)
                    If data(k, c) < data(lo, c) Then lo = k
                    If data(k, c) > data(hi, c) Then hi = k
                Next k
                If form(r, c) <> "=" Then EX_Suit rng.Cells(r, c).Resize(n), form(r, c)
                rng.Cells(r, c).Resize(n).Value2 = out
                ' ¿­ÀÌ Á¼¾Æ ####·Î º¸ÀÌ¸é ³ÐÈù´Ù. °¡Àå Å« °ª°ú °¡Àå ÀÛÀº °ªÀÌ º¸ÀÌ¸é ³ª¸ÓÁöµµ º¸ÀÎ´Ù.
                For Each i In Array(lo, hi)
                    With rng.Cells(i, c)
                        If form(r, c) <> "=" Then If .Text Like "[#]*" And Not .EntireColumn.Hidden Then .Columns.AutoFit
                    End With
                Next i
                r = r + n - 1
            End If
        Next r
    Next c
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

' Ç¥½Ã Çü½ÄÀÌ ÀûÀ» °ª¿¡ ¾î¿ï¸®Áö ¾ÊÀ¸¸é f·Î ¹Ù²Û´Ù. Çü½ÄÀÌ ¼¯¿© ÀÖÀ¸¸é ¹Ý¾¿ ³ª´² º»´Ù.
Private Sub EX_Suit(ByVal rng As Range, ByVal f As String)
    Dim was As String, half As Long
    If IsNull(rng.NumberFormat) Then
        half = rng.Rows.Count \ 2
        EX_Suit rng.Resize(half), f
        EX_Suit rng.Offset(half).Resize(rng.Rows.Count - half), f
        Exit Sub
    End If
    was = LCase$(rng.NumberFormat)
    If was = "@" Or was = "general" Or (f Like "y*" And Not was Like "*yy*") Or (f Like "h*" And Not was Like "*h*") Then rng.NumberFormat = f
End Sub

' 1,200¿ø, ?1,200, (1,200), ¡â1,200, 1,200-, 12%Ã³·³ ÀûÀº ¼ýÀÚÀÇ °ª. f¿¡´Â Ç¥½Ã Çü½ÄÀ» ´ã´Â´Ù. ¼ýÀÚ°¡ ¾Æ´Ï¸é Empty
Private Function EX_TextNumber(ByVal t As String, ByRef f As String) As Variant
    Dim signs As Long, marks As Long
    t = Trim$(Replace(t, ChrW(160), " "))
    If t Like "(*)" Then
        t = "-" & Trim$(Mid$(t, 2, Len(t) - 2))
    ElseIf t Like "*#-" Then
        t = "-" & Left$(t, Len(t) - 1)
    End If
    If t Like "*¿ø" Then If RTrim$(Left$(t, Len(t) - 1)) Like "*#" Then t = RTrim$(Left$(t, Len(t) - 1))
    ' ÅëÈ­ ±âÈ£¿Í ºÎÈ£´Â ¾î´À ÂÊÀÌ ¸ÕÀú ¿Íµµ µÈ´Ù.
    Do While t Like "[-¡â\" & ChrW(8361) & ChrW(65510) & "]*"
        If t Like "[-¡â]*" Then signs = signs + 1 Else marks = marks + 1
        t = LTrim$(Mid$(t, 2))
    Loop
    If signs > 1 Or marks > 1 Then Exit Function
    Do While t Like "0#*"
        t = Mid$(t, 2)
    Loop
    EX_TextNumber = EX_CsvNumber(t, False, f)
    If signs = 1 And Not IsEmpty(EX_TextNumber) Then EX_TextNumber = -EX_TextNumber
End Function

' 2026.1.5, 2026. 1. 5., 2026³â 1¿ù 5ÀÏ, 26/1/5(¿ù), 20260105Ã³·³ ÀûÀº ³¯Â¥ÀÇ °ª. µÚ¿¡ ½Ã°¢ÀÌ ÀÖ¾îµµ µÈ´Ù. ³¯Â¥°¡ ¾Æ´Ï¸é Empty
Private Function EX_TextDate(ByVal t As String, ByRef f As String) As Variant
    Dim s As String, part() As String, i As Long
    f = ""
    t = Trim$(Replace(t, ChrW(160), " "))
    If Len(t) > 40 Then Exit Function
    i = InStrRev(t, ".")
    If i > 0 Then ' 1ÃÊº¸´Ù ÀÛÀº ½Ã°¢Àº ¹ö¸°´Ù.
        If Left$(t, i - 1) Like "*:##" And Mid$(t, i + 1) Like "#*" And Not Mid$(t, i + 1) Like "*[!0-9]*" Then t = Left$(t, i - 1)
    End If
    If Len(t) = 8 And Not t Like "*[!0-9]*" Then t = Left$(t, 4) & "-" & Mid$(t, 5, 2) & "-" & Right$(t, 2)
    s = t
    For i = 1 To 7
        s = Replace(Replace(s, Mid$("¿ùÈ­¼ö¸ñ±ÝÅäÀÏ", i, 1) & "¿äÀÏ", ""), "(" & Mid$("¿ùÈ­¼ö¸ñ±ÝÅäÀÏ", i, 1) & ")", "")
    Next i
    s = Replace(s, "()", "")
    For i = 1 To 7
        s = Replace(s, Mid$("³â¿ùÀÏ./-T", i, 1), " ")
    Next i
    part = Split(Application.WorksheetFunction.Trim(s), " ", 4)
    If UBound(part) >= 2 Then
        If Len(part(0)) = 2 Then part(0) = IIf(part(0) < "50", "20", "19") & part(0)
        t = part(0) & "-" & part(1) & "-" & part(2)
        If UBound(part) = 3 Then t = t & " " & part(3)
    End If
    EX_TextDate = EX_CsvDate(t, f)
    If f Like "y*" Then If EX_TextDate = Int(EX_TextDate) Then f = "yyyy-mm-dd"
End Function

' ¸ðµç Ä­ÀÌ ºó ÇàÀ» Áö¿î´Ù. ÅëÂ°·Î ºó ¹üÀ§¸é Áö¿ï ÇàÀ» °¡¸± ¼ö ¾øÀ¸¹Ç·Î ±×´ë·Î µÐ´Ù.
Private Sub EX_DeleteEmptyRows(ByVal rng As Range)
    Dim data As Variant, dead() As Boolean, i As Long, c As Long
    If Application.WorksheetFunction.CountA(rng) = 0 Then Exit Sub
    data = EX_Written(rng)
    ReDim dead(1 To rng.Rows.Count)
    For i = 1 To rng.Rows.Count
        dead(i) = True
        For c = 1 To rng.Columns.Count
            If Len(data(i, c)) > 0 Then dead(i) = False: Exit For
        Next c
    Next i
    EX_DeleteRows rng, dead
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

' 1,200ÀÌ³ª -3.5, 12% ²ÃÀÌ¸é ¼ýÀÚ·Î, ¾Æ´Ï¸é Empty
Private Function EX_CsvNumber(ByVal t As String, ByVal code As Boolean, ByRef f As String) As Variant
    Dim n As String, whole As String, plain As String, part() As String, percent As Boolean, decimals As Boolean
    percent = Right$(t, 1) = "%"
    n = IIf(percent, Left$(t, Len(t) + percent), t)
    If n Like "+*" And Len(n) <= 8 Then n = Mid$(n, 2) ' +82·Î ½ÃÀÛÇÏ´Â ÀüÈ­¹øÈ£´Â ¼ýÀÚ°¡ ¾Æ´Ï´Ù.
    whole = IIf(n Like "-*", Mid$(n, 2), n)
    If LCase$(whole) Like "*e*" Then
        ' ºÎÈ£°¡ ¾ø´Â 1E5´Â Á¦Ç° ¹øÈ£ÀÏ ¼ö ÀÖ´Ù.
        part = Split(LCase$(whole), "e", 2)
        If percent Or Not part(1) Like "[+-]#*" Or Mid$(part(1), 2) Like "*[!0-9]*" Then Exit Function
        If Not part(0) Like "#*" Or Not part(0) Like "*#" Or part(0) Like "*[!0-9.]*" Or part(0) Like "*.*.*" Then Exit Function
        EX_CsvNumber = Val(n)
        f = "General"
        Exit Function
    End If
    part = Split(whole & " ", ".", 2)
    decimals = UBound(part) = 1
    If decimals Then If Not part(1) Like "#* " Or part(1) Like "*[!0-9]* " Then Exit Function
    whole = Trim$(part(0))
    plain = Replace(whole, ",", "")
    If plain Like "*[!0-9]*" Or plain Like "0?*" Then Exit Function
    If Len(plain) = 0 And (Len(whole) > 0 Or Not decimals) Then Exit Function
    If Len(plain) > 15 And Not decimals Then Exit Function
    If code And Not t Like "*[!0-9]*" Then Exit Function
    If plain <> whole Then If Format$(CDbl(plain), "#,##0") <> whole Then Exit Function
    EX_CsvNumber = Val(Replace(n, ",", "")) / IIf(percent, 100, 1)
    f = IIf(percent, "0", IIf(plain <> whole, "#,##0", "General"))
    If decimals And f <> "General" Then f = f & ".00"
    If percent Then f = f & "%"
End Function

' 2026-01-05, 2026/1/5 09:30, 2026-01-05 ¿ÀÈÄ 3:20:11, 9:30 ²ÃÀÌ¸é ³¯Â¥ °ªÀ¸·Î, ¾Æ´Ï¸é Empty
Private Function EX_CsvDate(ByVal t As String, ByRef f As String) As Variant
    Dim part() As String, d As Double, sec As Double, h As Long, half As Long
    If t Like "####*" Then
        part = Split(Replace(Split(t, " ")(0), "/", "-"), "-")
        If UBound(part) <> 2 Then Exit Function
        If Len(part(0)) <> 4 Or Not (part(1) Like "#" Or part(1) Like "##") Or Not (part(2) Like "#" Or part(2) Like "##") Then Exit Function
        If part(0) < "1901" Then Exit Function
        d = DateSerial(part(0), part(1), part(2))
        If Month(d) <> Val(part(1)) Or Day(d) <> Val(part(2)) Then Exit Function
        f = "yyyy-mm-dd"
        t = Trim$(Mid$(t, Len(Split(t, " ")(0)) + 1))
        If Len(t) = 0 Then EX_CsvDate = d: Exit Function
        f = f & " "
    End If
    If t Like "¿À[ÀüÈÄ] *" Then half = IIf(t Like "¿ÀÈÄ*", 2, 1): t = Mid$(t, 4)
    part = Split(t, ":")
    h = -1
    If UBound(part) = 1 Or UBound(part) = 2 Then If (part(0) Like "#" Or part(0) Like "##") And part(1) Like "[0-5]#" Then h = part(0)
    If h >= 0 And UBound(part) = 2 Then
        If Not (part(2) Like "[0-5]#" Or part(2) Like "[0-5]#.#*") Or part(2) Like "*.*[!0-9]*" Then h = -1 Else sec = Val(part(2))
    End If
    If half > 0 Then h = IIf(h >= 1 And h <= 12, h Mod 12 + (half - 1) * 12, -1)
    If h < 0 Or h > 23 Then f = "": Exit Function
    EX_CsvDate = d + (h * 3600# + part(1) * 60 + sec) / 86400
    f = f & IIf(Len(f) > 0 Or Len(part(0)) = 2, "hh", "h") & ":mm" & IIf(UBound(part) = 2, ":ss", "")
End Function
