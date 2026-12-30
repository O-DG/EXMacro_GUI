Attribute VB_Name = "EXMacro"
Option Explicit
' ÁöÁ¡º° ÆÄÀÏ·Î ³ª´² ÀúÀå - EXMacro·Î ¸¸µç ¸ÅÅ©·Î

' '¸ÅÃâ' ½ÃÆ®¸¦ ÁöÁ¡(B¿­)º°·Î ³ª´² °ª¸¶´Ù ¿¢¼¿ ÆÄÀÏ·Î ÀúÀåÇÕ´Ï´Ù. °Å·¡Ã³³ª ´ã´çÀÚ¿¡°Ô ÀÚ±â °Í¸¸ º¸³¾ ¶§ ¾¹´Ï´Ù.
Public Sub ÁöÁ¡º°_ÆÄÀÏ·Î_³ª´²_ÀúÀå()
    Dim wb As Workbook, ws As Worksheet
    Dim v_°³¼ö As Variant
    Dim sh1 As Worksheet
    Dim ws2 As Worksheet

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    EX_Use Nothing, True
    Application.ScreenUpdating = False

    v_°³¼ö = 0
    EX_SplitByColumn wb, EX_Data(EX_Sheet(wb, "¸ÅÃâ"), "*"), 2, ""
    For Each sh1 In wb.Worksheets
        If StrComp(sh1.Name, "¸ÅÃâ", vbTextCompare) <> 0 Then
            Set ws2 = EX_Use(sh1)
            EX_SaveSheet wb, ws2, ws2.Name & "_" & EX_Format(Date, "yyyymmdd"), "xlsx"
            v_°³¼ö = EX_Num(v_°³¼ö) + 1
        End If
    Next sh1
    MsgBox "ÆÄÀÏ " & EX_Text(v_°³¼ö) & "°³¸¦ ÀúÀåÇß½À´Ï´Ù. ÀÌ ¹®¼­¿Í °°Àº Æú´õ¸¦ È®ÀÎÇÏ¼¼¿ä.", vbInformation, "ÁöÁ¡º° ÆÄÀÏ·Î ³ª´² ÀúÀå"

EX_Exit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox EX_Reason(wb, Err.Number, Err.Description), vbExclamation, "ÁöÁ¡º° ÆÄÀÏ·Î ³ª´² ÀúÀå"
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

' ¼ýÀÚ³ª ³¯Â¥¸¦ Á¤ÇÑ ¸ð¾çÀÇ ±ÛÀÚ·Î ¹Ù²Û´Ù. ´Ù¸¥ °ªÀº ±×´ë·Î µÐ´Ù. (#,##0  000  0.0%  yyyy³â m¿ù dÀÏ  hh:mm  aaa´Â ¿äÀÏ)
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
            Case "a": t = Mid$("ÀÏ¿ùÈ­¼ö¸ñ±ÝÅä", Weekday(d), 1) & IIf(k = 4, "¿äÀÏ", "")
            Case Else: t = String$(k, ch)
        End Select
        If ch Like "[a-z]" Then prev = ch
        EX_Format = EX_Format & t
        i = i + k
    Loop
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

' ¹®¼­°¡ µç Æú´õ. OneDrive ¹®¼­´Â ÀÎÅÍ³Ý ÁÖ¼Ò·Î ³ª¿À¹Ç·Î ÀÌ ÄÄÇ»ÅÍ¿¡ µ¿±âÈ­µÈ Æú´õ¸¦ Ã£´Â´Ù. ¸ð¸£¸é ºó ±ÛÀÚ.
Private Function EX_Folder(ByVal wb As Workbook) As String
    Dim part() As String, root As Variant, path As String, found As String, i As Long, k As Long
    If Not LCase$(wb.Path) Like "http*" Then EX_Folder = wb.Path: Exit Function
    part = Split(Replace(wb.Path, "%20", " "), "/")
    On Error Resume Next
    For Each root In Array(Environ$("OneDriveConsumer"), Environ$("OneDriveCommercial"), Environ$("OneDrive"))
        ' ÁÖ¼Ò ¾ÕºÎºÐ(¼­¹ö, °èÁ¤)ÀÇ ±æÀÌ´Â ¼­ºñ½º¸¶´Ù ´Ù¸£¹Ç·Î ÇÏ³ª¾¿ ÁÙÀÌ¸ç ¹®¼­°¡ ÀÖ´Â °÷À» Ã£´Â´Ù.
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

' ½ÃÆ® ÀÌ¸§¿¡ ¾µ ¼ö ¾ø´Â ±ÛÀÚ¸¦ ¹Ù²Ù°í 31ÀÚ·Î ÀÚ¸¥´Ù.
Private Function EX_SheetName(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", "?", "*", "[", "]", ":", "'")
        s = Replace(s, c, "_")
    Next c
    EX_SheetName = Left$(Trim$(s), 31)
End Function

' Ã¹ ÇàÀ» Á¦¸ñÀ¸·Î º¸°í, keyCol °ª¸¶´Ù ½ÃÆ®¸¦ ¸¸µé¾î ÇàÀ» ³ª´² ´ã´Â´Ù. °°Àº ÀÌ¸§ÀÇ ½ÃÆ®´Â ºñ¿ì°í ´Ù½Ã Ã¤¿î´Ù.
Private Sub EX_SplitByColumn(ByVal wb As Workbook, ByVal src As Range, ByVal keyCol As Long, ByVal prefix As String)
    Dim groups As Object, names As Object, data As Variant, key As Variant, i As Long, sheetName As String, dst As Worksheet
    If src.Rows.Count < 2 Then Exit Sub
    Set groups = CreateObject("Scripting.Dictionary")
    Set names = CreateObject("Scripting.Dictionary")
    data = src.Resize(, src.Columns.Count + 1).Value
    For i = 2 To src.Rows.Count
        If Len(Trim$(EX_Text(data(i, keyCol)))) > 0 Then
            sheetName = EX_SheetName(prefix & Trim$(EX_Text(data(i, keyCol))))
            If StrComp(sheetName, src.Worksheet.Name, vbTextCompare) = 0 Then
                Err.Raise vbObjectError + 4, , "³ª´­ ½ÃÆ® ÀÌ¸§ÀÌ ¿øº» ½ÃÆ®¿Í °°½À´Ï´Ù: " & sheetName
            End If
            If Not groups.Exists(LCase$(sheetName)) Then
                groups.Add LCase$(sheetName), New Collection
                names.Add LCase$(sheetName), sheetName
            End If
            groups(LCase$(sheetName)).Add i
        End If
    Next i
    data = src.Resize(, src.Columns.Count + 1).Value2
    For Each key In groups.Keys
        Set dst = EX_AddSheet(wb, names(key), "clear")
        EX_Values src.Rows(1), dst.Cells(1, 1)
        EX_PutRows src, data, groups(key), dst, 2
        dst.Columns.AutoFit
    Next key
    src.Worksheet.Activate
End Sub

' ½ÃÆ®¸¦ ¹®¼­¿Í °°Àº Æú´õ¿¡ »õ ÆÄÀÏ·Î ÀúÀåÇÑ´Ù. °°Àº ÀÌ¸§ÀÇ ÆÄÀÏÀº ¹Ù²Û´Ù. ¿øº»°ú ¿¬°áµÇÁö ¾Ê°Ô ¼ö½ÄÀº °ªÀ¸·Î ¹Ù²Û´Ù.
Private Sub EX_SaveSheet(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal fileName As String, ByVal ext As String)
    Dim book As Workbook, path As String, shown As Long, errNumber As Long, errText As String, i As Long, macro As String
    path = EX_OutPath(wb, fileName, ext)
    shown = ws.Visible
    If shown <> xlSheetVisible Then ws.Visible = xlSheetVisible
    ws.Copy
    Set book = ActiveWorkbook
    If shown <> xlSheetVisible Then ws.Visible = shown
    On Error Resume Next
    Application.DisplayAlerts = False
    EX_ShowAll book.Worksheets(1)
    ' »õ ÆÄÀÏ¿¡´Â ¸ÅÅ©·Î°¡ ¾øÀ¸¹Ç·Î ½ÇÇà ´ÜÃß´Â »«´Ù.
    For i = book.Worksheets(1).Shapes.Count To 1 Step -1
        macro = ""
        macro = book.Worksheets(1).Shapes(i).OnAction
        If Len(macro) > 0 Then book.Worksheets(1).Shapes(i).Delete
    Next i
    Err.Clear
    With book.Worksheets(1).UsedRange
        If IIf(IsNull(.HasFormula), True, .HasFormula) Then EX_Values .Cells, .Cells
    End With
    If Err.Number = 0 Then book.SaveAs Filename:=path, FileFormat:=IIf(ext = "csv", 62, xlOpenXMLWorkbook)
    errNumber = Err.Number
    errText = Err.Description
    book.Close SaveChanges:=False
    Application.DisplayAlerts = True
    wb.Activate
    On Error GoTo 0
    If errNumber <> 0 Then Err.Raise errNumber, , "ÆÄÀÏÀ» ÀúÀåÇÏÁö ¸øÇß½À´Ï´Ù: " & path & vbLf & errText
End Sub

' ¸¸µç ÆÄÀÏÀ» µÑ °æ·Î: ¹®¼­¿Í °°Àº Æú´õ. ÀúÀåÇÑ Àû ¾ø´Â ¹®¼­¸é ±âº» ¹®¼­ Æú´õ. ÀÌ¸§¿¡ ¾µ ¼ö ¾ø´Â ±ÛÀÚ´Â ¹Ù²Û´Ù.
Private Function EX_OutPath(ByVal wb As Workbook, ByVal fileName As String, ByVal ext As String) As String
    Dim folder As String, c As Variant
    folder = EX_Folder(wb)
    If Len(folder) = 0 Then folder = Application.DefaultFilePath
    For Each c In Array("\", "/", "?", "*", ":", "<", ">", "|", """")
        fileName = Replace(fileName, c, "_")
    Next c
    EX_OutPath = folder & Application.PathSeparator & Trim$(fileName) & "." & ext
End Function
