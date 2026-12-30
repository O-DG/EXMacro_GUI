Attribute VB_Name = "EXMacro"
Option Explicit
' Æú´õÀÇ ÆÄÀÏ ÇÕÄ¡±â - EXMacro·Î ¸¸µç ¸ÅÅ©·Î

' ¹®¼­ ¿· 'ÇÕÄ¥ ÆÄÀÏ' Æú´õ¿¡ µç ¿¢¼¿¡¤CSV ÆÄÀÏÀ» 'ÅëÇÕ' ½ÃÆ® ÇÏ³ª·Î ¸ðÀ¸°í, Ã¹ ¿­¿¡ ¾î´À ÆÄÀÏ¿¡¼­ ¿Ô´ÂÁö Àû½À´Ï´Ù.
Public Sub Æú´õÀÇ_ÆÄÀÏ_ÇÕÄ¡±â()
    Dim wb As Workbook, ws As Worksheet
    Dim v_ÆÄÀÏ¼ö As Variant
    Dim v_Çà¼ö As Variant

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = EX_Use(wb.ActiveSheet, True)
    Application.ScreenUpdating = False

    v_ÆÄÀÏ¼ö = EX_MergeFiles(wb, "ÇÕÄ¥ ÆÄÀÏ", "ÅëÇÕ", True, False, True, 1)
    Set ws = EX_Sheet(wb, "ÅëÇÕ")
    ws.Activate
    With EX_Range(ws, "*")
        .Borders.LineStyle = xlContinuous
    End With
    EX_Range(ws, "*").EntireColumn.AutoFit
    v_Çà¼ö = EX_Stat(EX_Data(ws, "A2:A"), "count")
    MsgBox "ÆÄÀÏ " & EX_Text(v_ÆÄÀÏ¼ö) & "°³¿¡¼­ " & EX_Format(v_Çà¼ö, "#,##0") & "ÇàÀ» ¸ð¾Ò½À´Ï´Ù.", vbInformation, "Æú´õÀÇ ÆÄÀÏ ÇÕÄ¡±â"

EX_Exit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox EX_Reason(wb, Err.Number, Err.Description), vbExclamation, "Æú´õÀÇ ÆÄÀÏ ÇÕÄ¡±â"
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

Private Function EX_Stat(ByVal rng As Range, ByVal func As String) As Double
    With Application.WorksheetFunction
        If func = "count" Then
            EX_Stat = .CountA(rng)
        ElseIf .Count(rng) > 0 Then
            Select Case func
                Case "sum": EX_Stat = .Sum(rng)
                Case "average": EX_Stat = .Average(rng)
                Case "max": EX_Stat = .Max(rng)
                Case "min": EX_Stat = .Min(rng)
            End Select
        End If
    End With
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

' topÇàºÎÅÍ ¸¶Áö¸· ¼¿±îÁö. °Å±â¿¡ ¾Æ¹«°Íµµ ¾øÀ¸¸é Nothing. header¸é ¾ÕÀÇ ºó ¿­Àº »©°í, names¿Í °°Àº Á¦¸ñÀÌ ´Ù¸¥ Çà¿¡ ÀÖÀ¸¸é ±× ÇàºÎÅÍ´Ù.
Private Function EX_From(ByVal ws As Worksheet, ByVal top As Long, ByVal header As Boolean, ByVal names As Collection) As Range
    Dim rng As Range, last As Long, at As Long
    If header Then at = EX_TitleRow(ws, names)
    If at > 0 Then top = at
    If EX_Last(ws.Cells, True) < top Then Exit Function
    last = EX_DataRow(EX_Range(ws, "*"))
    If last < top Then Exit Function
    Set rng = ws.Range(ws.Cells(top, 1), ws.Cells(last, EX_LastUsed(ws, False)))
    Do While header And rng.Columns.Count > 1
        If Application.WorksheetFunction.CountA(rng.Columns(1)) > 0 Then Exit Do
        Set rng = rng.Offset(0, 1).Resize(, rng.Columns.Count - 1)
    Loop
    Set EX_From = rng
End Function

' src¸¦ dstÀÇ at¹øÂ° ÇàºÎÅÍ ÀÌ¾î ºÙÀÌ°í ´ÙÀ½ ºó ÇàÀ» µ¹·ÁÁØ´Ù. header¸é Á¦¸ñÀÌ °°Àº ¿­³¢¸® ¸ÂÃß°í Ã³À½ º¸´Â Á¦¸ñÀº »õ ¿­·Î ³Ö´Â´Ù.
' names¿¡´Â Áö±Ý±îÁö ÀûÀº Á¦¸ñÀ» ¸ðÀº´Ù.
Private Function EX_Append(ByVal dst As Range, ByVal at As Long, ByVal src As Range, ByVal header As Boolean, ByVal names As Collection) As Long
    Dim map() As Long, taken() As Boolean, t As String, c As Long, k As Long, cols As Long, n As Long, moved As Boolean
    cols = src.Columns.Count
    n = src.Rows.Count
    If header Then
        n = n - 1
        ReDim map(1 To cols): ReDim taken(1 To names.Count + cols)
        For c = 1 To cols
            t = Trim$(EX_Text(src.Cells(1, c).Value))
            ' °°Àº ÀÚ¸®ÀÇ Á¦¸ñÀ» ¸ÕÀú º¸°í, ´Ù¸£¸é ¾Õ¿¡¼­ºÎÅÍ Ã£´Â´Ù. °°Àº Á¦¸ñÀÌ ¿©·¯ ¹ø ³ª¿À¸é Â÷·Ê·Î Â¦Áþ´Â´Ù.
            If c <= names.Count Then If names(c) = t And Not taken(c) Then map(c) = c
            For k = 1 To names.Count
                If map(c) > 0 Then Exit For
                If names(k) = t And Not taken(k) Then map(c) = k
            Next k
            If map(c) = 0 Then
                names.Add t
                map(c) = names.Count
                EX_Values src.Cells(1, c), dst.Offset(0, names.Count - 1)
            End If
            taken(map(c)) = True
            If map(c) <> c Then moved = True
        Next c
        If at = 1 Then at = 2
        If n > 0 Then Set src = src.Offset(1).Resize(n)
    End If
    EX_Append = at + n
    If n = 0 Then Exit Function
    If Not moved Then EX_Values src, dst.Offset(at - 1): Exit Function
    For c = 1 To cols
        EX_Values src.Columns(c), dst.Offset(at - 1, map(c) - 1)
    Next c
End Function

' Æú´õÀÇ ¿¢¼¿ ÆÄÀÏ(xlsx, xlsm, xlsb, xls, csv)À» Â÷·Ê·Î ÀÐ¾î dstName ½ÃÆ®¿¡ ÀÌ¾î ºÙÀÌ°í ÆÄÀÏ ¼ö¸¦ µ¹·ÁÁØ´Ù.
' folder¸¦ ºñ¿ì¸é ¹®¼­¿Í °°Àº Æú´õ, ÀÌ¸§¸¸ ÀûÀ¸¸é ±× ¾ÈÀÇ Æú´õ´Ù. withNameÀÌ¸é Ã¹ ¿­¿¡ ÆÄÀÏ ÀÌ¸§À» Àû´Â´Ù. topÇàºÎÅÍ ÀÐ´Â´Ù.
Private Function EX_MergeFiles(ByVal wb As Workbook, ByVal folder As String, ByVal dstName As String, _
        ByVal header As Boolean, ByVal allSheets As Boolean, ByVal withName As Boolean, ByVal top As Long) As Long
    Dim files As New Collection, names As New Collection, dst As Worksheet, book As Workbook, b As Workbook, sh As Worksheet, src As Range
    Dim f As Variant, base As String, label As String, failed As String, at As Long, first As Long, security As Long, mine As Boolean
    If Not (folder Like "?:\*" Or folder Like "\\*") Then
        base = EX_Folder(wb)
        If Len(base) = 0 Then Err.Raise vbObjectError + 8, , "¹®¼­¸¦ ¸ÕÀú ÀúÀåÇÏ¼¼¿ä. ÇÕÄ¥ ÆÄÀÏÀº ¹®¼­¿Í °°Àº Æú´õ¸¦ ±âÁØÀ¸·Î Ã£½À´Ï´Ù."
        folder = base & "\" & folder
    End If
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    If Len(Dir$(folder, vbDirectory)) = 0 Then Err.Raise vbObjectError + 8, , "Æú´õ¸¦ Ã£À» ¼ö ¾ø½À´Ï´Ù: " & folder
    f = Dir$(folder & "*.*")
    Do While Len(f) > 0
        If (LCase$(f) Like "*.xls" Or LCase$(f) Like "*.xls[xmb]" Or LCase$(f) Like "*.csv") And Left$(f, 2) <> "~$" Then
            ' ÀÌ ¹®¼­ ÀÚ½ÅÀº »«´Ù. (¸ÅÅ©·Î¸¦ ³Ö±â ÀüÀÇ .xlsxµµ ÀÌ¸§ÀÌ °°´Ù)
            If StrComp(EX_BaseName(f), EX_BaseName(wb.Name), vbTextCompare) <> 0 Then EX_AddSorted files, f
        End If
        f = Dir$()
    Loop
    If files.Count = 0 Then Err.Raise vbObjectError + 8, , "ÇÕÄ¥ ¿¢¼¿ ÆÄÀÏÀÌ ¾ø½À´Ï´Ù: " & folder
    Set dst = EX_AddSheet(wb, dstName, "clear")
    If withName And header Then dst.Cells(1, 1).Value = "ÆÄÀÏ"
    at = 1
    security = Application.AutomationSecurity
    Application.AutomationSecurity = 3 ' ÀÐ´Â ÆÄÀÏ¿¡ µç ¸ÅÅ©·Î´Â ½ÇÇàÇÏÁö ¾Ê´Â´Ù.
    On Error GoTo Failure
    For Each f In files
        Set book = Nothing
        For Each b In Workbooks
            If StrComp(b.Name, f, vbTextCompare) = 0 Then Set book = b
        Next b
        If book Is Nothing Then
            If LCase$(f) Like "*.csv" Then
                Set book = EX_OpenCsv(folder & f)
            Else
                ' ¾ÏÈ£¸¦ ÁÖ¸é ¾ÏÈ£ Ã¢ÀÌ ¶ß´Â ´ë½Å ¿À·ù°¡ ³­´Ù. ¾ÏÈ£°¡ ¾ø´Â ÆÄÀÏ¿¡´Â ¿µÇâÀÌ ¾ø´Ù.
                Set book = Workbooks.Open(Filename:=folder & f, UpdateLinks:=0, ReadOnly:=True, Password:="-", AddToMru:=False)
            End If
            mine = True
        End If
        For Each sh In book.Worksheets
            If sh.Visible = xlSheetVisible Then
                EX_ShowAll sh
                Set src = EX_From(sh, top, header, names)
                If Not src Is Nothing Then
                    first = IIf(header And at = 1, 2, at)
                    at = EX_Append(dst.Cells(1, IIf(withName, 2, 1)), at, src, header, names)
                    label = EX_BaseName(f) & IIf(allSheets, " / " & sh.Name, "")
                    If withName And at > first Then dst.Cells(first, 1).Resize(at - first).Value = EX_Safe(label)
                End If
                If Not allSheets Then Exit For
            End If
        Next sh
        If mine Then book.Close SaveChanges:=False
        mine = False
        EX_MergeFiles = EX_MergeFiles + 1
    Next f
Finish:
    On Error Resume Next
    If mine Then book.Close SaveChanges:=False
    Application.AutomationSecurity = security
    wb.Activate
    On Error GoTo 0
    If Len(failed) > 0 Then Err.Raise vbObjectError + 9, , failed
    Exit Function
Failure:
    failed = "'" & f & "' ÆÄÀÏÀ» ÇÕÄ¡Áö ¸øÇß½À´Ï´Ù. " & Err.Description
    Resume Finish
End Function

' CSV¸¦ ÀÐ¾î ½ÃÆ® ÇÏ³ªÂ¥¸® »õ ¹®¼­·Î µ¹·ÁÁØ´Ù.
' Excel·Î ¹Ù·Î ¿­¸é ÇÑ±ÛÀÌ ±úÁö°Å³ª(UTF-8) 007ÀÌ 7·Î, 1/2ÀÌ ³¯Â¥·Î ¹Ù²î¾î¼­ Á÷Á¢ ÀÐ´Â´Ù.
Private Function EX_OpenCsv(ByVal path As String) As Workbook
    Dim s As String, sep As String, cell As String, f As String, shown As String, errText As String, data() As Variant
    Dim at As Long, r As Long, c As Long, rowCount As Long, colCount As Long, first As Long, pass As Long, code As Boolean, last As Boolean
    s = Replace(Replace(EX_ReadText(path), vbCrLf, vbLf), vbCr, vbLf)
    ' Ã¹ Çà¿¡ ½°Ç¥°¡ ¾øÀ¸¸é ÅÇÀÌ³ª ;·Î ³ª´« °ÍÀ¸·Î º»´Ù.
    f = Left$(s, InStr(s & vbLf, vbLf) - 1)
    sep = ","
    If InStr(f, ",") = 0 Then sep = IIf(InStr(f, vbTab) > 0, vbTab, IIf(InStr(f, ";") > 0, ";", ","))
    For pass = 1 To 2 ' Å©±â¸¦ ¸ÕÀú ¼¼°í Ã¤¿î´Ù.
        at = 1: r = 1: c = 0
        Do While at <= Len(s)
            c = c + 1
            last = EX_CsvCell(s, at, sep, cell)
            If pass = 2 Then data(r, c) = cell
            If c > colCount Then colCount = c
            rowCount = r
            If last Then r = r + 1: c = 0
        Loop
        If pass = 1 And rowCount > 0 Then ReDim data(1 To rowCount, 1 To colCount)
    Next pass
    Set EX_OpenCsv = Workbooks.Add(xlWBATWorksheet)
    On Error GoTo Failure
    With EX_OpenCsv.Worksheets(1)
        .Name = EX_SheetName(EX_BaseName(Mid$(path, InStrRev(path, "\") + 1)))
        For c = 1 To colCount
            ' °°Àº ¿­¿¡¼­ 007Àº ±ÛÀÚ, 123Àº ¼ýÀÚ°¡ µÇ¸é Ã£±â¿Í Á¤·ÄÀÌ ¾î±ß³­´Ù.
            code = False
            For r = 1 To rowCount
                If EX_IsCode(data(r, c)) Then code = True: Exit For
            Next r
            first = 1
            shown = "General"
            For r = 1 To rowCount
                data(r, c) = EX_CsvValue(data(r, c), code, f)
                If f = "General" And shown = "#,##0" Then f = shown
                ' Ç¥½Ã Çü½ÄÀÌ °°Àº Ä­Àº ÇÑ²¨¹ø¿¡ ¹Ù²Û´Ù. ±ÛÀÚ¿Í ºóÄ­Àº Çü½ÄÀ» °¡¸®Áö ¾Ê´Â´Ù.
                If Len(f) > 0 And f <> shown Then
                    If shown <> "General" Then .Range(.Cells(first, c), .Cells(r - 1, c)).NumberFormat = shown
                    first = r
                    shown = f
                End If
            Next r
            If shown <> "General" Then .Range(.Cells(first, c), .Cells(rowCount, c)).NumberFormat = shown
        Next c
        If rowCount > 0 Then .Cells(1, 1).Resize(rowCount, colCount).Value2 = data
    End With
    Exit Function
Failure:
    errText = Err.Description
    On Error Resume Next
    EX_OpenCsv.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise vbObjectError + 9, , errText
End Function

' ±ÛÀÚ ÆÄÀÏÀ» ÀÐ´Â´Ù. UTF-8ÀÌ ¾Æ´Ï¸é ÇÑ±¹¾î WindowsÀÇ ±ÛÀÚ(CP949)·Î º»´Ù.
Private Function EX_ReadText(ByVal path As String) As String
    Dim b() As Byte, n As Integer
    n = FreeFile
    Open path For Binary Access Read Shared As #n
    If LOF(n) > 0 Then
        ReDim b(LOF(n) - 1)
        Get #n, , b
    Else
        ReDim b(0)
        b(0) = 10
    End If
    Close #n
    If UBound(b) > 0 Then
        If b(0) = &HFF And b(1) = &HFE Then EX_ReadText = b: EX_ReadText = Mid$(EX_ReadText, 2): Exit Function
    End If
    If Not EX_Utf8(b, EX_ReadText) Then EX_ReadText = StrConv(b, vbUnicode, 1042)
End Function

' UTF-8·Î Ç®¾î text¿¡ ´ã´Â´Ù. UTF-8ÀÌ ¾Æ´Ï¸é False
Private Function EX_Utf8(ByRef b() As Byte, ByRef text As String) As Boolean
    Dim out() As Byte, i As Long, n As Long, k As Long, code As Long, more As Long
    ReDim out(2 * UBound(b) + 1)
    If UBound(b) > 1 Then If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then i = 3
    Do While i <= UBound(b)
        code = b(i)
        Select Case code
            Case Is < &H80: more = 0
            Case &HC2 To &HDF: more = 1: code = code And &H1F
            Case &HE0 To &HEF: more = 2: code = code And &HF
            Case &HF0 To &HF4: more = 3: code = code And 7
            Case Else: Exit Function
        End Select
        If i + more > UBound(b) Then Exit Function
        For k = i + 1 To i + more
            If (b(k) And &HC0) <> &H80 Then Exit Function
            code = code * 64 + (b(k) And &H3F)
        Next k
        i = i + more + 1
        If code > 65535 Then ' ±×¸² ±ÛÀÚ´Â µÎ ÀÚ¸®·Î ³ª´² ´ã´Â´Ù.
            code = code - 65536
            out(n) = (code \ 1024) And 255
            out(n + 1) = 216 + code \ 262144
            n = n + 2
            code = 56320 + (code And 1023)
        End If
        out(n) = code And 255
        out(n + 1) = code \ 256
        n = n + 2
    Loop
    If n > 0 Then
        ReDim Preserve out(n - 1)
        text = out
    End If
    EX_Utf8 = True
End Function

' at ÀÚ¸®¿¡¼­ ÇÑ Ä­À» ÀÐ°í atÀ» ´ÙÀ½ Ä­À¸·Î ¿Å±ä´Ù. ÇàÀÇ ¸¶Áö¸· Ä­ÀÌ¸é True
Private Function EX_CsvCell(ByRef s As String, ByRef at As Long, ByVal sep As String, ByRef cell As String) As Boolean
    Dim c As String, first As Long, quoted As Boolean
    cell = ""
    first = at
    Do
        c = Mid$(s, at, 1)
        If Len(c) = 0 Or (Not quoted And (c = sep Or c = vbLf)) Then
            cell = cell & Mid$(s, first, at - first)
            at = at + 1
            EX_CsvCell = c <> sep
            Exit Function
        ElseIf c = """" And quoted Then
            cell = cell & Mid$(s, first, at - first)
            If Mid$(s, at + 1, 1) = """" Then
                cell = cell & """"
                at = at + 1
            Else
                quoted = False
            End If
            first = at + 1
        ElseIf c = """" And first = at And Len(cell) = 0 Then
            quoted = True
            first = at + 1
        End If
        at = at + 1
    Loop
End Function

' ¼ýÀÚ·Î ¹Ù²Ù¸é ´Ù¸¥ ¹øÈ£°¡ µÇ´Â ±ÛÀÚÀÎÁö: 0À¸·Î ½ÃÀÛÇÏ°Å³ª ExcelÀÌ ´ãÁö ¸øÇÏ´Â 16ÀÚ¸® ÀÌ»ó
Private Function EX_IsCode(ByVal s As String) As Boolean
    s = Trim$(s)
    If Not s Like "*[!0-9]*" Then EX_IsCode = Len(s) > 15 Or s Like "0*[1-9]*"
End Function

' CSV ÇÑ Ä­ÀÇ ±ÛÀÚ¸¦ ¼ýÀÚ, ³¯Â¥, ±ÛÀÚ °¡¿îµ¥ ¾Ë¸ÂÀº °ªÀ¸·Î ¹Ù²Û´Ù. f¿¡´Â Ç¥½Ã Çü½ÄÀ» ´ã´Â´Ù(±ÛÀÚ¸é ºñ¿ò).
' code¸é ¼ýÀÚ¸¸ µç ¹øÈ£µµ ±ÛÀÚ·Î µÐ´Ù.
Private Function EX_CsvValue(ByVal s As String, ByVal code As Boolean, ByRef f As String) As Variant
    Dim t As String
    f = ""
    If Len(s) = 0 Then Exit Function
    t = Trim$(s)
    If t Like "=""*""" Then ' ="007"Àº ¼ýÀÚ·Î ¹Ù²îÁö ¸»¶ó°í ºÙÀÎ ²ÃÀÌ´Ù.
        If InStr(3, t, """") = Len(t) Then EX_CsvValue = "'" & Mid$(t, 3, Len(t) - 3): Exit Function
    End If
    If LCase$(t) = "true" Or LCase$(t) = "false" Then EX_CsvValue = (LCase$(t) = "true"): Exit Function
    If t Like "[-+.0-9¿À]*" Then
        EX_CsvValue = EX_CsvNumber(t, code, f)
        If IsEmpty(EX_CsvValue) Then EX_CsvValue = EX_CsvDate(t, f)
    End If
    If IsEmpty(EX_CsvValue) Then EX_CsvValue = EX_Safe(s)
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

' ÀÌ¸§ ¼ø¼­¿¡ ¸Â´Â ÀÚ¸®¿¡ ³Ö´Â´Ù. ¼ýÀÚ´Â Å©±â·Î °ßÁÖ¾î 2¿ùÀÌ 10¿ùº¸´Ù ¾Õ¼±´Ù.
Private Sub EX_AddSorted(ByVal list As Collection, ByVal item As String)
    Dim i As Long
    For i = 1 To list.Count
        If StrComp(LCase$(EX_NameKey(item)), LCase$(EX_NameKey(list(i))), vbBinaryCompare) < 0 Then list.Add item, Before:=i: Exit Sub
    Next i
    list.Add item
End Sub

' ¼ýÀÚ¸¶´Ù ¾Õ¿¡ 0À» Ã¤¿ö ¿­ ÀÚ¸®·Î ¸ÂÃá ÀÌ¸§
Private Function EX_NameKey(ByVal s As String) As String
    Dim i As Long, digits As String
    For i = 1 To Len(s) + 1
        If Mid$(s, i, 1) Like "#" Then
            digits = digits & Mid$(s, i, 1)
        Else
            If Len(digits) > 0 Then EX_NameKey = EX_NameKey & String$(IIf(Len(digits) < 10, 10 - Len(digits), 0), "0") & digits
            EX_NameKey = EX_NameKey & Mid$(s, i, 1)
            digits = ""
        End If
    Next i
End Function

' È®ÀåÀÚ¸¦ »« ÆÄÀÏ ÀÌ¸§
Private Function EX_BaseName(ByVal fileName As String) As String
    EX_BaseName = fileName
    If InStrRev(fileName, ".") > 1 Then EX_BaseName = Left$(fileName, InStrRev(fileName, ".") - 1)
End Function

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
