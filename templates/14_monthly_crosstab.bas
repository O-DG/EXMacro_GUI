Attribute VB_Name = "EXMacro"
Option Explicit
' ¿ùº° Áý°èÇ¥ ¸¸µé±â - EXMacro·Î ¸¸µç ¸ÅÅ©·Î

' 'ÁöÃâ' ½ÃÆ®¸¦ ºÎ¼­(B¿­)º°, 1~12¿ù·Î ³ª´² ´õÇÑ Ç¥¸¦ '¿ùº°Áý°è' ½ÃÆ®¿¡ ¸¸µì´Ï´Ù. ÇÇ¹þ Å×ÀÌºíÀ» ¸ô¶óµµ µË´Ï´Ù.
Public Sub ¿ùº°_Áý°èÇ¥_¸¸µé±â()
    Dim wb As Workbook, ws As Worksheet
    Dim v_¿¬µµ As Variant
    Dim v_³¡Çà As Variant
    Dim v_ÇÕ°èÇà As Variant
    Dim ans1 As String

    On Error GoTo EX_Fail
    Set wb = ActiveWorkbook
    Set ws = EX_Use(wb.ActiveSheet, True)
    Application.ScreenUpdating = False

    ans1 = InputBox("¾î´À ÇØ¸¦ Áý°èÇÒ±î¿ä? (¿¹: 2026)", "¿ùº° Áý°èÇ¥ ¸¸µé±â", "2026")
    If StrPtr(ans1) = 0 Then GoTo EX_Exit
    v_¿¬µµ = ans1
    Call EX_AddSheet(wb, "¿ùº°Áý°è", "clear")
    EX_CrossSummary EX_Data(EX_Sheet(wb, "ÁöÃâ"), "*"), Array(2), 4, "sum", True, EX_AddSheet(wb, "¿ùº°Áý°è", "keep").Range("A1"), 1, EX_Text(v_¿¬µµ)
    Set ws = EX_Sheet(wb, "¿ùº°Áý°è")
    ws.Activate
    v_³¡Çà = EX_Stat(EX_Data(ws, "A1:A"), "count")
    v_ÇÕ°èÇà = EX_Num(v_³¡Çà) + 1
    With EX_Range(ws, "*")
        .Borders.LineStyle = xlContinuous
    End With
    With EX_Range(ws, "B2:N")
        .NumberFormat = "#,##0"
    End With
    With ws.Range("A1:N1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With
    With EX_Range(ws, "A" & EX_Text(v_ÇÕ°èÇà) & ":N" & EX_Text(v_ÇÕ°èÇà))
        .Font.Bold = True
        .Interior.Color = RGB(255, 235, 156)
    End With
    EX_Range(ws, "*").EntireColumn.AutoFit
    MsgBox EX_Text(v_¿¬µµ) & "³â ¿ùº° Áý°èÇ¥¸¦ ¸¸µé¾ú½À´Ï´Ù.", vbInformation, "¿ùº° Áý°èÇ¥ ¸¸µé±â"

EX_Exit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
EX_Fail:
    MsgBox EX_Reason(wb, Err.Number, Err.Description), vbExclamation, "¿ùº° Áý°èÇ¥ ¸¸µé±â"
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

' ¹­À» ¿­µéÀÇ °ªÀ» ÀÌÀº ±ÛÀÚ. ¸ðµÎ ºñ¾úÀ¸¸é ºó ±ÛÀÚ
Private Function EX_GroupKey(ByRef data As Variant, ByVal r As Long, ByRef keyCols As Variant) As String
    Dim c As Variant, filled As Boolean, t As String
    For Each c In keyCols
        t = Trim$(EX_Text(data(r, c)))
        If Len(t) > 0 Then filled = True
        EX_GroupKey = EX_GroupKey & t & vbNullChar
    Next c
    If Not filled Then EX_GroupKey = ""
End Function

' dataÀÇ rowÇà¿¡¼­ ¹­À» ¿­µéÀÇ °ªÀ» outÀÇ rÇà¿¡ Àû´Â´Ù. row°¡ 0ÀÌ¸é 'Ç×¸ñ'ÀÌ¶ó°í Àû´Â´Ù.
Private Sub EX_GroupNames(ByRef out As Variant, ByVal r As Long, ByRef data As Variant, ByVal row As Long, ByRef keyCols As Variant)
    Dim c As Long
    For c = 1 To UBound(keyCols) + 1
        out(r, c) = "Ç×¸ñ" & IIf(UBound(keyCols) > 0, CStr(c), "")
        If row > 0 Then
            out(r, c) = EX_Safe(data(row, keyCols(c - 1)))
            If UBound(keyCols) > 0 Then If Len(Trim$(EX_Text(data(row, keyCols(c - 1))))) = 0 Then out(r, c) = "(ºóÄ­)"
        End If
    Next c
End Sub

' ÀÌÀü Áý°è °á°ú(Ã¹ ¿­¿¡¼­ ÀÌ¾îÁø Çà)¸¦ Áö¿î´Ù.
Private Sub EX_ClearOld(ByVal dst As Range, ByVal wide As Long)
    Dim i As Long
    Do While Not IsEmpty(dst.Offset(i, 0).Value)
        i = i + 1
    Loop
    If i > 0 Then dst.Resize(i, wide).ClearContents
End Sub

' keyCols °ªº°·Î, byColÀÇ °ª¸¶´Ù °¡·Î·Î ³ª´² valColÀ» Áý°èÇÑ´Ù. ¸Ç µÚ¿Í ¸Ç ¾Æ·¡¿¡ ÇÕ°è¸¦ µÐ´Ù.
' yearText°¡ "-"°¡ ¾Æ´Ï¸é byColÀº ³¯Â¥°í 1~12¿ù·Î ³ª´«´Ù. ±×¶§ yearText´Â Áý°èÇÒ ÇØÀÌ°í, ºñ¾úÀ¸¸é ¸ðµç ÇØ¸¦ ´õÇÑ´Ù.
Private Sub EX_CrossSummary(ByVal src As Range, ByVal keyCols As Variant, ByVal valCol As Long, ByVal func As String, _
        ByVal header As Boolean, ByVal dst As Range, ByVal byCol As Long, ByVal yearText As String)
    Dim keys As Object, parts As Object, names As New Collection, data As Variant, out() As Variant, cnt() As Long, labelText As String, k As String
    Dim v As Variant, d As Variant, r As Variant, c As Variant, i As Long, n As Long, m As Long, last As Long, yr As Long, at As Long, dated As Boolean
    If yearText <> "-" Then
        yr = Val(Trim$(yearText))
        If yr = 0 And Len(Trim$(yearText)) > 0 Then Err.Raise vbObjectError + 7, , "Áý°èÇÒ ÇØ¸¦ ¼ýÀÚ·Î ÀûÀ¸¼¼¿ä: " & yearText
        If yr > 0 And yr < 100 Then yr = yr + 2000
    End If
    Select Case func
        Case "average": labelText = "Æò±Õ"
        Case "max": labelText = "ÃÖ´ñ°ª"
        Case "min": labelText = "ÃÖ¼Ú°ª"
        Case Else: labelText = "ÇÕ°è"
    End Select
    Set keys = CreateObject("Scripting.Dictionary")
    Set parts = CreateObject("Scripting.Dictionary")
    n = src.Rows.Count
    data = src.Resize(n + 1).Value
    If yearText = "-" Then
        For i = IIf(header, 2, 1) To n
            k = EX_PartName(data(i, byCol))
            If Not parts.Exists(k) Then
                If Len(EX_GroupKey(data, i, keyCols)) > 0 Then parts.Add k, 0: EX_AddSorted names, k
                If parts.Count > 300 Then Err.Raise vbObjectError + 14, , "°¡·Î·Î ³ª´­ ¿­¿¡ ¼­·Î ´Ù¸¥ °ªÀÌ 300°¡Áö°¡ ³Ñ½À´Ï´Ù. °ªÀÇ Á¾·ù°¡ ÀûÀº ¿­À» °í¸£¼¼¿ä."
            End If
        Next i
    Else
        For i = 1 To 12
            names.Add i & "¿ù"
        Next i
    End If
    m = UBound(keyCols) + 1
    For i = 1 To names.Count
        parts(names(i)) = m + i
    Next i
    last = m + names.Count + 1
    ReDim out(0 To n + 1, 1 To last): ReDim cnt(0 To n + 1, 1 To last)
    For i = IIf(header, 2, 1) To n
        k = EX_GroupKey(data, i, keyCols)
        at = 0
        If yearText = "-" Then
            If Len(k) > 0 Then at = parts(EX_PartName(data(i, byCol)))
        Else
            d = EX_Day(data(i, byCol))
            If Not IsEmpty(d) Then dated = True: If yr = 0 Or Year(d) = yr Then at = m + Month(d)
        End If
        If Len(k) > 0 And at > 0 Then
            If Not keys.Exists(k) Then
                keys.Add k, keys.Count + 1
                EX_GroupNames out, keys.Count, data, i, keyCols
            End If
            v = data(i, valCol)
            If func = "count" Then
                v = 1#
            ElseIf IsError(v) Or IsEmpty(v) Or VarType(v) = vbString Or VarType(v) = vbBoolean Then
                v = Empty
            End If
            If Not IsEmpty(v) Then
                For Each r In Array(keys(k), 0) ' ¸Ç ¾Æ·¡ ÇÕ°è ÁÙÀº 0Çà¿¡ ¸ðÀº´Ù.
                    For Each c In Array(at, last)
                        cnt(r, c) = cnt(r, c) + 1
                        If func = "max" Or func = "min" Then
                            If cnt(r, c) = 1 Or (CDbl(v) > out(r, c)) = (func = "max") Then out(r, c) = CDbl(v)
                        Else
                            out(r, c) = out(r, c) + CDbl(v)
                        End If
                    Next c
                Next r
            End If
        End If
    Next i
    If yearText <> "-" And Not dated Then Err.Raise vbObjectError + 7, , "¿ùº°·Î ³ª´­ ¿­¿¡ ³¯Â¥°¡ ¾ø½À´Ï´Ù. ³¯Â¥°¡ µç ¿­À» °í¸£¼¼¿ä."
    n = keys.Count + 1
    For i = m + 1 To last
        For r = 0 To keys.Count
            If func = "average" And cnt(r, i) > 0 Then out(r, i) = out(r, i) / cnt(r, i)
        Next r
        out(n, i) = out(0, i)
        If i = last Then out(0, i) = labelText Else out(0, i) = EX_Safe(names(i - m))
    Next i
    EX_GroupNames out, 0, data, IIf(header, 1, 0), keyCols
    out(n, 1) = labelText
    Set dst = dst.Cells(1, 1)
    ' Áö³­¹ø¿¡ °¡·Î·Î ³ª´« °ªÀÌ ´õ ¸¹¾ÒÀ¸¸é ±× ¿­±îÁö Áö¿î´Ù.
    i = 0
    Do While Not IsEmpty(dst.Offset(0, i).Value)
        i = i + 1
    Loop
    EX_ClearOld dst, IIf(yearText = "-" And i > last, i, last)
    dst.Resize(n + 1, last).Value = out
End Sub

' °¡·Î·Î ³ª´­ °ªÀÇ ÀÌ¸§
Private Function EX_PartName(ByVal v As Variant) As String
    EX_PartName = Trim$(EX_Text(v))
    If Len(EX_PartName) = 0 Then EX_PartName = "(ºóÄ­)"
End Function

' ³¯Â¥, ³¯Â¥·Î ÀÐÈ÷´Â ±ÛÀÚ, 20260105 °°Àº ¼ýÀÚ¸¦ ³¯Â¥·Î µ¹·ÁÁØ´Ù. ³¯Â¥°¡ ¾Æ´Ï¸é Empty
Private Function EX_Day(ByVal v As Variant) As Variant
    Dim f As String
    If VarType(v) = vbDate Then EX_Day = v: Exit Function
    If VarType(v) = vbDouble Then If v = Int(v) And v >= 19010101 And v <= 99991231 Then v = CStr(v)
    If VarType(v) <> vbString Then Exit Function
    v = EX_TextDate(v, f)
    If f Like "y*" Then EX_Day = CDate(v)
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
