Attribute VB_Name = "modUtil"
Option Explicit

' Helpers used by every module.
' Pure VBA: no library references and no Windows-only objects, so the same code runs
' in Excel for Windows and Excel for Mac.

' ---------------------------------------------------------------------------
' Text
' ---------------------------------------------------------------------------

' Any cell value as text. Empty, Null and error values become "".
Public Function Txt(ByVal v As Variant) As String
    On Error GoTo Fail
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsError(v) Then Exit Function
    Txt = CStr(v)
    Exit Function
Fail:
    Txt = ""
End Function

' Trim, and collapse tabs, non-breaking spaces and runs of spaces to one space.
Public Function Squash(ByVal raw As String) As String
    Dim t As String
    t = Replace(raw, vbTab, " ")
    t = Replace(t, Chr(160), " ")
    t = Replace(t, vbCr, " ")
    t = Replace(t, vbLf, " ")
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    Squash = Trim$(t)
End Function

' "  harbor   POINT supply " -> "Harbor Point Supply"
Public Function ProperCase(ByVal raw As String) As String
    Dim words() As String, i As Long, w As String
    words = Split(LCase$(Squash(raw)), " ")
    For i = 0 To UBound(words)
        w = words(i)
        If Len(w) > 0 Then words(i) = UCase$(Left$(w, 1)) & Mid$(w, 2)
    Next i
    ProperCase = Join(words, " ")
End Function

Public Function IsAllDigits(ByVal s As String) As Boolean
    Dim i As Long, ch As String
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch < "0" Or ch > "9" Then Exit Function
    Next i
    IsAllDigits = True
End Function

Public Function Pad2(ByVal n As Long) As String
    Pad2 = Right$("0" & CStr(n), 2)
End Function

' A config cell as text: numbers with a point for decimals, dates as yyyy-mm-dd.
Public Function CellText(ByVal v As Variant) As String
    Select Case VarType(v)
        Case 2, 3, 4, 5, 6, 14, 20
            CellText = NumText(CDbl(v))
        Case 7
            If CDbl(v) = Int(CDbl(v)) Then
                CellText = IsoDate(v)
            Else
                CellText = IsoDateTime(v)
            End If
        Case Else
            CellText = Squash(Txt(v))
    End Select
End Function

' A number as text with a point for decimals, whatever the computer's locale.
Public Function NumText(ByVal n As Double) As String
    NumText = Trim$(Str$(n))
End Function

' ---------------------------------------------------------------------------
' Dates
' ---------------------------------------------------------------------------

Public Function IsoDate(ByVal d As Date) As String
    IsoDate = CStr(Year(d)) & "-" & Pad2(Month(d)) & "-" & Pad2(Day(d))
End Function

Public Function IsoDateTime(ByVal d As Date) As String
    IsoDateTime = IsoDate(d) & " " & Pad2(Hour(d)) & ":" & Pad2(Minute(d))
End Function

Public Function Stamp(ByVal d As Date) As String
    Stamp = CStr(Year(d)) & Pad2(Month(d)) & Pad2(Day(d)) & "-" & _
            Pad2(Hour(d)) & Pad2(Minute(d)) & Pad2(Second(d))
End Function

Public Function MonthNumber(ByVal monthText As String) As Long
    Dim pos As Long
    If Len(monthText) < 3 Then Exit Function
    pos = InStr(1, "JANFEBMARAPRMAYJUNJULAUGSEPOCTNOVDEC", UCase$(Left$(monthText, 3)))
    If pos > 0 Then
        If (pos - 1) Mod 3 = 0 Then MonthNumber = (pos - 1) \ 3 + 1
    End If
End Function

' Reads the date formats people actually send, without relying on the computer's
' regional settings: 2026-12-21, 12/21/2026, 21-Dec-2026, Dec 21, 2026 and 20261221,
' each with an optional time such as 14:05, 14:05:30 or 2:05 PM.
' Returns False for anything that is not a real date (2026-02-30 included).
Public Function TryParseDate(ByVal rawText As String, ByRef result As Date) As Boolean
    Dim s As String, tokens() As String, i As Long, timeAt As Long
    Dim datePart As String, timePart As String, ampm As String
    Dim y As Long, m As Long, d As Long, hh As Long, nn As Long, ss As Long
    Dim p() As String, q() As String

    s = Squash(rawText)
    If Len(s) = 0 Then Exit Function
    If Len(s) >= 16 Then
        If Mid$(s, 11, 1) = "T" And Mid$(s, 5, 1) = "-" Then s = Left$(s, 10) & " " & Mid$(s, 12)
    End If

    tokens = Split(s, " ")
    timeAt = -1
    For i = 0 To UBound(tokens)
        If InStr(tokens(i), ":") > 0 Then
            timeAt = i
            Exit For
        End If
    Next i
    If timeAt = 0 Then Exit Function

    If timeAt = -1 Then
        datePart = s
    Else
        For i = 0 To timeAt - 1
            If i > 0 Then datePart = datePart & " "
            datePart = datePart & tokens(i)
        Next i
        For i = timeAt To UBound(tokens)
            timePart = timePart & tokens(i)
        Next i
    End If

    If datePart Like "####-##-##" Then
        y = CLng(Left$(datePart, 4))
        m = CLng(Mid$(datePart, 6, 2))
        d = CLng(Mid$(datePart, 9, 2))
    ElseIf datePart Like "########" Then
        y = CLng(Left$(datePart, 4))
        m = CLng(Mid$(datePart, 5, 2))
        d = CLng(Mid$(datePart, 7, 2))
    ElseIf datePart Like "*/*/*" Then
        p = Split(datePart, "/")
        If UBound(p) <> 2 Then Exit Function
        If Not (IsAllDigits(p(0)) And IsAllDigits(p(1)) And IsAllDigits(p(2))) Then Exit Function
        If Len(p(2)) <> 4 Then Exit Function
        m = CLng(p(0))
        d = CLng(p(1))
        y = CLng(p(2))
    ElseIf datePart Like "*-*-*" Then
        p = Split(datePart, "-")
        If UBound(p) <> 2 Then Exit Function
        If Not (IsAllDigits(p(0)) And IsAllDigits(p(2))) Then Exit Function
        If Len(p(2)) <> 4 Then Exit Function
        d = CLng(p(0))
        m = MonthNumber(p(1))
        y = CLng(p(2))
    Else
        p = Split(Replace(datePart, ",", ""), " ")
        If UBound(p) <> 2 Then Exit Function
        If Not (IsAllDigits(p(1)) And IsAllDigits(p(2))) Then Exit Function
        If Len(p(2)) <> 4 Then Exit Function
        m = MonthNumber(p(0))
        d = CLng(p(1))
        y = CLng(p(2))
    End If

    If m < 1 Or m > 12 Or d < 1 Or d > 31 Or y < 1900 Or y > 2100 Then Exit Function
    If Day(DateSerial(y, m, d)) <> d Then Exit Function

    If Len(timePart) > 0 Then
        timePart = UCase$(timePart)
        If Right$(timePart, 2) = "AM" Or Right$(timePart, 2) = "PM" Then
            ampm = Right$(timePart, 2)
            timePart = Left$(timePart, Len(timePart) - 2)
        End If
        q = Split(timePart, ":")
        If UBound(q) < 1 Or UBound(q) > 2 Then Exit Function
        For i = 0 To UBound(q)
            If Not IsAllDigits(q(i)) Then Exit Function
        Next i
        hh = CLng(q(0))
        nn = CLng(q(1))
        If UBound(q) = 2 Then ss = CLng(q(2))
        If Len(ampm) > 0 Then
            If hh < 1 Or hh > 12 Then Exit Function
            If ampm = "AM" And hh = 12 Then hh = 0
            If ampm = "PM" And hh < 12 Then hh = hh + 12
        End If
        If hh > 23 Or nn > 59 Or ss > 59 Then Exit Function
    End If

    result = DateSerial(y, m, d) + TimeSerial(hh, nn, ss)
    TryParseDate = True
End Function

' ---------------------------------------------------------------------------
' Numbers and IDs
' ---------------------------------------------------------------------------

' "$1,234.50" -> 1234.5, "(45.00)" -> -45. Returns False for anything else.
Public Function TryParseNumber(ByVal rawText As String, ByRef result As Double) As Boolean
    Dim s As String, neg As Boolean, i As Long, ch As String, dots As Long
    s = Squash(rawText)
    s = Replace(s, "$", "")
    s = Replace(s, ",", "")
    s = Replace(s, " ", "")
    If Len(s) = 0 Then Exit Function
    If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then
        neg = True
        s = Mid$(s, 2, Len(s) - 2)
    End If
    If Left$(s, 1) = "-" Then
        neg = Not neg
        s = Mid$(s, 2)
    End If
    If Len(s) = 0 Or s = "." Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = "." Then
            dots = dots + 1
            If dots > 1 Then Exit Function
        ElseIf ch < "0" Or ch > "9" Then
            Exit Function
        End If
    Next i
    result = Val(s)
    If neg Then result = -result
    TryParseNumber = True
End Function

' A US National Provider Identifier: 10 digits whose last digit is a Luhn check digit
' computed with the prefix 80840.
Public Function IsValidNpi(ByVal npi As String) As Boolean
    Dim s As String, i As Long, digit As Long, total As Long, dbl As Boolean
    s = Trim$(npi)
    If Len(s) <> 10 Or Not IsAllDigits(s) Then Exit Function
    s = "80840" & s
    For i = Len(s) To 1 Step -1
        digit = CLng(Mid$(s, i, 1))
        If dbl Then
            digit = digit * 2
            If digit > 9 Then digit = digit - 9
        End If
        total = total + digit
        dbl = Not dbl
    Next i
    IsValidNpi = (total Mod 10 = 0)
End Function

' ---------------------------------------------------------------------------
' CSV files
' ---------------------------------------------------------------------------

' Splits one CSV line into a 0-based array. Handles quoted fields, commas inside quotes
' and "" for a quote character.
Public Function ParseCsvLine(ByVal csvLine As String) As Variant
    Dim fields() As String, n As Long, i As Long, ch As String, cur As String, inQuotes As Boolean
    ReDim fields(0 To 0)
    i = 1
    Do While i <= Len(csvLine)
        ch = Mid$(csvLine, i, 1)
        If inQuotes Then
            If ch = """" Then
                If Mid$(csvLine, i + 1, 1) = """" Then
                    cur = cur & """"
                    i = i + 1
                Else
                    inQuotes = False
                End If
            Else
                cur = cur & ch
            End If
        ElseIf ch = """" Then
            inQuotes = True
        ElseIf ch = "," Then
            ReDim Preserve fields(0 To n)
            fields(n) = cur
            n = n + 1
            cur = ""
        Else
            cur = cur & ch
        End If
        i = i + 1
    Loop
    ReDim Preserve fields(0 To n)
    fields(n) = cur
    ParseCsvLine = fields
End Function

Public Function StripBom(ByVal s As String) As String
    If Left$(s, 3) = Chr(239) & Chr(187) & Chr(191) Then
        StripBom = Mid$(s, 4)
    Else
        StripBom = s
    End If
End Function

' Reads a CSV file. header: 0-based array of column names. data: 1-based 2D array
' (row, column) of text. fieldCounts: number of values found on each row, so rows with
' too many or too few values can be reported. Returns the number of data rows.
Public Function ReadCsv(ByVal filePath As String, ByRef header As Variant, ByRef data As Variant, _
                        ByRef fieldCounts As Variant) As Long
    Dim f As Integer, textLine As String, lines As Collection, values As Variant, item As Variant
    Dim r As Long, c As Long, nCols As Long, nRows As Long
    Dim grid() As String, counts() As Long, allLines() As String

    Set lines = New Collection
    f = FreeFile
    Open filePath For Input As #f
    Do While Not EOF(f)
        Line Input #f, textLine
        If Len(Trim$(textLine)) > 0 Then lines.Add textLine
    Loop
    Close #f
    If lines.Count = 0 Then Exit Function
    ' Indexed access to a Collection behaves differently across hosts; For Each doesn't.
    ReDim allLines(1 To lines.Count)
    r = 0
    For Each item In lines
        r = r + 1
        allLines(r) = item
    Next item

    header = ParseCsvLine(StripBom(allLines(1)))
    nCols = UBound(header) + 1
    For c = 0 To nCols - 1
        header(c) = Squash(header(c))
    Next c
    nRows = lines.Count - 1
    If nRows = 0 Then Exit Function

    ReDim grid(1 To nRows, 1 To nCols)
    ReDim counts(1 To nRows)
    For r = 1 To nRows
        values = ParseCsvLine(allLines(r + 1))
        counts(r) = UBound(values) + 1
        For c = 0 To nCols - 1
            If c <= UBound(values) Then grid(r, c + 1) = values(c)
        Next c
    Next r
    data = grid
    fieldCounts = counts
    ReadCsv = nRows
End Function

' ---------------------------------------------------------------------------
' Files and folders (Windows and Mac)
' ---------------------------------------------------------------------------

Public Function PathSep() As String
    If InStr(ThisWorkbook.Path, "\") > 0 Then
        PathSep = "\"
    Else
        PathSep = "/"
    End If
End Function

Public Function JoinPath(ByVal folder As String, ByVal child As String) As String
    If Right$(folder, 1) = "\" Or Right$(folder, 1) = "/" Then
        JoinPath = folder & child
    Else
        JoinPath = folder & PathSep() & child
    End If
End Function

Public Function FolderExists(ByVal folder As String) As Boolean
    On Error Resume Next
    FolderExists = (Len(Dir(folder, vbDirectory)) > 0)
End Function

Public Function FileExists(ByVal filePath As String) As Boolean
    On Error Resume Next
    FileExists = (Len(Dir(filePath)) > 0)
End Function

Public Sub EnsureFolder(ByVal folder As String)
    If Not FolderExists(folder) Then MkDir folder
End Sub

Public Function FileNameOf(ByVal filePath As String) As String
    Dim i As Long
    For i = Len(filePath) To 1 Step -1
        If Mid$(filePath, i, 1) = "\" Or Mid$(filePath, i, 1) = "/" Then
            FileNameOf = Mid$(filePath, i + 1)
            Exit Function
        End If
    Next i
    FileNameOf = filePath
End Function

' ---------------------------------------------------------------------------
' Sheets
' ---------------------------------------------------------------------------

' The block that starts at A1: row 1 holds the headers. Returns a 1-based 2D array.
Public Function ReadTable(ByVal ws As Worksheet) As Variant
    Dim lastRow As Long, lastCol As Long
    lastCol = 1
    Do While Len(Txt(ws.Cells(1, lastCol + 1).Value)) > 0
        lastCol = lastCol + 1
    Loop
    lastRow = 1
    Do While Len(Txt(ws.Cells(lastRow + 1, 1).Value)) > 0
        lastRow = lastRow + 1
    Loop
    ReadTable = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Value
End Function

Public Function TableRows(ByVal table As Variant) As Long
    TableRows = UBound(table, 1)
End Function

' Column number of a header in a table from ReadTable, or 0.
Public Function ColIndex(ByVal table As Variant, ByVal headerName As String) As Long
    Dim c As Long
    For c = 1 To UBound(table, 2)
        If StrComp(Squash(Txt(table(1, c))), headerName, vbTextCompare) = 0 Then
            ColIndex = c
            Exit Function
        End If
    Next c
End Function

' First empty row below the block that starts at A1.
Public Function NextFreeRow(ByVal ws As Worksheet) As Long
    Dim r As Long
    r = 1
    Do While Len(Txt(ws.Cells(r, 1).Value)) > 0
        r = r + 1
    Loop
    NextFreeRow = r
End Function

Public Sub WriteBlock(ByVal ws As Worksheet, ByVal topRow As Long, ByVal leftCol As Long, ByVal block As Variant)
    Dim nRows As Long, nCols As Long
    nRows = UBound(block, 1) - LBound(block, 1) + 1
    nCols = UBound(block, 2) - LBound(block, 2) + 1
    ws.Range(ws.Cells(topRow, leftCol), ws.Cells(topRow + nRows - 1, leftCol + nCols - 1)).Value = block
End Sub

Public Sub StyleHeader(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal nCols As Long)
    On Error Resume Next
    With ws.Range(ws.Cells(headerRow, 1), ws.Cells(headerRow, nCols))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 58, 95)
    End With
End Sub

Public Sub AutoFitColumns(ByVal ws As Worksheet, ByVal nCols As Long, Optional ByVal maxWidth As Double = 60)
    Dim c As Long
    On Error Resume Next
    ws.Range(ws.Cells(1, 1), ws.Cells(1, nCols)).EntireColumn.AutoFit
    For c = 1 To nCols
        If ws.Columns(c).ColumnWidth > maxWidth Then ws.Columns(c).ColumnWidth = maxWidth
    Next c
End Sub

' Excel speed settings. Ignored where the host doesn't support them.
Public Sub FastMode(ByVal turnOn As Boolean)
    On Error Resume Next
    Application.ScreenUpdating = Not turnOn
    Application.EnableEvents = Not turnOn
    If turnOn Then
        Application.Calculation = -4135
    Else
        Application.Calculation = -4105
    End If
End Sub

Public Function SeverityRank(ByVal severity As String) As Long
    Select Case LCase$(severity)
        Case "high": SeverityRank = 1
        Case "medium": SeverityRank = 2
        Case Else: SeverityRank = 3
    End Select
End Function

Public Function SeverityColor(ByVal severity As String) As Long
    Select Case LCase$(severity)
        Case "high": SeverityColor = RGB(253, 226, 225)
        Case "medium": SeverityColor = RGB(255, 242, 204)
        Case Else: SeverityColor = RGB(227, 238, 251)
    End Select
End Function
