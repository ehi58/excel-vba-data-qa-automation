Attribute VB_Name = "modQA"
Option Explicit

' The QA engine. For each incoming file it:
'   1. reads the CSV and checks its structure (missing columns, rows with too many values),
'   2. cleans every value by the column's clean type on the Fields sheet,
'   3. checks every row against the active rules for that feed on the Rules sheet,
'   4. writes the cleaned rows to the feed's sheet with a QA status per row.
' Rules live in the workbook, not in this code, so a new rule needs no VBA change.

' Positions in an issue record
Public Const I_RUN As Long = 0
Public Const I_FEED As Long = 1
Public Const I_FILE As Long = 2
Public Const I_ROW As Long = 3
Public Const I_KEY As Long = 4
Public Const I_FIELD As Long = 5
Public Const I_VALUE As Long = 6
Public Const I_RULE As Long = 7
Public Const I_SEVERITY As Long = 8
Public Const I_URGENT As Long = 9
Public Const I_MESSAGE As Long = 10
Public Const I_ACTION As Long = 11
Public Const I_OWNER As Long = 12

' Positions in a rule record
Private Const R_ID As Long = 0
Private Const R_FIELD As Long = 1
Private Const R_CHECK As Long = 2
Private Const R_PARAM As Long = 3
Private Const R_PARAM2 As Long = 4
Private Const R_WHEN As Long = 5
Private Const R_SEVERITY As Long = 6
Private Const R_URGENT As Long = 7
Private Const R_MESSAGE As Long = 8
Private Const R_ACTION As Long = 9

' Positions in a file-stats record
Public Const S_FEED As Long = 0
Public Const S_FILE As Long = 1
Public Const S_ROWS As Long = 2
Public Const S_PASSED As Long = 3
Public Const S_WARNED As Long = 4
Public Const S_FAILED As Long = 5
Public Const S_HIGH As Long = 6
Public Const S_MEDIUM As Long = 7
Public Const S_LOW As Long = 8
Public Const S_URGENT As Long = 9
Public Const S_CLEANED As Long = 10

Public gIssues As Collection
Public gChanges As Collection
Public gFileStats As Collection
Public gRunId As String
Public gAsOf As Date

Private mLists As Collection
Private mSheetsWritten As Collection

Public Sub StartRun(ByVal runAt As Date, ByVal asOf As Date)
    Set gIssues = New Collection
    Set gChanges = New Collection
    Set gFileStats = New Collection
    Set mSheetsWritten = New Collection
    Set mLists = Nothing
    gRunId = "RUN-" & Stamp(runAt)
    gAsOf = asOf
End Sub

' ---------------------------------------------------------------------------
' Config sheets
' ---------------------------------------------------------------------------

Public Sub LoadLists()
    Dim ws As Worksheet, r As Long, c As Long, listName As String, v As String
    Set mLists = New Collection
    Set ws = ThisWorkbook.Worksheets("Lists")
    c = 1
    Do While Len(Txt(ws.Cells(1, c).Value)) > 0
        listName = UCase$(Squash(Txt(ws.Cells(1, c).Value)))
        r = 2
        Do While Len(Txt(ws.Cells(r, c).Value)) > 0
            v = CellText(ws.Cells(r, c).Value)
            On Error Resume Next
            mLists.Add v, listName & "|" & UCase$(v)
            On Error GoTo 0
            r = r + 1
        Loop
        c = c + 1
    Loop
End Sub

Public Function InList(ByVal listName As String, ByVal value As String) As Boolean
    Dim found As Variant
    If mLists Is Nothing Then LoadLists
    On Error Resume Next
    found = mLists.Item(UCase$(Squash(listName)) & "|" & UCase$(Squash(value)))
    InList = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

' Active rules for one feed, as a 0-based array of rule records. Empty when there are none.
Public Function LoadRules(ByVal feedName As String) As Variant
    Dim t As Variant, r As Long, i As Long, found As Collection, arr() As Variant, item As Variant
    Dim cId As Long, cFeed As Long, cField As Long, cCheck As Long, cP As Long, cP2 As Long
    Dim cWhen As Long, cSev As Long, cUrg As Long, cMsg As Long, cAct As Long, cActive As Long

    t = ReadTable(ThisWorkbook.Worksheets("Rules"))
    cId = ColIndex(t, "Rule ID")
    cFeed = ColIndex(t, "Feed")
    cField = ColIndex(t, "Field")
    cCheck = ColIndex(t, "Check")
    cP = ColIndex(t, "Parameter")
    cP2 = ColIndex(t, "Parameter 2")
    cWhen = ColIndex(t, "When")
    cSev = ColIndex(t, "Severity")
    cUrg = ColIndex(t, "Urgent")
    cMsg = ColIndex(t, "Message")
    cAct = ColIndex(t, "Next step")
    cActive = ColIndex(t, "Active")

    Set found = New Collection
    For r = 2 To UBound(t, 1)
        If StrComp(Squash(Txt(t(r, cFeed))), feedName, vbTextCompare) = 0 Then
            If UCase$(Squash(Txt(t(r, cActive)))) = "Y" Then
                found.Add Array(CellText(t(r, cId)), CellText(t(r, cField)), UCase$(CellText(t(r, cCheck))), _
                                CellText(t(r, cP)), CellText(t(r, cP2)), CellText(t(r, cWhen)), _
                                CellText(t(r, cSev)), UCase$(CellText(t(r, cUrg))), Txt(t(r, cMsg)), Txt(t(r, cAct)))
            End If
        End If
    Next r
    If found.Count = 0 Then Exit Function
    ReDim arr(0 To found.Count - 1)
    i = 0
    For Each item In found
        arr(i) = item
        i = i + 1
    Next item
    LoadRules = arr
End Function

' Field name -> clean type for one feed, from the Fields sheet. fieldNames returns the
' expected fields in order, so missing columns can be reported.
Private Function LoadFieldTypes(ByVal feedName As String, ByRef fieldNames As Collection) As Collection
    Dim t As Variant, r As Long, cFeed As Long, cField As Long, cClean As Long, fieldName As String
    Dim result As Collection
    Set result = New Collection
    Set fieldNames = New Collection
    t = ReadTable(ThisWorkbook.Worksheets("Fields"))
    cFeed = ColIndex(t, "Feed")
    cField = ColIndex(t, "Field")
    cClean = ColIndex(t, "Clean")
    For r = 2 To UBound(t, 1)
        If StrComp(Squash(Txt(t(r, cFeed))), feedName, vbTextCompare) = 0 Then
            fieldName = CellText(t(r, cField))
            On Error Resume Next
            result.Add UCase$(CellText(t(r, cClean))), UCase$(fieldName)
            If Err.Number = 0 Then fieldNames.Add fieldName
            Err.Clear
            On Error GoTo 0
        End If
    Next r
    Set LoadFieldTypes = result
End Function

' ---------------------------------------------------------------------------
' Cleaning
' ---------------------------------------------------------------------------

Public Function CleanValue(ByVal raw As String, ByVal cleanType As String) As String
    Dim s As String, d As Date, n As Double
    s = Squash(raw)
    Select Case UCase$(cleanType)
        Case "UPPER"
            CleanValue = UCase$(s)
        Case "PROPER"
            CleanValue = ProperCase(s)
        Case "ID"
            CleanValue = UCase$(Replace(s, " ", ""))
        Case "DATE"
            If TryParseDate(s, d) Then CleanValue = IsoDate(d) Else CleanValue = s
        Case "DATETIME"
            If TryParseDate(s, d) Then CleanValue = IsoDateTime(d) Else CleanValue = s
        Case "NUMBER"
            If s Like "*[$,() ]*" Then
                If TryParseNumber(s, n) Then CleanValue = NumText(n) Else CleanValue = s
            Else
                CleanValue = s
            End If
        Case "YN"
            Select Case UCase$(s)
                Case "Y", "YES", "TRUE", "1"
                    CleanValue = "Y"
                Case "N", "NO", "FALSE", "0"
                    CleanValue = "N"
                Case Else
                    CleanValue = s
            End Select
        Case Else
            CleanValue = s
    End Select
End Function

Private Function CleanLabel(ByVal cleanType As String, ByVal before As String, ByVal after As String) As String
    If Squash(before) = after Then
        CleanLabel = "Removed extra spaces"
        Exit Function
    End If
    Select Case UCase$(cleanType)
        Case "UPPER": CleanLabel = "Upper case"
        Case "PROPER": CleanLabel = "Proper case"
        Case "ID": CleanLabel = "ID format"
        Case "DATE": CleanLabel = "Date to yyyy-mm-dd"
        Case "DATETIME": CleanLabel = "Date and time to yyyy-mm-dd hh:mm"
        Case "NUMBER": CleanLabel = "Number: removed $ and commas"
        Case "YN": CleanLabel = "Yes/No to Y/N"
        Case Else: CleanLabel = "Cleaned"
    End Select
End Function

' ---------------------------------------------------------------------------
' Rules
' ---------------------------------------------------------------------------

Public Function ColOf(ByVal map As Collection, ByVal fieldName As String) As Long
    On Error Resume Next
    ColOf = map.Item(UCase$(Trim$(fieldName)))
    Err.Clear
End Function

' "priority=STAT; performed_at=" -> every condition must hold. A blank value after = means
' the field is blank; after <> it means the field is not blank. > < >= <= compare numbers.
Public Function ConditionsMet(ByVal whenText As String, ByRef vals() As String, ByVal r As Long, _
                              ByVal map As Collection) As Boolean
    Dim parts() As String, i As Long, cond As String, op As String, pos As Long
    Dim fieldName As String, target As String, c As Long, v As String, n As Double, t As Double
    Dim candidate As Variant, ok As Boolean

    ConditionsMet = True
    If Len(Trim$(whenText)) = 0 Then Exit Function
    parts = Split(whenText, ";")
    For i = 0 To UBound(parts)
        cond = Trim$(parts(i))
        If Len(cond) > 0 Then
            op = ""
            For Each candidate In Array("<>", ">=", "<=", "=", ">", "<")
                pos = InStr(cond, candidate)
                If pos > 0 Then
                    op = candidate
                    Exit For
                End If
            Next candidate
            If Len(op) = 0 Then
                ConditionsMet = False
                Exit Function
            End If
            fieldName = Trim$(Left$(cond, pos - 1))
            target = Trim$(Mid$(cond, pos + Len(op)))
            c = ColOf(map, fieldName)
            v = ""
            If c > 0 Then v = vals(r, c)

            ok = True
            If op = "=" Then
                ok = (StrComp(v, target, vbTextCompare) = 0)
            ElseIf op = "<>" Then
                ok = (StrComp(v, target, vbTextCompare) <> 0)
            ElseIf TryParseNumber(v, n) And TryParseNumber(target, t) Then
                If op = ">" Then ok = (n > t)
                If op = "<" Then ok = (n < t)
                If op = ">=" Then ok = (n >= t)
                If op = "<=" Then ok = (n <= t)
            Else
                ok = False
            End If
            If Not ok Then
                ConditionsMet = False
                Exit Function
            End If
        End If
    Next i
End Function

' Numbers compare by value in duplicate keys, so 3980.00 and 3,980.00 match.
Private Function KeyPart(ByVal v As String) As String
    Dim n As Double
    If TryParseNumber(v, n) Then KeyPart = NumText(n) Else KeyPart = UCase$(v)
End Function

Private Function ParamNum(ByVal p As String) As Double
    Dim n As Double
    If TryParseNumber(p, n) Then ParamNum = n
End Function

' True when the rule finds a problem in row r. extra returns a detail for the message:
' hours waiting, days, the other field's value or the first row of a duplicate.
Public Function RuleFires(ByVal rule As Variant, ByRef vals() As String, ByVal r As Long, _
                          ByVal map As Collection, ByRef extra As String) As Boolean
    Dim c As Long, v As String, c2 As Long, v2 As String, n As Double
    Dim d As Date, d2 As Date, hours As Double, days As Long, ok1 As Boolean, ok2 As Boolean

    extra = ""
    c = ColOf(map, rule(R_FIELD))
    If c = 0 Then Exit Function
    v = vals(r, c)

    Select Case rule(R_CHECK)
        Case "REQUIRED"
            RuleFires = (Len(v) = 0)
        Case "PATTERN"
            If Len(v) > 0 Then RuleFires = Not (UCase$(v) Like UCase$(rule(R_PARAM)))
        Case "ONE_OF"
            If Len(v) > 0 Then RuleFires = Not InList(rule(R_PARAM), v)
        Case "NUMBER_RANGE"
            If Len(v) > 0 Then
                If Not TryParseNumber(v, n) Then
                    RuleFires = True
                Else
                    RuleFires = (n < ParamNum(rule(R_PARAM)) Or n > ParamNum(rule(R_PARAM2)))
                End If
            End If
        Case "LESS_THAN"
            If TryParseNumber(v, n) Then RuleFires = (n < ParamNum(rule(R_PARAM)))
        Case "GREATER_THAN"
            If TryParseNumber(v, n) Then RuleFires = (n > ParamNum(rule(R_PARAM)))
        Case "DATE"
            If Len(v) > 0 Then
                If Not TryParseDate(v, d) Then
                    RuleFires = True
                ElseIf UCase$(rule(R_PARAM)) = "NOT FUTURE" Then
                    RuleFires = (Int(d) > Int(gAsOf))
                End If
            End If
        Case "DATE_ORDER"
            c2 = ColOf(map, rule(R_PARAM))
            If c2 > 0 Then
                v2 = vals(r, c2)
                ok1 = TryParseDate(v, d)
                ok2 = TryParseDate(v2, d2)
                If ok1 And ok2 Then
                    RuleFires = (d < d2)
                    extra = v2
                End If
            End If
        Case "PREFIX_OF"
            c2 = ColOf(map, rule(R_PARAM))
            If c2 > 0 And Len(v) > 0 Then
                v2 = vals(r, c2)
                If Len(v2) > 0 Then RuleFires = Not (UCase$(v) Like UCase$(v2) & "-*")
                extra = v2
            End If
        Case "NPI"
            If Len(v) > 0 Then RuleFires = Not IsValidNpi(v)
        Case "OLDER_THAN_HOURS"
            If TryParseDate(v, d) Then
                hours = (CDbl(gAsOf) - CDbl(d)) * 24
                RuleFires = (hours > ParamNum(rule(R_PARAM)))
                extra = NumText(Round(hours, 1))
            End If
        Case "BEFORE_AS_OF"
            If TryParseDate(v, d) Then
                days = CLng(Int(CDbl(gAsOf)) - Int(CDbl(d)))
                RuleFires = (days > 0)
                extra = CStr(days)
            End If
        Case "DUE_WITHIN_DAYS"
            If TryParseDate(v, d) Then
                days = CLng(Int(CDbl(d)) - Int(CDbl(gAsOf)))
                RuleFires = (days >= 0 And days <= ParamNum(rule(R_PARAM)))
                extra = CStr(days)
            End If
        Case "FLAG"
            RuleFires = True
    End Select
End Function

Public Function FillMessage(ByVal msg As String, ByVal value As String, ByVal p1 As String, _
                            ByVal p2 As String, ByVal extra As String) As String
    Dim s As String
    s = Replace(msg, "{value}", value)
    s = Replace(s, "{param}", p1)
    s = Replace(s, "{param2}", p2)
    s = Replace(s, "{extra}", extra)
    FillMessage = s
End Function

Public Sub AddIssue(ByVal feed As String, ByVal fileName As String, ByVal rowNum As Long, ByVal keyValue As String, _
                    ByVal fieldName As String, ByVal value As String, ByVal ruleId As String, _
                    ByVal severity As String, ByVal urgent As String, ByVal message As String, _
                    ByVal action As String, ByVal owner As String)
    gIssues.Add Array(gRunId, feed, fileName, rowNum, keyValue, fieldName, value, ruleId, severity, _
                      urgent, message, action, owner)
End Sub

' ---------------------------------------------------------------------------
' One file
' ---------------------------------------------------------------------------

Public Sub ProcessFile(ByVal feedName As String, ByVal sheetName As String, ByVal keyField As String, _
                       ByVal owner As String, ByVal filePath As String)
    Dim header As Variant, raw As Variant, counts As Variant
    Dim nRows As Long, nCols As Long, r As Long, c As Long, k As Long, i As Long
    Dim vals() As String, cleanTypes() As String, map As Collection, fieldTypes As Collection
    Dim fileName As String, before As String, after As String, cleaned As Long
    Dim rules As Variant, rule As Variant, nRules As Long, dupFirst() As Long
    Dim seen As Collection, keyFields() As String, keyText As String, blank As Boolean, firstRow As Long
    Dim keyCol As Long, keyValue As String, fires As Boolean, extra As String, v As String
    Dim worst() As Long, rowRules() As String, marks As Collection, entry As Variant, rank As Long
    Dim stats(0 To 10) As Variant, issuesBefore As Long, issue As Variant, known As Boolean
    Dim fieldNames As Collection, cleanName As String

    fileName = FileNameOf(filePath)
    issuesBefore = gIssues.Count
    nRows = ReadCsv(filePath, header, raw, counts)
    If nRows = 0 Then
        AddIssue feedName, fileName, 1, "", "(file)", "", "FILE-00", "High", "Y", _
                 "The file has no data rows.", "Ask the sender to resend the file.", owner
        GoTo RecordStats
    End If
    nCols = UBound(header) + 1

    ' Column map
    Set map = New Collection
    For c = 1 To nCols
        On Error Resume Next
        map.Add c, UCase$(header(c - 1))
        On Error GoTo 0
    Next c

    ' Structure: expected columns that are missing, and columns nobody expects
    Set fieldTypes = LoadFieldTypes(feedName, fieldNames)
    For Each entry In fieldNames
        If ColOf(map, CStr(entry)) = 0 Then
            AddIssue feedName, fileName, 1, "", CStr(entry), "", "FILE-01", "High", "N", _
                     "Column " & entry & " is missing from the file.", _
                     "Ask the sender to add the column. Rules on it were skipped.", owner
        End If
    Next entry
    ReDim cleanTypes(1 To nCols)
    For c = 1 To nCols
        cleanTypes(c) = "TEXT"
        known = False
        On Error Resume Next
        cleanName = fieldTypes.Item(UCase$(header(c - 1)))
        known = (Err.Number = 0)
        Err.Clear
        On Error GoTo 0
        If known Then
            cleanTypes(c) = cleanName
        Else
            AddIssue feedName, fileName, 1, "", header(c - 1), "", "FILE-02", "Low", "N", _
                     "Column " & header(c - 1) & " is not on the Fields sheet, so it is kept but not checked.", _
                     "Add it to the Fields sheet if it matters.", owner
        End If
    Next c

    ' Clean every value and log each change
    ReDim vals(1 To nRows, 1 To nCols)
    For r = 1 To nRows
        For c = 1 To nCols
            before = raw(r, c)
            after = CleanValue(before, cleanTypes(c))
            vals(r, c) = after
            If after <> before Then
                cleaned = cleaned + 1
                gChanges.Add Array(gRunId, feedName, r + 1, header(c - 1), before, after, _
                                   CleanLabel(cleanTypes(c), before, after))
            End If
        Next c
    Next r

    ' Rules
    rules = LoadRules(feedName)
    If Not IsEmpty(rules) Then nRules = UBound(rules) + 1
    If nRules > 0 Then
        ReDim dupFirst(0 To nRules - 1, 1 To nRows)
    Else
        ReDim dupFirst(0 To 0, 1 To nRows)
    End If

    ' Duplicates first: UNIQUE rules need to see every row
    For k = 0 To nRules - 1
        rule = rules(k)
        If rule(R_CHECK) = "UNIQUE" Then
            Set seen = New Collection
            If Len(rule(R_PARAM)) > 0 Then
                keyFields = Split(rule(R_FIELD) & "+" & rule(R_PARAM), "+")
            Else
                keyFields = Split(rule(R_FIELD), "+")
            End If
            For r = 1 To nRows
                If ConditionsMet(rule(R_WHEN), vals, r, map) Then
                    keyText = ""
                    blank = False
                    For i = 0 To UBound(keyFields)
                        c = ColOf(map, keyFields(i))
                        If c = 0 Then
                            blank = True
                        ElseIf Len(vals(r, c)) = 0 Then
                            blank = True
                        Else
                            keyText = keyText & "|" & KeyPart(vals(r, c))
                        End If
                    Next i
                    If Not blank Then
                        firstRow = 0
                        On Error Resume Next
                        firstRow = seen.Item(keyText)
                        Err.Clear
                        On Error GoTo 0
                        If firstRow = 0 Then
                            seen.Add r, keyText
                        Else
                            dupFirst(k, r) = firstRow
                        End If
                    End If
                End If
            Next r
        End If
    Next k

    keyCol = ColOf(map, keyField)
    ReDim worst(1 To nRows)
    ReDim rowRules(1 To nRows)
    Set marks = New Collection

    For r = 1 To nRows
        keyValue = ""
        If keyCol > 0 Then keyValue = vals(r, keyCol)

        If counts(r) <> nCols Then
            AddIssue feedName, fileName, r + 1, keyValue, "(row)", CStr(counts(r)) & " values", "FILE-03", "High", "N", _
                     "Row has " & counts(r) & " values but the header has " & nCols & ". A comma is missing or extra.", _
                     "Fix the row at the source and resend the file.", owner
            worst(r) = 1
            rowRules(r) = "FILE-03"
        End If

        For k = 0 To nRules - 1
            rule = rules(k)
            extra = ""
            If rule(R_CHECK) = "UNIQUE" Then
                fires = (dupFirst(k, r) > 0)
                If fires Then extra = CStr(dupFirst(k, r) + 1)
            Else
                fires = False
                If ConditionsMet(rule(R_WHEN), vals, r, map) Then fires = RuleFires(rule, vals, r, map, extra)
            End If
            If fires Then
                c = ColOf(map, rule(R_FIELD))
                v = ""
                If c > 0 Then v = vals(r, c)
                AddIssue feedName, fileName, r + 1, keyValue, rule(R_FIELD), v, rule(R_ID), rule(R_SEVERITY), _
                         rule(R_URGENT), FillMessage(rule(R_MESSAGE), v, rule(R_PARAM), rule(R_PARAM2), extra), _
                         rule(R_ACTION), owner
                rank = SeverityRank(rule(R_SEVERITY))
                If worst(r) = 0 Or rank < worst(r) Then worst(r) = rank
                If Len(rowRules(r)) > 0 Then rowRules(r) = rowRules(r) & ", "
                rowRules(r) = rowRules(r) & rule(R_ID)
                If c > 0 Then marks.Add Array(r, c, rank)
            End If
        Next k
    Next r

    WriteDataSheet sheetName, header, vals, nRows, nCols, worst, rowRules, marks, cleanTypes

RecordStats:
    stats(S_FEED) = feedName
    stats(S_FILE) = fileName
    stats(S_ROWS) = nRows
    For i = S_PASSED To S_CLEANED
        stats(i) = 0
    Next i
    stats(S_CLEANED) = cleaned
    For r = 1 To nRows
        Select Case worst(r)
            Case 0: stats(S_PASSED) = stats(S_PASSED) + 1
            Case 1: stats(S_FAILED) = stats(S_FAILED) + 1
            Case Else: stats(S_WARNED) = stats(S_WARNED) + 1
        End Select
    Next r
    i = 0
    For Each issue In gIssues
        i = i + 1
        If i > issuesBefore Then
            Select Case SeverityRank(issue(I_SEVERITY))
                Case 1: stats(S_HIGH) = stats(S_HIGH) + 1
                Case 2: stats(S_MEDIUM) = stats(S_MEDIUM) + 1
                Case Else: stats(S_LOW) = stats(S_LOW) + 1
            End Select
            If issue(I_URGENT) = "Y" Then stats(S_URGENT) = stats(S_URGENT) + 1
        End If
    Next issue
    gFileStats.Add stats
End Sub

' ---------------------------------------------------------------------------
' Feed sheet
' ---------------------------------------------------------------------------

Private Sub WriteDataSheet(ByVal sheetName As String, ByVal header As Variant, ByRef vals() As String, _
                           ByVal nRows As Long, ByVal nCols As Long, ByRef worst() As Long, _
                           ByRef rowRules() As String, ByVal marks As Collection, ByRef cleanTypes() As String)
    Dim ws As Worksheet, block() As Variant, r As Long, c As Long, m As Variant
    Dim startRow As Long, firstWrite As Boolean, pass As Long, statusText As String, done As Variant

    Set ws = ThisWorkbook.Worksheets(sheetName)
    firstWrite = True
    On Error Resume Next
    done = mSheetsWritten.Item(sheetName)
    If Err.Number = 0 Then firstWrite = False
    Err.Clear
    On Error GoTo 0

    If firstWrite Then
        ws.Cells.Clear
        mSheetsWritten.Add True, sheetName
        ReDim block(1 To 1, 1 To nCols + 2)
        block(1, 1) = "QA status"
        block(1, 2) = "QA rules"
        For c = 1 To nCols
            block(1, c + 2) = header(c - 1)
        Next c
        WriteBlock ws, 1, 1, block
        StyleHeader ws, 1, nCols + 2
    End If
    startRow = NextFreeRow(ws)

    ReDim block(1 To nRows, 1 To nCols + 2)
    For r = 1 To nRows
        Select Case worst(r)
            Case 0: statusText = "Pass"
            Case 1: statusText = "Fail"
            Case Else: statusText = "Warn"
        End Select
        block(r, 1) = statusText
        block(r, 2) = rowRules(r)
        For c = 1 To nCols
            block(r, c + 2) = vals(r, c)
        Next c
    Next r
    WriteBlock ws, startRow, 1, block

    On Error Resume Next
    ' Show cleaned dates the same way in every locale.
    For c = 1 To nCols
        If cleanTypes(c) = "DATE" Then
            ws.Range(ws.Cells(startRow, c + 2), ws.Cells(startRow + nRows - 1, c + 2)).NumberFormat = "yyyy-mm-dd"
        ElseIf cleanTypes(c) = "DATETIME" Then
            ws.Range(ws.Cells(startRow, c + 2), ws.Cells(startRow + nRows - 1, c + 2)).NumberFormat = "yyyy-mm-dd hh:mm"
        End If
    Next c
    For r = 1 To nRows
        If worst(r) > 0 Then ws.Cells(startRow + r - 1, 1).Interior.Color = SeverityColor(RankName(worst(r)))
    Next r
    ' Paint Low first and High last, so the worst problem shows when a cell has several.
    For pass = 3 To 1 Step -1
        For Each m In marks
            If m(2) = pass Then ws.Cells(startRow + m(0) - 1, m(1) + 2).Interior.Color = SeverityColor(RankName(pass))
        Next m
    Next pass
    On Error GoTo 0
    AutoFitColumns ws, nCols + 2, 40
End Sub

Public Function RankName(ByVal rank As Long) As String
    Select Case rank
        Case 1: RankName = "High"
        Case 2: RankName = "Medium"
        Case Else: RankName = "Low"
    End Select
End Function
