Attribute VB_Name = "modReport"
Option Explicit

' Writes what a run found: Exceptions, Urgent, Changes, Run_Log, the Control sheet summary
' and an HTML alert file for the people who own the urgent items.

Public Const CTRL_SHEET As String = "Control"
Public Const FEED_TABLE_ROW As Long = 28

Private Function ExceptionHeaders() As Variant
    ExceptionHeaders = Array("Run ID", "Feed", "File", "Row", "Key", "Field", "Value", "Rule", "Severity", _
                             "Urgent", "Issue", "Next step", "Owner")
End Function

Private Function UrgentHeaders() As Variant
    UrgentHeaders = Array("#", "Feed", "Key", "Issue", "Next step", "Owner", "Row", "Rule", "Severity")
End Function

Private Function ChangeHeaders() As Variant
    ChangeHeaders = Array("Run ID", "Feed", "Row", "Field", "Before", "After", "Fix")
End Function

Private Sub WriteHeaderRow(ByVal ws As Worksheet, ByVal headers As Variant)
    Dim block() As Variant, c As Long, n As Long
    n = UBound(headers) - LBound(headers) + 1
    ReDim block(1 To 1, 1 To n)
    For c = 1 To n
        block(1, c) = headers(LBound(headers) + c - 1)
    Next c
    WriteBlock ws, 1, 1, block
    StyleHeader ws, 1, n
End Sub

' Clears the results of the last run. Run_Log and Test_Results are cleared only on reset.
Public Sub ClearOutputs(ByVal fullReset As Boolean)
    Dim feeds As Variant, r As Long, cSheet As Long, ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Exceptions")
    ws.Cells.Clear
    WriteHeaderRow ws, ExceptionHeaders()
    Set ws = ThisWorkbook.Worksheets("Urgent")
    ws.Cells.Clear
    WriteHeaderRow ws, UrgentHeaders()
    Set ws = ThisWorkbook.Worksheets("Changes")
    ws.Cells.Clear
    WriteHeaderRow ws, ChangeHeaders()

    feeds = ReadTable(ThisWorkbook.Worksheets("Feeds"))
    cSheet = ColIndex(feeds, "Data sheet")
    For r = 2 To UBound(feeds, 1)
        Set ws = ThisWorkbook.Worksheets(CellText(feeds(r, cSheet)))
        ws.Cells.Clear
        ws.Range("A1").Value = "Run QA on the Control sheet to fill this sheet."
    Next r

    Set ws = ThisWorkbook.Worksheets(CTRL_SHEET)
    ws.Range("B13:B24").ClearContents
    ws.Range(ws.Cells(FEED_TABLE_ROW + 1, 1), ws.Cells(FEED_TABLE_ROW + 40, 11)).Clear

    If fullReset Then
        ws.Range("B25").ClearContents
        Set ws = ThisWorkbook.Worksheets("Run_Log")
        ws.Range(ws.Cells(2, 1), ws.Cells(5000, 15)).Clear
        Set ws = ThisWorkbook.Worksheets("Test_Results")
        ws.Range(ws.Cells(2, 1), ws.Cells(500, 4)).Clear
    End If
End Sub

Public Sub WriteExceptions()
    Dim ws As Worksheet, block() As Variant, i As Long, j As Long, it As Variant, n As Long
    Set ws = ThisWorkbook.Worksheets("Exceptions")
    n = gIssues.Count
    If n = 0 Then Exit Sub
    ReDim block(1 To n, 1 To 13)
    i = 0
    For Each it In gIssues
        i = i + 1
        For j = 0 To 12
            block(i, j + 1) = it(j)
        Next j
    Next it
    WriteBlock ws, 2, 1, block
    On Error Resume Next
    For i = 1 To n
        ws.Cells(i + 1, 9).Interior.Color = SeverityColor(Txt(block(i, 9)))
    Next i
    On Error GoTo 0
    AutoFitColumns ws, 13, 55
End Sub

' Urgent items only, worst first, then by feed and row.
Public Sub WriteUrgent()
    Dim ws As Worksheet, idx() As Long, keys() As String, n As Long, i As Long, j As Long
    Dim it As Variant, block() As Variant, tmpKey As String, tmpIdx As Long, feedOrder As Collection
    Dim stat As Variant, pos As Long, items() As Variant

    Set ws = ThisWorkbook.Worksheets("Urgent")
    Set feedOrder = New Collection
    For Each stat In gFileStats
        On Error Resume Next
        feedOrder.Add feedOrder.Count + 1, CStr(stat(S_FEED))
        On Error GoTo 0
    Next stat

    i = 0
    For Each it In gIssues
        i = i + 1
        If it(I_URGENT) = "Y" Then
            n = n + 1
            ReDim Preserve idx(1 To n)
            ReDim Preserve keys(1 To n)
            ReDim Preserve items(1 To n)
            items(n) = it
            idx(n) = n
            pos = 99
            On Error Resume Next
            pos = feedOrder.Item(CStr(it(I_FEED)))
            On Error GoTo 0
            keys(n) = CStr(SeverityRank(it(I_SEVERITY))) & Right$("00" & CStr(pos), 2) & Right$("000000" & CStr(it(I_ROW)), 6) & Right$("0000" & CStr(i), 4)
        End If
    Next it
    If n = 0 Then Exit Sub

    For i = 2 To n
        tmpKey = keys(i)
        tmpIdx = idx(i)
        j = i - 1
        Do While j >= 1
            If keys(j) <= tmpKey Then Exit Do
            keys(j + 1) = keys(j)
            idx(j + 1) = idx(j)
            j = j - 1
        Loop
        keys(j + 1) = tmpKey
        idx(j + 1) = tmpIdx
    Next i

    ReDim block(1 To n, 1 To 9)
    For i = 1 To n
        it = items(idx(i))
        block(i, 1) = i
        block(i, 2) = it(I_FEED)
        block(i, 3) = it(I_KEY)
        block(i, 4) = it(I_MESSAGE)
        block(i, 5) = it(I_ACTION)
        block(i, 6) = it(I_OWNER)
        block(i, 7) = it(I_ROW)
        block(i, 8) = it(I_RULE)
        block(i, 9) = it(I_SEVERITY)
    Next i
    WriteBlock ws, 2, 1, block
    On Error Resume Next
    For i = 1 To n
        ws.Cells(i + 1, 9).Interior.Color = SeverityColor(block(i, 9))
    Next i
    On Error GoTo 0
    AutoFitColumns ws, 9, 60
End Sub

Public Sub WriteChanges()
    Dim ws As Worksheet, block() As Variant, i As Long, j As Long, it As Variant, n As Long
    Set ws = ThisWorkbook.Worksheets("Changes")
    n = gChanges.Count
    If n = 0 Then Exit Sub
    ReDim block(1 To n, 1 To 7)
    i = 0
    For Each it In gChanges
        i = i + 1
        For j = 0 To 6
            block(i, j + 1) = "'" & CStr(it(j))
        Next j
    Next it
    WriteBlock ws, 2, 1, block
    AutoFitColumns ws, 7, 45
End Sub

Public Sub AppendRunLog(ByVal runAt As Date, ByVal archivedAs As Collection)
    Dim ws As Worksheet, r As Long, stat As Variant, archivedName As String
    Set ws = ThisWorkbook.Worksheets("Run_Log")
    r = NextFreeRow(ws)
    For Each stat In gFileStats
        archivedName = "(left in inbox)"
        On Error Resume Next
        archivedName = archivedAs.Item(CStr(stat(S_FILE)))
        On Error GoTo 0
        ws.Cells(r, 1).Value = gRunId
        ws.Cells(r, 2).Value = "'" & IsoDateTime(runAt)
        ws.Cells(r, 3).Value = "'" & IsoDateTime(gAsOf)
        ws.Cells(r, 4).Value = stat(S_FEED)
        ws.Cells(r, 5).Value = stat(S_FILE)
        ws.Cells(r, 6).Value = stat(S_ROWS)
        ws.Cells(r, 7).Value = stat(S_PASSED)
        ws.Cells(r, 8).Value = stat(S_WARNED)
        ws.Cells(r, 9).Value = stat(S_FAILED)
        ws.Cells(r, 10).Value = stat(S_HIGH)
        ws.Cells(r, 11).Value = stat(S_MEDIUM)
        ws.Cells(r, 12).Value = stat(S_LOW)
        ws.Cells(r, 13).Value = stat(S_URGENT)
        ws.Cells(r, 14).Value = stat(S_CLEANED)
        ws.Cells(r, 15).Value = archivedName
        r = r + 1
    Next stat
    AutoFitColumns ws, 15, 45
End Sub

Public Sub UpdateControl(ByVal runAt As Date, ByVal alertPath As String, ByVal seconds As Double)
    Dim ws As Worksheet, stat As Variant, r As Long, c As Long
    Dim totals(0 To 10) As Double
    Set ws = ThisWorkbook.Worksheets(CTRL_SHEET)
    For Each stat In gFileStats
        For c = S_ROWS To S_CLEANED
            totals(c) = totals(c) + stat(c)
        Next c
    Next stat
    ws.Range("B13").Value = gRunId
    ws.Range("B14").Value = "'" & IsoDateTime(runAt) & "  (" & NumText(Round(seconds, 1)) & " s)"
    ws.Range("B15").Value = "'" & IsoDateTime(gAsOf)
    ws.Range("B16").Value = gFileStats.Count
    ws.Range("B17").Value = totals(S_ROWS)
    ws.Range("B18").Value = totals(S_PASSED)
    ws.Range("B19").Value = totals(S_WARNED)
    ws.Range("B20").Value = totals(S_FAILED)
    ws.Range("B21").Value = gIssues.Count & "  (" & totals(S_HIGH) & " High, " & totals(S_MEDIUM) & " Medium, " & totals(S_LOW) & " Low)"
    ws.Range("B22").Value = totals(S_URGENT)
    ws.Range("B23").Value = totals(S_CLEANED)
    ws.Range("B24").Value = alertPath

    r = FEED_TABLE_ROW + 1
    For Each stat In gFileStats
        ws.Cells(r, 1).Value = stat(S_FEED)
        ws.Cells(r, 2).Value = stat(S_FILE)
        For c = S_ROWS To S_CLEANED
            ws.Cells(r, c + 1).Value = stat(c)
        Next c
        r = r + 1
    Next stat
End Sub

Private Function HtmlEscape(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    HtmlEscape = Replace(s, """", "&quot;")
End Function

' The urgent list as an HTML email body, read from the Urgent sheet.
Public Function BuildAlertHtml() As String
    Dim ws As Worksheet, r As Long, html As String, n As Long, runText As String
    Set ws = ThisWorkbook.Worksheets("Urgent")
    runText = Txt(ThisWorkbook.Worksheets(CTRL_SHEET).Range("B13").Value)
    r = 2
    Do While Len(Txt(ws.Cells(r, 1).Value)) > 0
        n = n + 1
        html = html & "<tr><td>" & HtmlEscape(Txt(ws.Cells(r, 2).Value)) & "</td><td>" & _
               HtmlEscape(Txt(ws.Cells(r, 3).Value)) & "</td><td>" & HtmlEscape(Txt(ws.Cells(r, 4).Value)) & _
               "</td><td>" & HtmlEscape(Txt(ws.Cells(r, 5).Value)) & "</td><td>" & _
               HtmlEscape(Txt(ws.Cells(r, 6).Value)) & "</td></tr>" & vbCrLf
        r = r + 1
    Loop
    BuildAlertHtml = "<html><body style=""font-family:Segoe UI,Arial,sans-serif;font-size:14px"">" & vbCrLf & _
        "<p><b>" & n & " data issues need action today</b> (" & HtmlEscape(runText) & ", as of " & _
        HtmlEscape(Txt(ThisWorkbook.Worksheets(CTRL_SHEET).Range("B15").Value)) & ").</p>" & vbCrLf & _
        "<table border=""1"" cellpadding=""5"" cellspacing=""0"" style=""border-collapse:collapse"">" & vbCrLf & _
        "<tr style=""background:#1F3A5F;color:#ffffff""><th>Feed</th><th>Key</th><th>Issue</th>" & _
        "<th>Next step</th><th>Owner</th></tr>" & vbCrLf & html & "</table>" & vbCrLf & _
        "<p>Full detail is on the Exceptions sheet of the QA workbook.</p></body></html>"
End Function

' Saves the alert in the outbox folder next to the workbook. Returns its path, or "" when
' nothing is urgent.
Public Function WriteAlertFile() As String
    Dim folder As String, filePath As String, f As Integer
    If Len(Txt(ThisWorkbook.Worksheets("Urgent").Range("A2").Value)) = 0 Then Exit Function
    folder = JoinPath(ThisWorkbook.Path, "outbox")
    EnsureFolder folder
    filePath = JoinPath(folder, "urgent_" & gRunId & ".html")
    f = FreeFile
    Open filePath For Output As #f
    Print #f, BuildAlertHtml()
    Close #f
    WriteAlertFile = filePath
End Function

' Email addresses of the owners whose feeds have urgent items, from the Feeds sheet.
Public Function UrgentRecipients() As String
    Dim feeds As Variant, ws As Worksheet, r As Long, i As Long, cFeed As Long, cEmail As Long
    Dim found As Collection, result As String, feedName As String, dummy As Variant
    Set ws = ThisWorkbook.Worksheets("Urgent")
    Set found = New Collection
    r = 2
    Do While Len(Txt(ws.Cells(r, 1).Value)) > 0
        On Error Resume Next
        found.Add True, UCase$(Txt(ws.Cells(r, 2).Value))
        On Error GoTo 0
        r = r + 1
    Loop
    feeds = ReadTable(ThisWorkbook.Worksheets("Feeds"))
    cFeed = ColIndex(feeds, "Feed")
    cEmail = ColIndex(feeds, "Owner email")
    For i = 2 To UBound(feeds, 1)
        feedName = UCase$(CellText(feeds(i, cFeed)))
        On Error Resume Next
        dummy = found.Item(feedName)
        If Err.Number = 0 Then
            If Len(result) > 0 Then result = result & "; "
            result = result & CellText(feeds(i, cEmail))
        End If
        Err.Clear
        On Error GoTo 0
    Next i
    UrgentRecipients = result
End Function
