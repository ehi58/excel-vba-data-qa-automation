Attribute VB_Name = "modTests"
Option Explicit

' Self-tests for the parts that are easy to get wrong: CSV parsing, dates, numbers,
' NPI check digits, cleaning, conditions and rule checks. Results go to Test_Results.

Private mResults As Collection

Public Sub RunSelfTests()
    RunSelfTestsCore False
End Sub

Public Sub RunSelfTestsSilent()
    RunSelfTestsCore True
End Sub

Private Sub Expect(ByVal testName As String, ByVal expected As String, ByVal actual As String)
    Dim verdict As String
    If expected = actual Then verdict = "PASS" Else verdict = "FAIL"
    mResults.Add Array(testName, expected, actual, verdict)
End Sub

Private Function DateText(ByVal raw As String) As String
    Dim d As Date
    If TryParseDate(raw, d) Then DateText = IsoDateTime(d) Else DateText = "invalid"
End Function

Private Function NumberText(ByVal raw As String) As String
    Dim n As Double
    If TryParseNumber(raw, n) Then NumberText = NumText(n) Else NumberText = "invalid"
End Function

Private Function BoolText(ByVal b As Boolean) As String
    If b Then BoolText = "True" Else BoolText = "False"
End Function

Private Sub RunSelfTestsCore(ByVal silent As Boolean)
    Dim f As Variant, vals() As String, map As Collection, extra As String, fired As Boolean
    Dim savedAsOf As Date, ws As Worksheet, block() As Variant, i As Long, j As Long, it As Variant
    Dim passed As Long, failed As Long

    Set mResults = New Collection
    savedAsOf = gAsOf

    ' CSV
    f = ParseCsvLine("a,""b,c"",d")
    Expect "CSV: a quoted comma stays in one field", "3|b,c", (UBound(f) + 1) & "|" & f(1)
    f = ParseCsvLine("x,""say """"hi"""""",")
    Expect "CSV: doubled quotes and an empty last field", "3|say ""hi""|", (UBound(f) + 1) & "|" & f(1) & "|" & f(2)

    ' Dates
    Expect "Date: 2026-12-21", "2026-12-21 00:00", DateText("2026-12-21")
    Expect "Date: 12/21/2026", "2026-12-21 00:00", DateText("12/21/2026")
    Expect "Date: 21-Dec-2026", "2026-12-21 00:00", DateText("21-Dec-2026")
    Expect "Date: Dec 21, 2026", "2026-12-21 00:00", DateText("Dec 21, 2026")
    Expect "Date: 20261221", "2026-12-21 00:00", DateText("20261221")
    Expect "Date and time: 2026-12-21 14:05", "2026-12-21 14:05", DateText("2026-12-21 14:05")
    Expect "Date and time: 12/21/2026 2:05 PM", "2026-12-21 14:05", DateText("12/21/2026 2:05 PM")
    Expect "Date and time: 12/21/2026 12:15 AM", "2026-12-21 00:15", DateText("12/21/2026 12:15 AM")
    Expect "Date and time: 2026-12-21T07:30:00", "2026-12-21 07:30", DateText("2026-12-21T07:30:00")
    Expect "Date: Feb 30 is not a date", "invalid", DateText("2026-02-30")
    Expect "Date: month 13 is not a date", "invalid", DateText("13/01/2026")
    Expect "Date: words are not a date", "invalid", DateText("next Tuesday")
    Expect "Date: blank is not a date", "invalid", DateText("")

    ' Numbers
    Expect "Number: $1,234.50", "1234.5", NumberText("$1,234.50")
    Expect "Number: (45.00) is negative", "-45", NumberText("(45.00)")
    Expect "Number: -12", "-12", NumberText("-12")
    Expect "Number: 12a is not a number", "invalid", NumberText("12a")
    Expect "Number: 1.2.3 is not a number", "invalid", NumberText("1.2.3")

    ' NPI check digit
    Expect "NPI: 1234567893 is valid", "True", BoolText(IsValidNpi("1234567893"))
    Expect "NPI: 1234567890 fails the check digit", "False", BoolText(IsValidNpi("1234567890"))
    Expect "NPI: 5 digits is not an NPI", "False", BoolText(IsValidNpi("12345"))

    ' Cleaning
    Expect "Clean PROPER", "Harbor Point Supply", CleanValue("  harbor   POINT supply ", "PROPER")
    Expect "Clean ID", "SHP-2201", CleanValue(" shp-2201 ", "ID")
    Expect "Clean YN: Yes", "Y", CleanValue("Yes", "YN")
    Expect "Clean YN: no", "N", CleanValue("no", "YN")
    Expect "Clean NUMBER: 12,400", "12400", CleanValue("12,400", "NUMBER")
    Expect "Clean NUMBER: a plain number is left alone", "1234.50", CleanValue("1234.50", "NUMBER")
    Expect "Clean DATE: 18-Dec-2026", "2026-12-18", CleanValue("18-Dec-2026", "DATE")
    Expect "Clean DATE: an impossible date is left for the rule", "2026-02-30", CleanValue("2026-02-30", "DATE")

    ' Conditions, on one sample row
    ReDim vals(1 To 1, 1 To 3)
    vals(1, 1) = "STAT"
    vals(1, 2) = ""
    vals(1, 3) = "7850"
    Set map = New Collection
    map.Add 1, "PRIORITY"
    map.Add 2, "PERFORMED_AT"
    map.Add 3, "AMOUNT"
    Expect "When: priority=STAT; performed_at=", "True", BoolText(ConditionsMet("priority=STAT; performed_at=", vals, 1, map))
    Expect "When: priority=ROUTINE", "False", BoolText(ConditionsMet("priority=ROUTINE", vals, 1, map))
    Expect "When: performed_at<> (not blank)", "False", BoolText(ConditionsMet("performed_at<>", vals, 1, map))
    Expect "When: amount>5000", "True", BoolText(ConditionsMet("amount>5000", vals, 1, map))
    Expect "When: amount<=5000", "False", BoolText(ConditionsMet("amount<=5000", vals, 1, map))

    ' Rule checks against a fixed as-of time: Mon Dec 21, 2026 08:00
    gAsOf = DateSerial(2026, 12, 21) + TimeSerial(8, 0, 0)
    ReDim vals(1 To 1, 1 To 2)
    Set map = New Collection
    map.Add 1, "F"
    map.Add 2, "G"

    vals(1, 1) = "SHP2215"
    fired = RuleFires(Array("T", "F", "PATTERN", "SHP-####", "", "", "High", "N", "", ""), vals, 1, map, extra)
    Expect "PATTERN: SHP2215 does not match SHP-####", "True", BoolText(fired)
    vals(1, 1) = "SHP-2215"
    fired = RuleFires(Array("T", "F", "PATTERN", "SHP-####", "", "", "High", "N", "", ""), vals, 1, map, extra)
    Expect "PATTERN: SHP-2215 matches", "False", BoolText(fired)

    vals(1, 1) = "2026-12-23"
    fired = RuleFires(Array("T", "F", "DUE_WITHIN_DAYS", "3", "", "", "High", "Y", "", ""), vals, 1, map, extra)
    Expect "DUE_WITHIN_DAYS: due Dec 23 is within 3 days", "True|2", BoolText(fired) & "|" & extra

    vals(1, 1) = "2026-12-21 05:30"
    fired = RuleFires(Array("T", "F", "OLDER_THAN_HOURS", "1", "", "", "High", "Y", "", ""), vals, 1, map, extra)
    Expect "OLDER_THAN_HOURS: ordered 05:30 is 2.5 hours old", "True|2.5", BoolText(fired) & "|" & extra

    vals(1, 1) = "2026-12-19"
    fired = RuleFires(Array("T", "F", "BEFORE_AS_OF", "", "", "", "High", "Y", "", ""), vals, 1, map, extra)
    Expect "BEFORE_AS_OF: Dec 19 passed 2 days ago", "True|2", BoolText(fired) & "|" & extra

    vals(1, 1) = "2026-12-21"
    fired = RuleFires(Array("T", "F", "BEFORE_AS_OF", "", "", "", "High", "Y", "", ""), vals, 1, map, extra)
    Expect "BEFORE_AS_OF: today has not passed", "False", BoolText(fired)

    vals(1, 1) = "CT-HEAD"
    vals(1, 2) = "MR"
    fired = RuleFires(Array("T", "F", "PREFIX_OF", "G", "", "", "Medium", "N", "", ""), vals, 1, map, extra)
    Expect "PREFIX_OF: CT-HEAD on an MR order", "True", BoolText(fired)
    vals(1, 2) = "CT"
    fired = RuleFires(Array("T", "F", "PREFIX_OF", "G", "", "", "Medium", "N", "", ""), vals, 1, map, extra)
    Expect "PREFIX_OF: CT-HEAD on a CT order", "False", BoolText(fired)

    vals(1, 1) = "2026-12-18"
    vals(1, 2) = "2026-12-19"
    fired = RuleFires(Array("T", "F", "DATE_ORDER", "G", "", "", "High", "N", "", ""), vals, 1, map, extra)
    Expect "DATE_ORDER: Dec 18 is before Dec 19", "True", BoolText(fired)

    ' Reference lists on the Lists sheet
    Expect "Lists: CT is a modality", "True", BoolText(InList("Modalities", "ct"))
    Expect "Lists: CAT is not a modality", "False", BoolText(InList("Modalities", "CAT"))

    gAsOf = savedAsOf

    ' Write the results
    Set ws = ThisWorkbook.Worksheets("Test_Results")
    ws.Cells.Clear
    ReDim block(1 To mResults.Count + 1, 1 To 4)
    block(1, 1) = "Test"
    block(1, 2) = "Expected"
    block(1, 3) = "Actual"
    block(1, 4) = "Result"
    i = 0
    For Each it In mResults
        i = i + 1
        For j = 0 To 3
            block(i + 1, j + 1) = "'" & it(j)
        Next j
        If it(3) = "PASS" Then passed = passed + 1 Else failed = failed + 1
    Next it
    WriteBlock ws, 1, 1, block
    StyleHeader ws, 1, 4
    On Error Resume Next
    For i = 1 To mResults.Count
        If Txt(block(i + 1, 4)) = "'PASS" Or Txt(block(i + 1, 4)) = "PASS" Then
            ws.Cells(i + 1, 4).Interior.Color = RGB(230, 244, 234)
        Else
            ws.Cells(i + 1, 4).Interior.Color = RGB(253, 226, 225)
        End If
    Next i
    On Error GoTo 0
    AutoFitColumns ws, 4, 60

    ThisWorkbook.Worksheets(CTRL_SHEET).Range("B25").Value = passed & " passed, " & failed & " failed"
    If Not silent Then
        MsgBox passed & " tests passed, " & failed & " failed." & vbCrLf & "Details are on the Test_Results sheet.", _
               IIf(failed = 0, vbInformation, vbExclamation), "Data QA self-tests"
    End If
End Sub
