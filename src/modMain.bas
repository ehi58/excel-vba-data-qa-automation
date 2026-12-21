Attribute VB_Name = "modMain"
Option Explicit

' The buttons on the Control sheet call the public subs in this module.
'   RunQA            check every new file in the inbox folder
'   RunSelfTests     run the built-in tests (modTests)
'   DraftUrgentEmail open an Outlook draft of the urgent list (never sends it)
'   ResetDemo        put the sample files back in the inbox and clear all results

Public Sub RunQA()
    RunQACore False
End Sub

' Same as RunQA without message boxes, for automated test runs.
Public Sub RunQASilent()
    RunQACore True
End Sub

Private Sub RunQACore(ByVal silent As Boolean)
    Dim ctrl As Worksheet, inbox As String, archive As String, asOf As Date, runAt As Date
    Dim feeds As Variant, r As Long, cFeed As Long, cPrefix As Long, cSheet As Long, cKey As Long, cOwner As Long
    Dim files As Collection, processed As Collection, archivedAs As Collection, item As Variant
    Dim startTime As Double, moveFiles As Boolean, alertPath As String, summary As String

    On Error GoTo Failed
    startTime = Timer
    FastMode True
    Set ctrl = ThisWorkbook.Worksheets(CTRL_SHEET)
    inbox = FolderSetting(ctrl.Range("B7").Value, "inbox")
    archive = FolderSetting(ctrl.Range("B8").Value, "archive")
    asOf = AsOfSetting(ctrl.Range("B9").Value)
    moveFiles = (UCase$(Left$(Txt(ctrl.Range("B10").Value), 1)) <> "N")
    runAt = Now

    StartRun runAt, asOf
    ClearOutputs False
    If LCase$(Left$(inbox, 4)) = "http" Then
        ' A workbook opened from OneDrive or SharePoint reports a web address as its path.
        FastMode False
        ctrl.Range("B13").Value = "Set the Inbox and Archive folders on this sheet (B7, B8)."
        If Not silent Then MsgBox "This workbook is opened from OneDrive or SharePoint, so its folder is a web address." & _
                                  vbCrLf & "Type the full local paths of the inbox and archive folders in B7 and B8.", _
                                  vbExclamation, "Data QA"
        Exit Sub
    End If
    If Not FolderExists(inbox) Then
        FastMode False
        ctrl.Range("B13").Value = "No inbox folder at " & inbox
        If Not silent Then MsgBox "There is no inbox folder at:" & vbCrLf & inbox, vbExclamation, "Data QA"
        Exit Sub
    End If

    feeds = ReadTable(ThisWorkbook.Worksheets("Feeds"))
    cFeed = ColIndex(feeds, "Feed")
    cPrefix = ColIndex(feeds, "File prefix")
    cSheet = ColIndex(feeds, "Data sheet")
    cKey = ColIndex(feeds, "Key field")
    cOwner = ColIndex(feeds, "Owner")

    Set processed = New Collection
    For r = 2 To UBound(feeds, 1)
        Set files = ListFiles(inbox, CellText(feeds(r, cPrefix)) & "*.csv")
        For Each item In files
            ProcessFile CellText(feeds(r, cFeed)), CellText(feeds(r, cSheet)), CellText(feeds(r, cKey)), _
                        CellText(feeds(r, cOwner)), CStr(item)
            processed.Add CStr(item)
        Next item
    Next r

    WriteExceptions
    WriteUrgent
    WriteChanges
    alertPath = WriteAlertFile()

    Set archivedAs = New Collection
    If moveFiles And processed.Count > 0 Then
        EnsureFolder archive
        For Each item In processed
            archivedAs.Add ArchiveFile(CStr(item), archive), FileNameOf(CStr(item))
        Next item
    End If
    AppendRunLog runAt, archivedAs
    UpdateControl runAt, alertPath, Timer - startTime
    FastMode False

    If Not silent Then
        If processed.Count = 0 Then
            summary = "No new files in the inbox." & vbCrLf & inbox
        Else
            summary = processed.Count & " files checked. " & gIssues.Count & " issues found, " & _
                      Txt(ctrl.Range("B22").Value) & " of them urgent." & vbCrLf & _
                      "Start with the Urgent sheet."
        End If
        MsgBox summary, vbInformation, "Data QA"
    End If
    Exit Sub

Failed:
    FastMode False
    ThisWorkbook.Worksheets(CTRL_SHEET).Range("B13").Value = "Run failed: " & Err.Description
    If Not silent Then MsgBox "The run stopped: " & Err.Description, vbCritical, "Data QA"
End Sub

' Every file in a folder whose name matches a pattern such as "ap_invoices*.csv".
' Lists the folder and filters with Like, because Dir wildcards don't work on a Mac.
Public Function ListFiles(ByVal folder As String, ByVal pattern As String) As Collection
    Dim result As Collection, f As String
    Set result = New Collection
    f = Dir(JoinPath(folder, ""))
    Do While Len(f) > 0
        If LCase$(f) Like LCase$(pattern) Then result.Add JoinPath(folder, f)
        f = Dir()
    Loop
    Set ListFiles = result
End Function

' Moves a processed file to the archive. Returns the name it was saved under.
Private Function ArchiveFile(ByVal filePath As String, ByVal archive As String) As String
    Dim target As String
    target = JoinPath(archive, FileNameOf(filePath))
    If FileExists(target) Then target = JoinPath(archive, gRunId & "_" & FileNameOf(filePath))
    Name filePath As target
    ArchiveFile = FileNameOf(target)
End Function

Private Function FolderSetting(ByVal v As Variant, ByVal defaultName As String) As String
    Dim s As String
    s = Trim$(Txt(v))
    If Len(s) = 0 Then s = JoinPath(ThisWorkbook.Path, defaultName)
    FolderSetting = s
End Function

Private Function AsOfSetting(ByVal v As Variant) As Date
    Dim d As Date
    If VarType(v) = vbDate Then
        AsOfSetting = v
    ElseIf TryParseDate(Txt(v), d) Then
        AsOfSetting = d
    ElseIf VarType(v) = vbDouble Then
        AsOfSetting = CDate(v)
    Else
        AsOfSetting = Now
    End If
End Function

Public Sub DraftUrgentEmail()
    Dim ol As Object, mail As Object, recipients As String
    If Len(Txt(ThisWorkbook.Worksheets("Urgent").Range("A2").Value)) = 0 Then
        MsgBox "Nothing is urgent in the last run.", vbInformation, "Data QA"
        Exit Sub
    End If
    recipients = UrgentRecipients()
    On Error Resume Next
    Set ol = CreateObject("Outlook.Application")
    On Error GoTo 0
    If ol Is Nothing Then
        MsgBox "Outlook isn't available here. The alert from the last run is saved at:" & vbCrLf & _
               Txt(ThisWorkbook.Worksheets(CTRL_SHEET).Range("B24").Value), vbInformation, "Data QA"
        Exit Sub
    End If
    Set mail = ol.CreateItem(0)
    mail.To = recipients
    mail.Subject = "Urgent data issues: " & Txt(ThisWorkbook.Worksheets(CTRL_SHEET).Range("B13").Value)
    mail.HTMLBody = BuildAlertHtml()
    mail.Display
End Sub

Public Sub ResetDemo()
    If MsgBox("Move the sample files back to the inbox and clear all results?", vbYesNo + vbQuestion, "Data QA") = vbYes Then
        ResetDemoCore
    End If
End Sub

Public Sub ResetDemoSilent()
    ResetDemoCore
End Sub

Private Sub ResetDemoCore()
    Dim inbox As String, archive As String, files As Collection, item As Variant, target As String
    Dim ctrl As Worksheet
    Set ctrl = ThisWorkbook.Worksheets(CTRL_SHEET)
    inbox = FolderSetting(ctrl.Range("B7").Value, "inbox")
    archive = FolderSetting(ctrl.Range("B8").Value, "archive")
    If FolderExists(archive) Then
        EnsureFolder inbox
        Set files = ListFiles(archive, "*.csv")
        For Each item In files
            If Not (FileNameOf(CStr(item)) Like "RUN-*") Then
                target = JoinPath(inbox, FileNameOf(CStr(item)))
                If Not FileExists(target) Then Name CStr(item) As target
            End If
        Next item
    End If
    ClearOutputs True
End Sub
