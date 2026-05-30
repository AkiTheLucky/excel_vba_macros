Option Explicit

Public Sub CreateOutlookDrafts_ForEachExcelInFolder_SaveAndClose()
    Dim srcWb As Workbook
    Set srcWb = ActiveWorkbook

    If Len(srcWb.Path) = 0 Then
        MsgBox "Please save the active workbook first so it has a folder path.", vbExclamation
        Exit Sub
    End If

    Dim folderPath As String
    folderPath = srcWb.Path

    Dim olApp As Object
    On Error Resume Next
    Set olApp = GetObject(, "Outlook.Application")
    If olApp Is Nothing Then
        Set olApp = CreateObject("Outlook.Application")
    End If
    On Error GoTo 0

    If olApp Is Nothing Then
        MsgBox "Outlook could not be started.", vbCritical
        Exit Sub
    End If

    Dim createdCount As Long
    createdCount = 0

    Dim skipped As Collection
    Set skipped = New Collection

    Dim f As String
    f = Dir(folderPath & Application.PathSeparator & "*.xls*")

    Do While Len(f) > 0

        ' Skip temp/lock files and the active workbook itself (quietly)
        If Not ShouldSkipFileQuietly(f, srcWb.Name) Then

            Dim baseName As String
            baseName = FileBaseName(f)

            Dim recipientName As String
            recipientName = NameAfterLastUnderscore(baseName)

            If Len(recipientName) = 0 Then
                skipped.Add f & "  (no '_' found to derive recipient)"
            Else
                On Error GoTo DraftFail

                CreateDraft_SaveAndClose olApp, _
                                         folderPath & Application.PathSeparator & f, _
                                         f, _
                                         recipientName
                createdCount = createdCount + 1

                On Error GoTo 0
            End If
        End If

NextFile:
        f = Dir$()
        ' continue loop

    Loop

    Dim msg As String
    msg = "Created " & createdCount & " Outlook draft(s)." & vbCrLf

    If skipped.Count > 0 Then
        msg = msg & vbCrLf & "Skipped " & skipped.Count & " file(s):" & vbCrLf & _
              JoinCollection(skipped, vbCrLf)
        MsgBox msg, vbExclamation, "Draft Creation Completed (with skips)"
    Else
        MsgBox msg, vbInformation, "Draft Creation Completed"
    End If

    Exit Sub

DraftFail:
    skipped.Add f & "  (error: " & Err.Description & ")"
    Err.Clear
    On Error GoTo 0
    Resume NextFile
End Sub

'========================
' Draft creation (save to Drafts, then close)
'========================
Private Sub CreateDraft_SaveAndClose(ByVal olApp As Object, ByVal attachmentPath As String, _
                                    ByVal fileName As String, ByVal recipientName As String)

    Dim mail As Object
    Set mail = olApp.CreateItem(0) ' 0 = MailItem

    With mail
        .To = recipientName
        .Subject = fileName
        .Body = BuildMailBody(recipientName)
        .Attachments.Add attachmentPath

        ' Save into Drafts
        .Save

        ' Close to avoid 20 open inspectors
        ' 0 is equivalent to olDiscard, but draft remains because it was saved
        .Close 0
    End With
End Sub

Private Function BuildMailBody(ByVal recipientName As String) As String
    BuildMailBody = _
        "Dear " & recipientName & "," & vbCrLf & vbCrLf & _
        "Kindly find attached the excel." & vbCrLf & vbCrLf & _
        "Best," & vbCrLf & _
        "Akram"
End Function

'========================
' Skip logic
'========================
Private Function ShouldSkipFileQuietly(ByVal fileName As String, ByVal activeWbName As String) As Boolean
    If Left$(fileName, 2) = "~$" Then
        ShouldSkipFileQuietly = True
        Exit Function
    End If

    If StrComp(fileName, activeWbName, vbTextCompare) = 0 Then
        ShouldSkipFileQuietly = True
        Exit Function
    End If

    ShouldSkipFileQuietly = False
End Function

'========================
' Filename helpers
'========================
Private Function FileBaseName(ByVal fileName As String) As String
    Dim pos As Long
    pos = InStrRev(fileName, ".")
    If pos > 1 Then
        FileBaseName = Left$(fileName, pos - 1)
    Else
        FileBaseName = fileName
    End If
End Function

Private Function NameAfterLastUnderscore(ByVal baseName As String) As String
    Dim pos As Long
    pos = InStrRev(baseName, "_")
    If pos > 0 And pos < Len(baseName) Then
        NameAfterLastUnderscore = Trim$(Mid$(baseName, pos + 1))
    Else
        NameAfterLastUnderscore = ""
    End If
End Function

'========================
' Collection utilities
'========================
Private Function JoinCollection(ByVal items As Collection, ByVal sep As String) As String
    Dim i As Long
    Dim parts() As String
    ReDim parts(1 To items.Count)

    For i = 1 To items.Count
        parts(i) = CStr(items(i))
    Next i

    JoinCollection = Join(parts, sep)
End Function


