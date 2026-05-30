Option Explicit

'========================
' Public entry point
'========================
Public Sub SplitActiveSheetToFiles_ByColumnLetter()
    Dim srcWb As Workbook: Set srcWb = ActiveWorkbook
    Dim srcWs As Worksheet: Set srcWs = ActiveSheet

    If Len(srcWb.Path) = 0 Then
        MsgBox "Please save the workbook first so it has a folder path.", vbExclamation
        Exit Sub
    End If

    Dim colLetter As String
    colLetter = UCase$(Trim$(InputBox("Enter the column LETTER to split by (e.g., B):", "Split by Column")))
    If Len(colLetter) = 0 Then Exit Sub

    Dim splitCol As Long
    On Error GoTo BadColumn
    splitCol = ColumnLetterToNumber(colLetter)
    On Error GoTo 0

    Dim headerAnswer As VbMsgBoxResult
    headerAnswer = MsgBox("Does the first row of the used range contain headers?", vbYesNo + vbQuestion, "Header Row")
    Dim hasHeader As Boolean: hasHeader = (headerAnswer = vbYes)

    Dim metaAnswer As VbMsgBoxResult
    metaAnswer = MsgBox( _
        "Preserve workbook metadata by using SaveCopyAs? (Recommended if sensitivity labeling prompts depend on workbook properties)" & vbCrLf & _
        "Yes = copy full workbook then filter the active sheet" & vbCrLf & _
        "No  = copy only the active sheet", _
        vbYesNo + vbQuestion, _
        "Preserve Metadata")
    Dim preserveMetadata As Boolean: preserveMetadata = (metaAnswer = vbYes)

    Dim rngUsed As Range
    Set rngUsed = SafeUsedRange(srcWs)
    If rngUsed Is Nothing Then
        MsgBox "No used range found on the active sheet.", vbExclamation
        Exit Sub
    End If

    ' Validate split column intersects the used range columns
    If splitCol < rngUsed.Column Or splitCol > (rngUsed.Column + rngUsed.Columns.Count - 1) Then
        MsgBox "The selected split column (" & colLetter & ") is outside the used range on this sheet.", vbExclamation
        Exit Sub
    End If

    Dim firstDataRow As Long
    firstDataRow = rngUsed.Row + IIf(hasHeader, 1, 0)

    Dim lastRow As Long
    lastRow = rngUsed.Row + rngUsed.Rows.Count - 1
    If firstDataRow > lastRow Then
        MsgBox "No data rows detected (after header handling).", vbExclamation
        Exit Sub
    End If

    ' Collect unique keys
    Dim keys As Object
    Set keys = CreateObject("Scripting.Dictionary")
    keys.CompareMode = 1 ' TextCompare

    Dim arr As Variant
    arr = srcWs.Range(srcWs.Cells(firstDataRow, splitCol), srcWs.Cells(lastRow, splitCol)).Value2

    Dim i As Long, key As String
    For i = 1 To UBound(arr, 1)
        key = Trim$(CStr(arr(i, 1)))
        If Len(key) > 0 Then
            If Not keys.Exists(key) Then keys.Add key, True
        End If
    Next i

    If keys.Count = 0 Then
        MsgBox "No non-empty values found in the selected split column within the data rows.", vbExclamation
        Exit Sub
    End If

    ' Performance toggles
    Dim oldCalc As XlCalculation: oldCalc = Application.Calculation
    Dim oldScreen As Boolean: oldScreen = Application.ScreenUpdating
    Dim oldEvents As Boolean: oldEvents = Application.EnableEvents

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error GoTo CleanFail

    Dim baseName As String
    baseName = FileBaseName(srcWb.Name)

    Dim outFolder As String
    outFolder = srcWb.Path

    Dim sheetName As String
    sheetName = srcWs.Name

    Dim k As Variant
    For Each k In keys.keys
        Dim safeKey As String
        safeKey = SanitizeFileName(CStr(k))

        Dim outPath As String
        outPath = BuildUniquePath(outFolder, baseName & "_" & safeKey & ".xlsx")

        Dim newWb As Workbook
        Dim newWs As Worksheet

        If preserveMetadata Then
            ' Copy full workbook to preserve workbook-level properties (often where labels live)
            srcWb.SaveCopyAs outPath
            Set newWb = Workbooks.Open(fileName:=outPath, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)

            ' Work on the same-named sheet in the copied workbook
            Set newWs = newWb.Worksheets(sheetName)

            ' Optional: remove other sheets to match "split excel" expectation
            DeleteOtherSheets newWb, sheetName

        Else
            ' Copy only active sheet to a new workbook (keeps formatting for that sheet)
            srcWs.Copy
            Set newWb = ActiveWorkbook
            Set newWs = newWb.Worksheets(1)
        End If

        ' Filter and delete non-matching rows
        KeepOnlyRowsMatchingKey newWs, splitCol, CStr(k), hasHeader

        ' Save and close
        newWb.Save
        newWb.Close SaveChanges:=False
    Next k

CleanExit:
    Application.Calculation = oldCalc
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents

    MsgBox "Done. Created " & keys.Count & " file(s) in:" & vbCrLf & outFolder, vbInformation
    Exit Sub

BadColumn:
    MsgBox "Invalid column letter: '" & colLetter & "'. Please enter something like A, B, AA.", vbExclamation
    Exit Sub

CleanFail:
    ' Attempt to restore app state then surface the error
    On Error Resume Next
    Application.Calculation = oldCalc
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    On Error GoTo 0

    MsgBox "Error: " & Err.Description, vbCritical
End Sub

'========================
' Core logic helpers
'========================

Private Sub KeepOnlyRowsMatchingKey(ByVal ws As Worksheet, ByVal splitCol As Long, ByVal key As String, ByVal hasHeader As Boolean)
    Dim rngUsed As Range
    Set rngUsed = SafeUsedRange(ws)
    If rngUsed Is Nothing Then Exit Sub

    Dim firstRow As Long: firstRow = rngUsed.Row
    Dim lastRow As Long: lastRow = rngUsed.Row + rngUsed.Rows.Count - 1

    Dim dataStart As Long
    dataStart = firstRow + IIf(hasHeader, 1, 0)
    If dataStart > lastRow Then Exit Sub

    ' AutoFilter field index is relative to the used range
    Dim fieldIndex As Long
    fieldIndex = (splitCol - rngUsed.Column) + 1

    ' Apply filter
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    rngUsed.AutoFilter Field:=fieldIndex, Criteria1:=key

    ' Delete hidden rows (those not matching criteria), bottom-up
    Dim r As Long
    For r = lastRow To dataStart Step -1
        If ws.Rows(r).Hidden Then ws.Rows(r).Delete
    Next r

    ' Clear filter
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
End Sub

Private Sub DeleteOtherSheets(ByVal wb As Workbook, ByVal keepSheetName As String)
    Dim ws As Worksheet
    Application.DisplayAlerts = False
    For Each ws In wb.Worksheets
        If ws.Name <> keepSheetName Then ws.Delete
    Next ws
    Application.DisplayAlerts = True
End Sub

'========================
' Range + path utilities
'========================

Private Function SafeUsedRange(ByVal ws As Worksheet) As Range
    On Error GoTo Nope
    If ws.UsedRange.Cells.Count = 1 Then
        If Len(CStr(ws.UsedRange.Value2)) = 0 Then
            Set SafeUsedRange = Nothing
            Exit Function
        End If
    End If
    Set SafeUsedRange = ws.UsedRange
    Exit Function
Nope:
    Set SafeUsedRange = Nothing
End Function

Private Function ColumnLetterToNumber(ByVal colLetter As String) As Long
    colLetter = UCase$(Trim$(colLetter))
    If Len(colLetter) = 0 Then Err.Raise 5

    ' Allow users to enter a number as well
    If IsNumeric(colLetter) Then
        ColumnLetterToNumber = CLng(colLetter)
        Exit Function
    End If

    Dim i As Long, n As Long
    For i = 1 To Len(colLetter)
        Dim ch As Integer
        ch = Asc(Mid$(colLetter, i, 1))
        If ch < 65 Or ch > 90 Then Err.Raise 5
        n = n * 26 + (ch - 64)
    Next i

    ColumnLetterToNumber = n
End Function

Private Function FileBaseName(ByVal fileName As String) As String
    Dim pos As Long
    pos = InStrRev(fileName, ".")
    If pos > 1 Then
        FileBaseName = Left$(fileName, pos - 1)
    Else
        FileBaseName = fileName
    End If
End Function

Private Function SanitizeFileName(ByVal s As String) As String
    ' Windows invalid filename chars: \ / : * ? " < > |
    Dim bad As Variant
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")

    Dim i As Long
    For i = LBound(bad) To UBound(bad)
        s = Replace$(s, CStr(bad(i)), "_")
    Next i

    s = Trim$(s)
    If Len(s) = 0 Then s = "BLANK"

    ' Keep names at a reasonable length
    If Len(s) > 120 Then s = Left$(s, 120)

    SanitizeFileName = s
End Function

Private Function BuildUniquePath(ByVal folder As String, ByVal fileName As String) As String
    Dim sep As String: sep = Application.PathSeparator
    Dim candidate As String
    candidate = folder & sep & fileName

    If Dir$(candidate) = "" Then
        BuildUniquePath = candidate
        Exit Function
    End If

    Dim base As String: base = FileBaseName(fileName)
    Dim ext As String
    ext = Mid$(fileName, Len(base) + 1) ' includes dot if present

    Dim i As Long: i = 2
    Do
        candidate = folder & sep & base & " (" & i & ")" & ext
        If Dir$(candidate) = "" Then
            BuildUniquePath = candidate
            Exit Function
        End If
        i = i + 1
    Loop
End Function

'========================
' Lightweight "tests"
'========================

Public Sub Test_SplitHelpers()
    Debug.Print "A ->"; ColumnLetterToNumber("A")      ' 1
    Debug.Print "Z ->"; ColumnLetterToNumber("Z")      ' 26
    Debug.Print "AA ->"; ColumnLetterToNumber("AA")    ' 27
    Debug.Print "AB ->"; ColumnLetterToNumber("AB")    ' 28

    Debug.Print SanitizeFileName("Client: A/B?")       ' Client_ A_B_
End Sub

