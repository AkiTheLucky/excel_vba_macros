Option Explicit

Public Sub MergeAllWorkbooksInActiveFolder_ToSingleList()
    Dim srcWb As Workbook: Set srcWb = ActiveWorkbook

    If Len(srcWb.Path) = 0 Then
        MsgBox "Please save the active workbook first so it has a folder path.", vbExclamation
        Exit Sub
    End If

    Dim folderPath As String
    folderPath = srcWb.Path

    Dim hasHeader As Boolean
    hasHeader = (MsgBox("Does each source sheet have a header row in its used range?", vbYesNo + vbQuestion, "Header Row") = vbYes)

    Dim addProvenance As Boolean
    addProvenance = (MsgBox("Add SourceFile and SourceSheet columns?", vbYesNo + vbQuestion, "Provenance Columns") = vbYes)

    Dim copyFormatsEachBlock As Boolean
    copyFormatsEachBlock = (MsgBox( _
        "Copy formatting from each file's used range into the merged output?" & vbCrLf & _
        "Yes = preserves per-file formatting (slower)" & vbCrLf & _
        "No  = uses formatting from the first file only (faster, recommended for lists)", _
        vbYesNo + vbQuestion, "Formatting Mode") = vbYes)

    Dim oldCalc As XlCalculation: oldCalc = Application.Calculation
    Dim oldScreen As Boolean: oldScreen = Application.ScreenUpdating
    Dim oldEvents As Boolean: oldEvents = Application.EnableEvents
    Dim oldAlerts As Boolean: oldAlerts = Application.DisplayAlerts

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    On Error GoTo CleanFail

    Dim destWb As Workbook
    Set destWb = Workbooks.Add(xlWBATWorksheet)

    Dim outWs As Worksheet
    Set outWs = destWb.Worksheets(1)
    outWs.Name = "MergedData"

    Dim nextRow As Long: nextRow = 1
    Dim wroteHeader As Boolean: wroteHeader = False
    Dim capturedBaseFormatting As Boolean: capturedBaseFormatting = False

    Dim files As Collection
    Set files = ListExcelFiles(folderPath, srcWb.Name)

    If files.Count = 0 Then
        MsgBox "No Excel files found in:" & vbCrLf & folderPath, vbExclamation
        GoTo CleanExit
    End If

    Dim i As Long
    For i = 1 To files.Count
        Dim p As String: p = CStr(files(i))

        Dim wb As Workbook
        Set wb = Workbooks.Open(fileName:=p, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)

        Dim ws As Worksheet
        Set ws = FirstVisibleWorksheet(wb)

        If Not ws Is Nothing Then
            Dim rngUsed As Range
            Set rngUsed = SafeUsedRange(ws)

            If Not rngUsed Is Nothing Then
                Dim firstUsedRow As Long: firstUsedRow = rngUsed.Row
                Dim lastUsedRow As Long: lastUsedRow = rngUsed.Row + rngUsed.Rows.Count - 1
                Dim firstUsedCol As Long: firstUsedCol = rngUsed.Column
                Dim lastUsedCol As Long: lastUsedCol = rngUsed.Column + rngUsed.Columns.Count - 1

                Dim dataStartRow As Long
                dataStartRow = firstUsedRow + IIf(hasHeader, 1, 0)

                ' Write header once
                If hasHeader And Not wroteHeader Then
                    nextRow = WriteBlockToOutput( _
                        srcBlock:=ws.Range(ws.Cells(firstUsedRow, firstUsedCol), ws.Cells(firstUsedRow, lastUsedCol)), _
                        outWs:=outWs, _
                        nextRow:=nextRow, _
                        addProvenance:=addProvenance, _
                        srcFile:=wb.Name, _
                        srcSheet:=ws.Name, _
                        isHeader:=True, _
                        copyFormatsThisBlock:=True)

                    wroteHeader = True
                    capturedBaseFormatting = True
                End If

                ' Write data rows
                If dataStartRow <= lastUsedRow Then
                    Dim dataBlock As Range
                    Set dataBlock = ws.Range(ws.Cells(dataStartRow, firstUsedCol), ws.Cells(lastUsedRow, lastUsedCol))

                    Dim doFormats As Boolean
                    If copyFormatsEachBlock Then
                        doFormats = True
                    Else
                        doFormats = (Not capturedBaseFormatting)
                    End If

                    nextRow = WriteBlockToOutput( _
                        srcBlock:=dataBlock, _
                        outWs:=outWs, _
                        nextRow:=nextRow, _
                        addProvenance:=addProvenance, _
                        srcFile:=wb.Name, _
                        srcSheet:=ws.Name, _
                        isHeader:=False, _
                        copyFormatsThisBlock:=doFormats)

                    If doFormats Then capturedBaseFormatting = True
                End If
            End If
        End If

        wb.Close SaveChanges:=False
    Next i

    outWs.Columns.AutoFit

    Dim destPath As String
    destPath = folderPath & Application.PathSeparator & _
               "Merged_" & FileBaseName(srcWb.Name) & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".xlsx"

    destWb.SaveAs fileName:=destPath, FileFormat:=xlOpenXMLWorkbook
    destWb.Close SaveChanges:=False

CleanExit:
    Application.Calculation = oldCalc
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    Application.DisplayAlerts = oldAlerts

    MsgBox "Done. Merged output saved to:" & vbCrLf & destPath, vbInformation
    Exit Sub

CleanFail:
    On Error Resume Next
    Application.Calculation = oldCalc
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0

    MsgBox "Error: " & Err.Description, vbCritical
End Sub

' Writes a rectangular block to output at nextRow.
' Copies values via array (fast).
' Optionally copies formats + column widths (slower).
Private Function WriteBlockToOutput(ByVal srcBlock As Range, ByVal outWs As Worksheet, ByVal nextRow As Long, _
                                   ByVal addProvenance As Boolean, ByVal srcFile As String, ByVal srcSheet As String, _
                                   ByVal isHeader As Boolean, ByVal copyFormatsThisBlock As Boolean) As Long
    Dim rCount As Long: rCount = srcBlock.Rows.Count
    Dim cCount As Long: cCount = srcBlock.Columns.Count

    Dim destColStart As Long: destColStart = 1

    ' Provenance columns first
    If addProvenance Then
        If isHeader Then
            outWs.Cells(nextRow, 1).Value2 = "SourceFile"
            outWs.Cells(nextRow, 2).Value2 = "SourceSheet"
        Else
            Dim rr As Long
            For rr = 0 To rCount - 1
                outWs.Cells(nextRow + rr, 1).Value2 = srcFile
                outWs.Cells(nextRow + rr, 2).Value2 = srcSheet
            Next rr
        End If
        destColStart = 3
    End If

    ' Values via array (robust regardless of starting row/col)
    Dim v As Variant
    v = srcBlock.Value2

    Dim destTopLeft As Range
    Set destTopLeft = outWs.Cells(nextRow, destColStart)
    destTopLeft.Resize(rCount, cCount).Value2 = v

    ' Formats and column widths (optional)
    If copyFormatsThisBlock Then
        srcBlock.Copy
        destTopLeft.PasteSpecial xlPasteFormats
        destTopLeft.PasteSpecial xlPasteColumnWidths
        Application.CutCopyMode = False
    End If

    WriteBlockToOutput = nextRow + rCount
End Function

' Enumerate Excel files in folder; exclude active workbook; skip temp files
Private Function ListExcelFiles(ByVal folderPath As String, ByVal excludeWbName As String) As Collection
    Dim files As New Collection
    AddFilesByPattern files, folderPath, "*.xlsx", excludeWbName
    AddFilesByPattern files, folderPath, "*.xlsm", excludeWbName
    AddFilesByPattern files, folderPath, "*.xlsb", excludeWbName
    AddFilesByPattern files, folderPath, "*.xls", excludeWbName
    Set ListExcelFiles = files
End Function

Private Sub AddFilesByPattern(ByVal files As Collection, ByVal folderPath As String, ByVal pattern As String, ByVal excludeWbName As String)
    Dim f As String
    f = Dir$(folderPath & Application.PathSeparator & pattern)
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" Then
            If StrComp(f, excludeWbName, vbTextCompare) <> 0 Then
                files.Add folderPath & Application.PathSeparator & f
            End If
        End If
        f = Dir$()
    Loop
End Sub

Private Function FirstVisibleWorksheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            Set FirstVisibleWorksheet = ws
            Exit Function
        End If
    Next ws
    Set FirstVisibleWorksheet = Nothing
End Function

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

Private Function FileBaseName(ByVal fileName As String) As String
    Dim pos As Long
    pos = InStrRev(fileName, ".")
    If pos > 1 Then
        FileBaseName = Left$(fileName, pos - 1)
    Else
        FileBaseName = fileName
    End If
End Function

