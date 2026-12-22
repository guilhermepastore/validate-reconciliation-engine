Attribute VB_Name = "ConsolidateBillingDocs"
'===============================================================================
' ConsolidateBillingDocs
'-------------------------------------------------------------------------------
' Walks a folder of billing documents, pulls the detail rows out of each one and
' stacks them into a single sheet that the reconciliation can run against.
'
' The problem this solves is not arithmetic. It is that the detail arrives as
' hundreds of separate files, one per customer per week, each needing to be
' opened, checked, and copied by hand. Done manually the work is measured in
' days; the bottleneck is file handling, not analysis.
'
' Three things make the difference between a macro that saves time and one that
' creates a new problem:
'
'   1. It never writes to the source files. They are opened read-only and closed
'      without saving, so a crash mid-run cannot corrupt the originals.
'   2. Every file processed is logged with its row count. A silent skip is worse
'      than a loud failure, because the total still looks plausible.
'   3. A file that cannot be read is recorded and the run continues. One bad
'      file should not cost the whole batch.
'
' Written December 2026 as a reference implementation. Synthetic data only.
'===============================================================================
Option Explicit

Private Const HEADER_ROW As Long = 1
Private Const SHEET_OUTPUT As String = "Consolidated"
Private Const SHEET_LOG As String = "Run Log"

Public Sub ConsolidateFolder()

    Dim folderPath As String
    folderPath = PickFolder()
    If Len(folderPath) = 0 Then Exit Sub

    Dim startedAt As Double
    startedAt = Timer

    Dim wsOut As Worksheet, wsLog As Worksheet
    Set wsOut = ResetSheet(SHEET_OUTPUT)
    Set wsLog = ResetSheet(SHEET_LOG)

    WriteLogHeader wsLog

    Dim prevCalc As XlCalculation
    prevCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    Dim fileName As String
    Dim nextOut As Long, logRow As Long
    Dim filesOk As Long, filesFailed As Long, rowsTotal As Long
    Dim headerWritten As Boolean

    nextOut = 1
    logRow = 2

    fileName = Dir(folderPath & "*.xls*")

    Do While Len(fileName) > 0

        Dim wbSrc As Workbook
        Dim rowsRead As Long
        rowsRead = 0

        On Error Resume Next
        Set wbSrc = Workbooks.Open( _
            fileName:=folderPath & fileName, _
            ReadOnly:=True, _
            UpdateLinks:=0)
        On Error GoTo 0

        If wbSrc Is Nothing Then
            filesFailed = filesFailed + 1
            WriteLogRow wsLog, logRow, fileName, 0, "FAILED - could not open"
            logRow = logRow + 1
        Else
            Dim wsSrc As Worksheet
            Set wsSrc = wbSrc.Worksheets(1)

            Dim lastRow As Long, lastCol As Long
            lastRow = wsSrc.Cells(wsSrc.Rows.Count, 1).End(xlUp).Row
            lastCol = wsSrc.Cells(HEADER_ROW, wsSrc.Columns.Count).End(xlToLeft).Column

            If lastRow <= HEADER_ROW Then
                WriteLogRow wsLog, logRow, fileName, 0, "SKIPPED - no detail rows"
                filesFailed = filesFailed + 1
            Else
                If Not headerWritten Then
                    wsSrc.Range(wsSrc.Cells(HEADER_ROW, 1), _
                                wsSrc.Cells(HEADER_ROW, lastCol)).Copy
                    wsOut.Cells(1, 1).PasteSpecial xlPasteValues
                    wsOut.Cells(1, lastCol + 1).Value = "source_file"
                    nextOut = 2
                    headerWritten = True
                End If

                rowsRead = lastRow - HEADER_ROW

                wsSrc.Range(wsSrc.Cells(HEADER_ROW + 1, 1), _
                            wsSrc.Cells(lastRow, lastCol)).Copy
                wsOut.Cells(nextOut, 1).PasteSpecial xlPasteValues

                ' Stamp provenance on every row. Without this, a number that
                ' looks wrong three weeks later cannot be traced to its file.
                wsOut.Range(wsOut.Cells(nextOut, lastCol + 1), _
                            wsOut.Cells(nextOut + rowsRead - 1, lastCol + 1)).Value = fileName

                nextOut = nextOut + rowsRead
                rowsTotal = rowsTotal + rowsRead
                filesOk = filesOk + 1

                WriteLogRow wsLog, logRow, fileName, rowsRead, "OK"
            End If

            logRow = logRow + 1
            wbSrc.Close SaveChanges:=False
            Set wbSrc = Nothing
        End If

        fileName = Dir
    Loop

    Application.CutCopyMode = False
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculation = prevCalc

    WriteRunSummary wsLog, logRow + 1, filesOk, filesFailed, rowsTotal, Timer - startedAt

    wsOut.Columns.AutoFit
    wsLog.Columns.AutoFit
    wsLog.Activate

    MsgBox "Consolidation finished." & vbCrLf & vbCrLf & _
           "Files read:    " & filesOk & vbCrLf & _
           "Files failed:  " & filesFailed & vbCrLf & _
           "Rows loaded:   " & Format(rowsTotal, "#,##0") & vbCrLf & _
           "Elapsed:       " & Format(Timer - startedAt, "0.0") & "s" & vbCrLf & vbCrLf & _
           "Check the Run Log before using the output.", _
           vbInformation, "ConsolidateBillingDocs"

End Sub


Private Function PickFolder() As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Select the folder containing the billing documents"
        .AllowMultiSelect = False
        If .Show <> -1 Then
            PickFolder = vbNullString
            Exit Function
        End If
        PickFolder = .SelectedItems(1)
    End With
    If Right$(PickFolder, 1) <> Application.PathSeparator Then
        PickFolder = PickFolder & Application.PathSeparator
    End If
End Function


Private Function ResetSheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = sheetName
    Else
        ws.Cells.Clear
    End If

    Set ResetSheet = ws
End Function


Private Sub WriteLogHeader(ByVal ws As Worksheet)
    ws.Range("A1:C1").Value = Array("File", "Rows read", "Status")
    ws.Range("A1:C1").Font.Bold = True
End Sub


Private Sub WriteLogRow(ByVal ws As Worksheet, ByVal r As Long, _
                        ByVal fileName As String, ByVal rowsRead As Long, _
                        ByVal status As String)
    ws.Cells(r, 1).Value = fileName
    ws.Cells(r, 2).Value = rowsRead
    ws.Cells(r, 3).Value = status
End Sub


Private Sub WriteRunSummary(ByVal ws As Worksheet, ByVal r As Long, _
                            ByVal filesOk As Long, ByVal filesFailed As Long, _
                            ByVal rowsTotal As Long, ByVal elapsed As Double)
    ws.Cells(r, 1).Value = "RUN SUMMARY"
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r + 1, 1).Value = "Run at"
    ws.Cells(r + 1, 2).Value = Now
    ws.Cells(r + 2, 1).Value = "Files read"
    ws.Cells(r + 2, 2).Value = filesOk
    ws.Cells(r + 3, 1).Value = "Files failed or skipped"
    ws.Cells(r + 3, 2).Value = filesFailed
    ws.Cells(r + 4, 1).Value = "Rows loaded"
    ws.Cells(r + 4, 2).Value = rowsTotal
    ws.Cells(r + 5, 1).Value = "Elapsed (s)"
    ws.Cells(r + 5, 2).Value = Round(elapsed, 1)
End Sub
