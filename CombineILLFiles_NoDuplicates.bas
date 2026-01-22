' =============================================================================
' CombineILLFiles VBA Module (Dynamic Headers + Duplicate Removal)
' Purpose: Combine multiple ILL shipping export files into one workbook,
'          removing the summary/total lines after each Transaction Date group
' Features: 
'   - Dynamically expands headers when files have additional columns
'   - Maps data to correct columns regardless of source file structure
'   - Removes duplicate rows based on Package Tracking Number
'   - Error logging for files that cannot be opened
' =============================================================================

Option Explicit

Private masterHeaders As Collection      ' Ordered list of all headers
Private headerPositions As Object        ' Dictionary: header name -> column position
Private seenTrackingNumbers As Object    ' Dictionary: tracking number -> True (for dedup)
Private errorLog As Collection

Sub CombineILLFiles()
    
    Dim sourceFolder As String
    Dim outputWB As Workbook
    Dim outputWS As Worksheet
    Dim errorWS As Worksheet
    Dim sourceWB As Workbook
    Dim sourceWS As Worksheet
    Dim fileName As String
    Dim outputRow As Long
    Dim errorOutputRow As Long
    Dim sourceRow As Long
    Dim lastSourceRow As Long
    Dim lastSourceCol As Long
    Dim headerWritten As Boolean
    Dim fileCount As Long
    Dim successCount As Long
    Dim errorCount As Long
    Dim duplicateCount As Long
    Dim fd As FileDialog
    Dim cellValue As Variant
    Dim isSummaryRow As Boolean
    Dim trackingValue As Variant
    Dim trackingString As String
    Dim errItem As Variant
    Dim col As Long
    Dim errStr As String
    Dim colonPos As Long
    Dim headerName As String
    Dim targetCol As Long
    Dim sourceHeaders() As String
    Dim sourceColCount As Long
    Dim headersExpanded As Boolean
    Dim i As Long
    Dim isDuplicate As Boolean
    
    ' Initialize collections and dictionaries
    Set masterHeaders = New Collection
    Set headerPositions = CreateObject("Scripting.Dictionary")
    Set seenTrackingNumbers = CreateObject("Scripting.Dictionary")
    Set errorLog = New Collection
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    ' Create folder browser dialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.Title = "Select Folder Containing ILL Export Files"
    
    If fd.Show <> -1 Then
        MsgBox "No folder selected. Operation cancelled.", vbInformation
        GoTo CleanUp
    End If
    
    sourceFolder = fd.SelectedItems(1)
    If Right(sourceFolder, 1) <> "\" Then sourceFolder = sourceFolder & "\"
    
    ' Create new output workbook
    Set outputWB = Workbooks.Add(xlWBATWorksheet)
    Set outputWS = outputWB.Worksheets(1)
    
    On Error Resume Next
    outputWS.Name = "Combined"
    Err.Clear
    On Error GoTo 0
    
    outputRow = 2  ' Start data at row 2, row 1 reserved for headers
    headerWritten = False
    fileCount = 0
    successCount = 0
    errorCount = 0
    duplicateCount = 0
    headersExpanded = False
    
    ' Get first Excel file in folder
    fileName = Dir(sourceFolder & "*.xlsx")
    
    If fileName = "" Then
        MsgBox "No .xlsx files found in the selected folder.", vbExclamation
        outputWB.Close SaveChanges:=False
        GoTo CleanUp
    End If
    
    ' =========================================================================
    ' MAIN PROCESSING LOOP
    ' =========================================================================
    Do While fileName <> ""
        
        fileCount = fileCount + 1
        
        ' Attempt to open source workbook
        On Error Resume Next
        Set sourceWB = Workbooks.Open(fileName:=sourceFolder & fileName, ReadOnly:=True, UpdateLinks:=0)
        If Err.Number <> 0 Then
            errorLog.Add "OPEN ERROR: " & fileName & " - " & Err.Description
            errorCount = errorCount + 1
            Err.Clear
            On Error GoTo 0
            fileName = Dir()
            GoTo NextFile
        End If
        On Error GoTo 0
        
        Set sourceWS = sourceWB.Worksheets(1)
        
        ' Find the last row and column with data
        On Error Resume Next
        lastSourceRow = sourceWS.Cells(sourceWS.Rows.Count, 1).End(xlUp).Row
        lastSourceCol = sourceWS.Cells(1, sourceWS.Columns.Count).End(xlToLeft).Column
        If Err.Number <> 0 Then
            errorLog.Add "READ ERROR: " & fileName
            errorCount = errorCount + 1
            Err.Clear
            sourceWB.Close SaveChanges:=False
            On Error GoTo 0
            fileName = Dir()
            GoTo NextFile
        End If
        On Error GoTo 0
        
        ' Handle empty files
        If lastSourceRow < 1 Or lastSourceCol < 1 Then
            errorLog.Add "EMPTY FILE: " & fileName
            errorCount = errorCount + 1
            sourceWB.Close SaveChanges:=False
            fileName = Dir()
            GoTo NextFile
        End If
        
        ' Read source file headers
        ReDim sourceHeaders(1 To lastSourceCol)
        For col = 1 To lastSourceCol
            sourceHeaders(col) = Trim(CStr(sourceWS.Cells(1, col).Value & ""))
        Next col
        
        ' Process headers - add any new ones to master list
        For col = 1 To lastSourceCol
            headerName = sourceHeaders(col)
            If Len(headerName) > 0 Then
                If Not headerPositions.Exists(headerName) Then
                    ' New header found - add to master list
                    masterHeaders.Add headerName
                    headerPositions.Add headerName, masterHeaders.Count
                    headersExpanded = True
                End If
            End If
        Next col
        
        ' Write/update header row in output
        For i = 1 To masterHeaders.Count
            outputWS.Cells(1, i).Value = masterHeaders(i)
        Next i
        headerWritten = True
        
        ' Find the column index for Package Tracking Number in source file
        Dim trackingColIndex As Long
        trackingColIndex = 0
        For col = 1 To lastSourceCol
            If UCase(sourceHeaders(col)) = "PACKAGE TRACKING NUMBER" Then
                trackingColIndex = col
                Exit For
            End If
        Next col
        
        ' Process data rows (skip header row 1)
        For sourceRow = 2 To lastSourceRow
            
            isSummaryRow = False
            isDuplicate = False
            
            ' Get tracking number value
            If trackingColIndex > 0 Then
                trackingValue = sourceWS.Cells(sourceRow, trackingColIndex).Value
            Else
                trackingValue = sourceWS.Cells(sourceRow, 1).Value
            End If
            
            trackingString = Trim(CStr(trackingValue & ""))
            
            ' Check if this is a summary row (empty tracking number)
            If Len(trackingString) = 0 Then
                ' Check if any cell in the row has a numeric value (summary row indicator)
                Dim hasNumericValue As Boolean
                hasNumericValue = False
                
                For col = 1 To lastSourceCol
                    cellValue = sourceWS.Cells(sourceRow, col).Value
                    If IsNumeric(cellValue) And Not IsEmpty(cellValue) Then
                        hasNumericValue = True
                        Exit For
                    End If
                Next col
                
                If hasNumericValue Then
                    isSummaryRow = True
                End If
                
                ' Also check if row is completely empty
                If IsRowEmpty(sourceWS, sourceRow, lastSourceCol) Then
                    isSummaryRow = True
                End If
            Else
                ' Check for duplicate tracking number
                If seenTrackingNumbers.Exists(trackingString) Then
                    isDuplicate = True
                    duplicateCount = duplicateCount + 1
                End If
            End If
            
            ' Copy non-summary, non-duplicate rows to output, mapping to correct columns
            If Not isSummaryRow And Not isDuplicate Then
                ' Add tracking number to seen list
                If Len(trackingString) > 0 Then
                    seenTrackingNumbers.Add trackingString, True
                End If
                
                ' Write data to output
                For col = 1 To lastSourceCol
                    headerName = sourceHeaders(col)
                    If Len(headerName) > 0 And headerPositions.Exists(headerName) Then
                        targetCol = headerPositions(headerName)
                        outputWS.Cells(outputRow, targetCol).Value = sourceWS.Cells(sourceRow, col).Value
                    End If
                Next col
                outputRow = outputRow + 1
            End If
            
        Next sourceRow
        
        successCount = successCount + 1
        sourceWB.Close SaveChanges:=False
        
NextFile:
        fileName = Dir()
        
    Loop
    
    ' =========================================================================
    ' CREATE ERROR LOG SHEET (if any errors occurred)
    ' =========================================================================
    If errorLog.Count > 0 Then
        
        Set errorWS = outputWB.Worksheets.Add(After:=outputWS)
        
        On Error Resume Next
        errorWS.Name = "Errors"
        Err.Clear
        On Error GoTo 0
        
        errorWS.Cells(1, 1) = "Error Log"
        errorWS.Cells(1, 1).Font.Bold = True
        
        errorWS.Cells(3, 1) = "Generated:"
        errorWS.Cells(3, 2) = Now()
        
        errorWS.Cells(5, 1) = "Error Type"
        errorWS.Cells(5, 2) = "Details"
        errorWS.Range("A5:B5").Font.Bold = True
        
        errorOutputRow = 6
        For Each errItem In errorLog
            errStr = CStr(errItem)
            colonPos = InStr(errStr, ":")
            If colonPos > 0 Then
                errorWS.Cells(errorOutputRow, 1) = Left(errStr, colonPos - 1)
                errorWS.Cells(errorOutputRow, 2) = Trim(Mid(errStr, colonPos + 1))
            Else
                errorWS.Cells(errorOutputRow, 1) = errStr
            End If
            errorOutputRow = errorOutputRow + 1
        Next errItem
        
        On Error Resume Next
        errorWS.Columns("A:B").AutoFit
        On Error GoTo 0
        
    End If
    
    ' =========================================================================
    ' FINAL FORMATTING
    ' =========================================================================
    outputWS.Activate
    
    On Error Resume Next
    outputWS.Columns.AutoFit
    On Error GoTo 0
    
    If headerWritten Then
        On Error Resume Next
        outputWS.Rows(1).Font.Bold = True
        outputWS.Rows(1).Interior.Color = RGB(200, 200, 200)
        On Error GoTo 0
    End If
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    ' Build summary message
    Dim summaryMsg As String
    Dim totalDataRows As Long
    totalDataRows = outputRow - 2
    
    summaryMsg = "Processing Complete!" & vbCrLf & vbCrLf & _
                 "Files found: " & fileCount & vbCrLf & _
                 "Successfully processed: " & successCount & vbCrLf & _
                 "Files with errors: " & errorCount & vbCrLf & vbCrLf & _
                 "Total columns: " & masterHeaders.Count & vbCrLf & _
                 "Unique data rows: " & totalDataRows & vbCrLf & _
                 "Duplicates removed: " & duplicateCount & vbCrLf
    
    If headersExpanded Then
        summaryMsg = summaryMsg & vbCrLf & "Note: Some files had additional columns." & vbCrLf & _
                     "All unique headers have been merged."
    End If
    
    If errorLog.Count > 0 Then
        summaryMsg = summaryMsg & vbCrLf & "See 'Errors' sheet for details."
    End If
    
    MsgBox summaryMsg, vbInformation, "ILL File Combiner"
    
CleanUp:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Set masterHeaders = Nothing
    Set headerPositions = Nothing
    Set seenTrackingNumbers = Nothing
    Set errorLog = Nothing
    Set fd = Nothing
    
End Sub

' =============================================================================
' Helper function: Check if a row is completely empty
' =============================================================================
Private Function IsRowEmpty(ws As Worksheet, rowNum As Long, lastCol As Long) As Boolean
    Dim col As Long
    Dim cellVal As Variant
    
    IsRowEmpty = True
    
    On Error Resume Next
    For col = 1 To lastCol
        cellVal = ws.Cells(rowNum, col).Value
        If Not IsEmpty(cellVal) And Trim(CStr(cellVal & "")) <> "" Then
            IsRowEmpty = False
            Exit Function
        End If
    Next col
    On Error GoTo 0
    
End Function
