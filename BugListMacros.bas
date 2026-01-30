Option Explicit

Public Sub SplitBugListByCustomerProject()
    Dim wsSource As Worksheet
    Dim wsTarget As Worksheet
    Dim lastRow As Long, headerRow As Long
    Dim projectCol As Long
    Dim rowIndex As Long
    Dim projectName As String
    Dim nextRow As Long
    Dim dict As Object
    Dim i As Long
    Dim baseName As String
    Dim sheetName As String
    Dim suffix As Long
    Dim suffixText As String

    Set dict = CreateObject("Scripting.Dictionary")

    ' Set your source sheet name
    Set wsSource = ThisWorkbook.Sheets("NVBugsExport_QS_PS") ' Change if needed
    headerRow = 1

    ' Find the column number for "Customer Project"
    For i = 1 To wsSource.Cells(headerRow, wsSource.Columns.Count).End(xlToLeft).Column
        If Trim(wsSource.Cells(headerRow, i).Value) = "Customer Project" Then
            projectCol = i
            Exit For
        End If
    Next i

    If projectCol = 0 Then
        MsgBox "Customer Project column not found!"
        Exit Sub
    End If

    ' Find last used row in the source sheet
    On Error Resume Next
    lastRow = wsSource.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    On Error GoTo 0

    If lastRow <= headerRow Then
        MsgBox "No data rows found!"
        Exit Sub
    End If

    ' Loop through each row in the full table
    For rowIndex = headerRow + 1 To lastRow
        projectName = Trim(wsSource.Cells(rowIndex, projectCol).Value)
        If projectName = "" Then
            projectName = "No_customer_projectname"
        End If

        If Not dict.Exists(projectName) Then
            baseName = SanitizeSheetName(Left(projectName, 31))
            If baseName = "" Then
                baseName = "Project"
            End If

            sheetName = baseName
            If SheetExists(sheetName) Then
                suffix = 1
                Do
                    suffixText = "_" & suffix
                    sheetName = Left(baseName, 31 - Len(suffixText)) & suffixText
                    suffix = suffix + 1
                Loop While SheetExists(sheetName)
            End If

            Set wsTarget = Sheets.Add(After:=Sheets(Sheets.Count))
            wsTarget.Name = sheetName ' Sheet name max 31 chars
            ' Copy header
            wsSource.Rows(headerRow).Copy Destination:=wsTarget.Rows(1)
            dict.Add projectName, wsTarget
        Else
            Set wsTarget = dict(projectName)
        End If

        ' Find next empty row in target sheet
        nextRow = wsTarget.Cells(wsTarget.Rows.Count, 1).End(xlUp).Row + 1

        ' Copy row
        wsSource.Rows(rowIndex).Copy Destination:=wsTarget.Rows(nextRow)
    Next rowIndex

    MsgBox "Bug list split by Customer Project completed!"
End Sub

Public Sub DeleteBlankRowsInAllSheets()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim colCount As Long
    Dim i As Long

    ' Loop through all worksheets starting from the 4th one
    For i = 4 To ThisWorkbook.Worksheets.Count
        Set ws = ThisWorkbook.Worksheets(i)

        ' Skip empty sheets
        If WorksheetFunction.CountA(ws.Cells) = 0 Then GoTo NextSheet

        colCount = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

        On Error Resume Next
        lastRow = ws.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
        On Error GoTo 0

        If lastRow = 0 Then GoTo NextSheet

        ' Loop from bottom to top to avoid skipping rows after deletion
        For rowIndex = lastRow To 1 Step -1
            If WorksheetFunction.CountA(ws.Range(ws.Cells(rowIndex, 1), ws.Cells(rowIndex, colCount))) = 0 Then
                ws.Rows(rowIndex).Delete
            End If
        Next rowIndex

NextSheet:
    Next i

    MsgBox "Blank rows deleted from all sheets except the first 3!"
End Sub

Private Function SanitizeSheetName(ByVal sheetName As String) As String
    Dim invalidChars As Variant
    Dim ch As Variant

    invalidChars = Array("/", "\", "?", "*", "[", "]", ":")
    For Each ch In invalidChars
        sheetName = Replace(sheetName, ch, "_")
    Next ch

    SanitizeSheetName = Trim(sheetName)
End Function

Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    SheetExists = Not ws Is Nothing
    On Error GoTo 0
End Function
