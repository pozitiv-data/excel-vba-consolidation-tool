Attribute VB_Name = "modConsolidate"
Option Explicit

' ============================================================
' Monthly Files Consolidation Tool            by pozitiv-data
' Reads every .xlsx file in one folder, adds employee details
' from the Directory sheet and refreshes the Summary report.
' Start here: ConsolidateAndRefresh (the button on Start).
' ============================================================

Private previousCalculation As Long

' ------------------------------------------------------------
' BUTTON: runs the whole process and shows the result
' ------------------------------------------------------------
Public Sub ConsolidateAndRefresh()
    MsgBox RunConsolidation(), vbInformation, "Consolidation Tool"
End Sub

' ------------------------------------------------------------
' BUTTON: lets the user pick the folder with monthly files
' ------------------------------------------------------------
Public Sub BrowseFolder()
    With Application.FileDialog(4)          ' 4 = folder picker
        .Title = "Choose the folder with monthly files"
        If .Show = -1 Then ThisWorkbook.Worksheets("Start").Range("SourceFolder").Value = .SelectedItems(1)
    End With
End Sub

' ------------------------------------------------------------
' MAIN: read all files, then replace the old results.
' Old data is cleared only after reading has finished, so a
' second run never creates duplicates.
' ------------------------------------------------------------
Public Function RunConsolidation() As String
    Dim fso As Object, file As Object, folderPath As String
    Dim people As Object, dataRows As Object, errorRows As Object, unknownIds As Object
    Dim filesRead As Long, filesFailed As Long, message As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set dataRows = CreateObject("Scripting.Dictionary")
    Set errorRows = CreateObject("Scripting.Dictionary")
    Set unknownIds = CreateObject("Scripting.Dictionary")

    ' Check the folder before touching anything
    folderPath = GetFolderPath()
    If Not fso.FolderExists(folderPath) Then
        RunConsolidation = "Folder not found: " & folderPath
        Exit Function
    End If

    On Error GoTo Failed
    SetQuietMode True
    Set people = LoadDirectory()

    ' Read the files one by one (names starting with ~$ are Excel lock files)
    For Each file In fso.GetFolder(folderPath).Files
        If LCase(fso.GetExtensionName(file.Name)) = "xlsx" And Left(file.Name, 2) <> "~$" Then
            Application.StatusBar = "Reading " & file.Name
            If ReadMonthlyFile(file.Path, file.Name, people, dataRows, errorRows, unknownIds) Then
                filesRead = filesRead + 1
            Else
                filesFailed = filesFailed + 1
            End If
        End If
    Next

    If filesRead + filesFailed = 0 Then
        SetQuietMode False
        RunConsolidation = "No .xlsx files found in: " & folderPath
        Exit Function
    End If

    ' Replace old results with the new ones
    WriteTable ThisWorkbook.Worksheets("All_Data").ListObjects("tblData"), dataRows
    WriteTable ThisWorkbook.Worksheets("Errors").ListObjects("tblErrors"), errorRows
    FormatDataTable
    RefreshSummary

    ' Build the closing message and the "Last run" line
    message = "Done: " & filesRead & " files, " & dataRows.Count & " rows, " & unknownIds.Count & " unknown IDs"
    If filesFailed > 0 Then message = message & ", " & filesFailed & " files not read (see Errors)"
    ThisWorkbook.Worksheets("Start").Range("LastRun").Value = "Last run: " & Format(Now, "yyyy-mm-dd hh:nn") & _
        ", files: " & filesRead & ", rows: " & dataRows.Count
    SetQuietMode False
    RunConsolidation = message
    Exit Function

    ' Any unexpected problem ends here instead of a crash
Failed:
    message = "Stopped: " & Err.Description
    SetQuietMode False
    RunConsolidation = message
End Function

' ------------------------------------------------------------
' Opens one file read-only and hands its data to ReadRows.
' Returns False (and logs the reason) if the file is unusable.
' ------------------------------------------------------------
Private Function ReadMonthlyFile(ByVal filePath As String, ByVal fileName As String, ByVal people As Object, _
        ByVal dataRows As Object, ByVal errorRows As Object, ByVal unknownIds As Object) As Boolean
    Dim source As Object, problem As String

    ReadMonthlyFile = False
    If IsWorkbookOpen(fileName) Then
        AddError errorRows, "File error", fileName, "", "", "File is open in Excel. Close it and run again."
        Exit Function
    End If

    ' The empty password makes protected files fail instead of asking
    Set source = Nothing
    On Error Resume Next
    Set source = Workbooks.Open(filePath, 0, True, , "")
    If source Is Nothing Then
        problem = "Could not open the file. It is damaged or protected by a password."
        On Error GoTo 0
        AddError errorRows, "File error", fileName, "", "", problem
        Exit Function
    End If

    Err.Clear
    problem = ReadRows(source.Worksheets(1), fileName, people, dataRows, errorRows, unknownIds)
    If Err.Number <> 0 Then problem = "Could not read the file: " & Err.Description
    source.Close False
    On Error GoTo 0

    If problem = "" Then
        ReadMonthlyFile = True
    Else
        AddError errorRows, "File error", fileName, "", "", problem
    End If
End Function

' ------------------------------------------------------------
' Checks every row of one sheet and stores the good ones.
' Returns an empty text if the sheet has the right columns.
' ------------------------------------------------------------
Private Function ReadRows(ByVal sheet As Object, ByVal fileName As String, ByVal people As Object, _
        ByVal dataRows As Object, ByVal errorRows As Object, ByVal unknownIds As Object) As String
    Dim values As Variant, person As Variant, r As Long, sheetRow As Long
    Dim colId As Long, colDate As Long, colProject As Long, colHours As Long
    Dim id As String, project As String

    values = sheet.UsedRange.Value
    If Not IsArray(values) Then
        ReadRows = "The first sheet is empty"
        Exit Function
    End If

    ' Find columns by header, so their order does not matter
    colId = FindColumn(values, "Employee ID")
    colDate = FindColumn(values, "Date")
    colProject = FindColumn(values, "Project")
    colHours = FindColumn(values, "Hours")
    If colId * colDate * colProject * colHours = 0 Then
        ReadRows = "Expected columns: Employee ID, Date, Project, Hours"
        Exit Function
    End If

    For r = 2 To UBound(values, 1)
        sheetRow = sheet.UsedRange.Row + r - 1
        id = CellText(values(r, colId))
        project = CellText(values(r, colProject))

        If id & project & CellText(values(r, colDate)) & CellText(values(r, colHours)) = "" Then
            ' Blank row: skip it
        ElseIf id = "" Then
            AddError errorRows, "Row skipped", fileName, sheetRow, "", "Employee ID is missing"
        ElseIf VarType(values(r, colDate)) <> vbDate Then
            AddError errorRows, "Row skipped", fileName, sheetRow, id, "Date is not a real date"
        ElseIf VarType(values(r, colHours)) <> vbDouble Then
            AddError errorRows, "Row skipped", fileName, sheetRow, id, "Hours is not a number"
        Else
            ' Look up the employee. Unknown IDs stay in All_Data, so no hours are lost
            If people.Exists(id) Then
                person = people(id)
            Else
                person = Array("Unknown", "Unknown", Empty)
                unknownIds(id) = True
                AddError errorRows, "Unknown ID", fileName, sheetRow, id, "Not in Directory. Hours counted, cost is 0."
            End If
            ' The empty slot is Cost, filled later by a formula
            dataRows.Add dataRows.Count + 1, Array(id, values(r, colDate), Format(values(r, colDate), "yyyy-mm"), _
                project, values(r, colHours), person(0), person(1), person(2), Empty, fileName)
        End If
    Next
    ReadRows = ""
End Function

' ------------------------------------------------------------
' Loads the Directory sheet into memory for a fast ID lookup
' ------------------------------------------------------------
Private Function LoadDirectory() As Object
    Dim people As Object, values As Variant, r As Long, id As String
    Set people = CreateObject("Scripting.Dictionary")
    people.CompareMode = 1                  ' 1 = ignore upper/lower case
    values = ThisWorkbook.Worksheets("Directory").ListObjects("Directory").DataBodyRange.Value
    For r = 1 To UBound(values, 1)
        id = CellText(values(r, 1))
        If id <> "" Then people(id) = Array(values(r, 2), values(r, 4), values(r, 5))
    Next
    Set LoadDirectory = people
End Function

' ------------------------------------------------------------
' Clears a table and writes all rows in one step
' ------------------------------------------------------------
Private Sub WriteTable(ByVal table As Object, ByVal rows As Object)
    Dim output() As Variant, r As Long, c As Long, columnCount As Long, line As Variant
    columnCount = table.ListColumns.Count

    If table.ShowAutoFilter Then table.Range.AutoFilter
    If Not table.DataBodyRange Is Nothing Then table.DataBodyRange.Delete
    table.ShowAutoFilter = True
    If rows.Count = 0 Then Exit Sub

    ReDim output(rows.Count - 1, columnCount - 1)
    For r = 1 To rows.Count
        line = rows(r)
        For c = 0 To columnCount - 1
            output(r - 1, c) = line(c)
        Next
    Next

    table.Resize table.HeaderRowRange.Resize(rows.Count + 1)
    ' Month must stay text, otherwise Excel turns 2026-01 into a date
    If table.Name = "tblData" Then table.ListColumns("Month").DataBodyRange.NumberFormat = "@"
    table.DataBodyRange.Value = output
End Sub

' ------------------------------------------------------------
' Adds the Cost formula and number formats to All_Data
' ------------------------------------------------------------
Private Sub FormatDataTable()
    With ThisWorkbook.Worksheets("All_Data").ListObjects("tblData")
        If .DataBodyRange Is Nothing Then Exit Sub
        .ListColumns("Cost").DataBodyRange.Formula = "=[@Hours]*[@Rate]"
        .ListColumns("Date").DataBodyRange.NumberFormat = "yyyy-mm-dd"
        .ListColumns("Hours").DataBodyRange.NumberFormat = "0.0"
        .ListColumns("Rate").DataBodyRange.NumberFormat = "[$$-409]#,##0.00"
        .ListColumns("Cost").DataBodyRange.NumberFormat = "[$$-409]#,##0.00"
    End With
End Sub

' ------------------------------------------------------------
' Recalculates and refreshes the pivot tables and charts
' ------------------------------------------------------------
Private Sub RefreshSummary()
    Dim pivot As Object
    Application.Calculate
    For Each pivot In ThisWorkbook.Worksheets("Summary").PivotTables
        pivot.PivotCache.Refresh
    Next
End Sub

' ------------------------------------------------------------
' Adds one line to the error list
' ------------------------------------------------------------
Private Sub AddError(ByVal errorRows As Object, ByVal errorType As String, ByVal fileName As String, _
        ByVal sheetRow As Variant, ByVal id As String, ByVal details As String)
    errorRows.Add errorRows.Count + 1, Array(errorType, fileName, sheetRow, id, details)
End Sub

' ------------------------------------------------------------
' Small helpers
' ------------------------------------------------------------

' Returns the folder from Start. A short name such as
' "monthly_files" means a folder next to this workbook.
Private Function GetFolderPath() As String
    Dim folderPath As String
    folderPath = Trim(ThisWorkbook.Worksheets("Start").Range("SourceFolder").Value)
    If folderPath = "" Then folderPath = "monthly_files"
    If InStr(folderPath, ":") = 0 And Left(folderPath, 2) <> "\\" Then folderPath = ThisWorkbook.Path & "\" & folderPath
    GetFolderPath = folderPath
End Function

' Returns the column number of a header, or 0 if it is missing
Private Function FindColumn(ByVal values As Variant, ByVal header As String) As Long
    Dim c As Long
    FindColumn = 0
    For c = 1 To UBound(values, 2)
        If LCase(CellText(values(1, c))) = LCase(header) Then
            FindColumn = c
            Exit Function
        End If
    Next
End Function

' Returns a cell value as clean text, also for cells such as #N/A
Private Function CellText(ByVal value As Variant) As String
    If VarType(value) = vbError Then
        CellText = "#ERROR"
    Else
        CellText = Trim(CStr(value))
    End If
End Function

' Tells whether a workbook with this name is already open
Private Function IsWorkbookOpen(ByVal fileName As String) As Boolean
    Dim book As Object
    IsWorkbookOpen = False
    For Each book In Workbooks
        If LCase(book.Name) = LCase(fileName) Then IsWorkbookOpen = True
    Next
End Function

' Turns screen updates and alerts off during the run, then back on
Private Sub SetQuietMode(ByVal quiet As Boolean)
    If quiet Then
        previousCalculation = Application.Calculation
        Application.Calculation = -4135     ' -4135 = manual
    ElseIf previousCalculation <> 0 Then
        Application.Calculation = previousCalculation
    End If
    Application.ScreenUpdating = Not quiet
    Application.DisplayAlerts = Not quiet
    Application.EnableEvents = Not quiet
    If Not quiet Then Application.StatusBar = False
End Sub
