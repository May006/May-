Attribute VB_Name = "InternshipTrackerPrototype"
Option Explicit

' =============================
' Internship Tracking Prototype
' =============================
' What this macro does:
' 1) Cleans text fields (trim spaces, remove non-breaking spaces)
' 2) Standardises status labels to a controlled set
' 3) Removes duplicate rows based on configurable key columns
' 4) Validates status values and flags invalid entries
' 5) Generates a simple status count report
'
' Expected sheet layout (row 1 headers):
' - Candidate Name
' - Email
' - Company
' - Role
' - Status
' - Last Updated
'
' You can run RunInternshipWorkflowPrototype to execute all steps.

Private Const DATA_SHEET As String = "Internship_Tracker"
Private Const REPORT_SHEET As String = "Status_Report"
Private Const HEADER_ROW As Long = 1

Private Type PrototypeStats
    RowsProcessed As Long
    CellsTrimmed As Long
    StatusValuesStandardised As Long
    DuplicateRowsRemoved As Long
    InvalidStatusCount As Long
End Type

Public Sub RunInternshipWorkflowPrototype()
    Dim wsData As Worksheet
    Dim wsReport As Worksheet
    Dim stats As PrototypeStats

    On Error GoTo ErrHandler

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set wsData = EnsureWorksheet(DATA_SHEET)
    Set wsReport = EnsureWorksheet(REPORT_SHEET)

    stats.RowsProcessed = GetLastDataRow(wsData) - HEADER_ROW
    If stats.RowsProcessed <= 0 Then
        MsgBox "No internship records found to process on sheet: " & DATA_SHEET, vbExclamation
        GoTo SafeExit
    End If

    CleanData wsData, stats
    StandardiseStatusColumn wsData, stats
    stats.DuplicateRowsRemoved = RemoveDuplicateRecords(wsData)
    ValidateStatusColumn wsData, stats
    BuildStatusReport wsData, wsReport

    MsgBox BuildSummaryMessage(stats), vbInformation, "Internship Tracker Prototype"

SafeExit:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
    Exit Sub

ErrHandler:
    MsgBox "Prototype failed: " & Err.Description, vbCritical
    Resume SafeExit
End Sub

Private Sub CleanData(ByVal ws As Worksheet, ByRef stats As PrototypeStats)
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long, c As Long
    Dim originalValue As String
    Dim cleanedValue As String

    lastRow = GetLastDataRow(ws)
    lastCol = ws.Cells(HEADER_ROW, ws.Columns.Count).End(xlToLeft).Column

    For r = HEADER_ROW + 1 To lastRow
        For c = 1 To lastCol
            If VarType(ws.Cells(r, c).Value) = vbString Then
                originalValue = CStr(ws.Cells(r, c).Value)
                cleanedValue = CleanText(originalValue)
                If cleanedValue <> originalValue Then
                    ws.Cells(r, c).Value = cleanedValue
                    stats.CellsTrimmed = stats.CellsTrimmed + 1
                End If
            End If
        Next c
    Next r
End Sub

Private Sub StandardiseStatusColumn(ByVal ws As Worksheet, ByRef stats As PrototypeStats)
    Dim statusCol As Long
    Dim lastRow As Long
    Dim r As Long
    Dim rawStatus As String
    Dim mappedStatus As String

    statusCol = GetColumnByHeader(ws, "Status")
    If statusCol = 0 Then Exit Sub

    lastRow = GetLastDataRow(ws)

    For r = HEADER_ROW + 1 To lastRow
        rawStatus = CStr(ws.Cells(r, statusCol).Value)
        mappedStatus = MapStatus(rawStatus)

        If mappedStatus <> "" Then
            If ws.Cells(r, statusCol).Value <> mappedStatus Then
                ws.Cells(r, statusCol).Value = mappedStatus
                stats.StatusValuesStandardised = stats.StatusValuesStandardised + 1
            End If
        End If
    Next r
End Sub

Private Function RemoveDuplicateRecords(ByVal ws As Worksheet) As Long
    Dim lastRowBefore As Long
    Dim lastRowAfter As Long
    Dim keyCols() As Long

    keyCols = BuildDuplicateKeyColumns(ws)
    If UBound(keyCols) < LBound(keyCols) Then
        RemoveDuplicateRecords = 0
        Exit Function
    End If

    lastRowBefore = GetLastDataRow(ws)

    ws.Range(ws.Cells(HEADER_ROW, 1), ws.Cells(lastRowBefore, ws.Cells(HEADER_ROW, ws.Columns.Count).End(xlToLeft).Column)) _
      .RemoveDuplicates Columns:=keyCols, Header:=xlYes

    lastRowAfter = GetLastDataRow(ws)
    RemoveDuplicateRecords = Application.Max(0, lastRowBefore - lastRowAfter)
End Function

Private Sub ValidateStatusColumn(ByVal ws As Worksheet, ByRef stats As PrototypeStats)
    Dim statusCol As Long
    Dim lastRow As Long
    Dim r As Long
    Dim statusValue As String

    statusCol = GetColumnByHeader(ws, "Status")
    If statusCol = 0 Then Exit Sub

    lastRow = GetLastDataRow(ws)

    ws.Columns(statusCol).Validation.Delete
    ws.Columns(statusCol).Interior.ColorIndex = xlColorIndexNone

    With ws.Range(ws.Cells(HEADER_ROW + 1, statusCol), ws.Cells(lastRow, statusCol)).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, _
             Formula1:="Applied,In Review,Interview Scheduled,Offer Received,Rejected,Withdrawn,On Hold"
        .IgnoreBlank = True
        .InCellDropdown = True
        .InputTitle = "Valid Status"
        .ErrorTitle = "Invalid Status"
        .InputMessage = "Choose a status from the approved list."
        .ErrorMessage = "Status must match the approved values."
        .ShowInput = True
        .ShowError = True
    End With

    For r = HEADER_ROW + 1 To lastRow
        statusValue = CStr(ws.Cells(r, statusCol).Value)
        If statusValue <> "" And Not IsValidStatus(statusValue) Then
            ws.Cells(r, statusCol).Interior.Color = RGB(255, 199, 206)
            stats.InvalidStatusCount = stats.InvalidStatusCount + 1
        End If
    Next r
End Sub

Private Sub BuildStatusReport(ByVal wsData As Worksheet, ByVal wsReport As Worksheet)
    Dim statusCol As Long
    Dim lastRow As Long
    Dim r As Long
    Dim statusValue As String
    Dim dict As Object
    Dim key As Variant
    Dim reportRow As Long

    statusCol = GetColumnByHeader(wsData, "Status")
    If statusCol = 0 Then Exit Sub

    Set dict = CreateObject("Scripting.Dictionary")
    lastRow = GetLastDataRow(wsData)

    For r = HEADER_ROW + 1 To lastRow
        statusValue = CStr(wsData.Cells(r, statusCol).Value)
        If statusValue = "" Then statusValue = "(Blank)"

        If dict.Exists(statusValue) Then
            dict(statusValue) = dict(statusValue) + 1
        Else
            dict.Add statusValue, 1
        End If
    Next r

    wsReport.Cells.Clear
    wsReport.Range("A1").Value = "Status"
    wsReport.Range("B1").Value = "Count"

    reportRow = 2
    For Each key In dict.Keys
        wsReport.Cells(reportRow, 1).Value = key
        wsReport.Cells(reportRow, 2).Value = dict(key)
        reportRow = reportRow + 1
    Next key

    wsReport.Columns("A:B").AutoFit
End Sub

Private Function BuildDuplicateKeyColumns(ByVal ws As Worksheet) As Long()
    Dim keys() As Long
    Dim i As Long

    ReDim keys(1 To 3)
    keys(1) = GetColumnByHeader(ws, "Candidate Name")
    keys(2) = GetColumnByHeader(ws, "Email")
    keys(3) = GetColumnByHeader(ws, "Company")

    For i = LBound(keys) To UBound(keys)
        If keys(i) = 0 Then
            ReDim BuildDuplicateKeyColumns(1 To 0)
            Exit Function
        End If
    Next i

    BuildDuplicateKeyColumns = keys
End Function

Private Function GetColumnByHeader(ByVal ws As Worksheet, ByVal headerName As String) As Long
    Dim lastCol As Long
    Dim c As Long

    lastCol = ws.Cells(HEADER_ROW, ws.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastCol
        If StrComp(CleanText(CStr(ws.Cells(HEADER_ROW, c).Value)), headerName, vbTextCompare) = 0 Then
            GetColumnByHeader = c
            Exit Function
        End If
    Next c

    GetColumnByHeader = 0
End Function

Private Function CleanText(ByVal inputText As String) As String
    Dim temp As String

    temp = Replace(inputText, Chr(160), " ")
    temp = Application.WorksheetFunction.Trim(temp)
    CleanText = temp
End Function

Private Function MapStatus(ByVal rawStatus As String) As String
    Dim normalized As String

    normalized = LCase$(CleanText(rawStatus))

    Select Case normalized
        Case "applied", "application sent", "submitted"
            MapStatus = "Applied"
        Case "in review", "screening", "under review"
            MapStatus = "In Review"
        Case "interview", "interview scheduled", "interviewing"
            MapStatus = "Interview Scheduled"
        Case "offer", "offer received", "selected"
            MapStatus = "Offer Received"
        Case "rejected", "declined"
            MapStatus = "Rejected"
        Case "withdrawn", "withdrew"
            MapStatus = "Withdrawn"
        Case "on hold", "paused", "pending"
            MapStatus = "On Hold"
        Case Else
            MapStatus = rawStatus
    End Select
End Function

Private Function IsValidStatus(ByVal statusValue As String) As Boolean
    Select Case CleanText(statusValue)
        Case "Applied", "In Review", "Interview Scheduled", "Offer Received", "Rejected", "Withdrawn", "On Hold"
            IsValidStatus = True
        Case Else
            IsValidStatus = False
    End Select
End Function

Private Function GetLastDataRow(ByVal ws As Worksheet) As Long
    Dim lastCell As Range

    Set lastCell = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If lastCell Is Nothing Then
        GetLastDataRow = HEADER_ROW
    Else
        GetLastDataRow = lastCell.Row
    End If
End Function

Private Function EnsureWorksheet(ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set EnsureWorksheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If EnsureWorksheet Is Nothing Then
        Set EnsureWorksheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        EnsureWorksheet.Name = sheetName
    End If
End Function

Private Function BuildSummaryMessage(ByVal stats As PrototypeStats) As String
    BuildSummaryMessage = _
        "Prototype run completed:" & vbCrLf & vbCrLf & _
        "Rows processed: " & stats.RowsProcessed & vbCrLf & _
        "Cells cleaned (trim/space fixes): " & stats.CellsTrimmed & vbCrLf & _
        "Statuses standardised: " & stats.StatusValuesStandardised & vbCrLf & _
        "Duplicate rows removed: " & stats.DuplicateRowsRemoved & vbCrLf & _
        "Invalid statuses flagged: " & stats.InvalidStatusCount
End Function
