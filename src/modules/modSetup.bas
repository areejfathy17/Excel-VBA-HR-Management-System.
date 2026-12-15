Attribute VB_Name = "modSetup"
Option Explicit
' =====================================================================
' modSetup - run SetupV2 ONCE on a copy of the workbook.
'  1) adds missing audit columns
'  2) creates the AuditLog sheet + Tbl_Audit
'  3) replaces all data with anonymized sample data (HR_SampleData.xlsx)
'  4) builds the Dashboard sheet
'  5) protects the data sheets
' =====================================================================

Public Sub SetupV2()
    If Not Confirm("This will REPLACE all records with sample data." & vbCrLf & _
                   "Run it on a copy of the file. Continue?") Then Exit Sub
    Application.ScreenUpdating = False
    On Error GoTo Fail

    UnlockAll
    EnsureColumn Tbl("Employees_Status", "Tbl_Emp_Status"), "CreatedBy"
    EnsureColumn Tbl("Employees_Status", "Tbl_Emp_Status"), "CreatedAt"
    EnsureColumn Tbl("Leaves", "Tbl_Leaves"), "CreatedBy"
    EnsureAuditSheet
    LoadSampleData
    BuildDashboard
    LockData

    Application.ScreenUpdating = True
    MsgBox "Setup finished. Sample data loaded, dashboard built, sheets protected.", vbInformation
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    MsgBox "Setup stopped: " & Err.Description, vbCritical
End Sub

Private Sub UnlockAll()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        On Error Resume Next
        ws.Unprotect APP_PASSWORD
        On Error GoTo 0
    Next ws
End Sub

Private Sub EnsureColumn(ByVal lo As ListObject, ByVal colName As String)
    Dim c As ListColumn
    For Each c In lo.ListColumns
        If c.Name = colName Then Exit Sub
    Next c
    lo.ListColumns.Add.Name = colName
End Sub

Private Sub EnsureAuditSheet()
    Dim ws As Worksheet, lo As ListObject
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(AUDIT_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = AUDIT_SHEET
    End If
    If ws.ListObjects.Count = 0 Then
        ws.Range("A1:F1").Value = Array("Time", "User", "Action", "Table", "RecordID", "Details")
        Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:F2"), , xlYes)
        lo.Name = "Tbl_Audit"
        lo.ListRows(1).Delete
        ws.Columns("A").NumberFormat = "yyyy-mm-dd hh:mm"
        ws.Columns("A:F").ColumnWidth = 20
        ws.DisplayRightToLeft = False
    End If
End Sub

' Copies each sheet of HR_SampleData.xlsx into its table (same column order).
Private Sub LoadSampleData()
    Dim path As String, src As Workbook
    path = ThisWorkbook.path & Application.PathSeparator & "HR_SampleData.xlsx"
    If Dir(path) = "" Then Err.Raise vbObjectError + 1, , "HR_SampleData.xlsx not found next to this file."
    Set src = Workbooks.Open(path, ReadOnly:=True)

    FillTable src.Worksheets("Employees"), Tbl("Employees_DB", "Tbl_Main")
    FillTable src.Worksheets("Status"), Tbl("Employees_Status", "Tbl_Emp_Status")
    FillTable src.Worksheets("Violations"), Tbl("Violations", "Tbl_Violations")
    FillTable src.Worksheets("Leaves"), Tbl("Leaves", "Tbl_Leaves")

    src.Close SaveChanges:=False
    ThisWorkbook.Worksheets("Sheet1").Activate
End Sub

Private Sub FillTable(ByVal srcWs As Worksheet, ByVal lo As ListObject)
    Dim data As Variant, nRows As Long, nCols As Long, i As Long, j As Long
    Dim r As Range

    ' empty the table (keeps headers and formatting)
    If Not lo.DataBodyRange Is Nothing Then lo.DataBodyRange.Rows.Delete

    nRows = srcWs.Cells(srcWs.Rows.Count, 1).End(xlUp).Row - 1
    nCols = srcWs.Cells(1, srcWs.Columns.Count).End(xlToLeft).Column
    If nRows < 1 Then Exit Sub
    data = srcWs.Range("A2").Resize(nRows, nCols).Value

    For i = 1 To nRows
        Set r = lo.ListRows.Add.Range
        For j = 1 To nCols
            r.Cells(ColIdx(lo, CStr(srcWs.Cells(1, j).Value))).Value = data(i, j)
        Next j
        On Error Resume Next
        r.Cells(ColIdx(lo, "CreatedBy")).Value = "Sample data"
        r.Cells(ColIdx(lo, "CreatedAt")).Value = Now
        On Error GoTo 0
    Next i
End Sub
