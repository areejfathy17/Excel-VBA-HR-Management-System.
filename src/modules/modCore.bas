Attribute VB_Name = "modCore"
Option Explicit
' =====================================================================
' modCore - shared helpers for all forms (v2)
' Search, IDs, audit stamping, audit log, sheet protection
' =====================================================================

Public Const APP_PASSWORD As String = "1234"   ' demo password - change it per deployment
Public Const AUDIT_SHEET As String = "AuditLog"

' ---------- safe conversions ----------
Public Function SafeLng(ByVal v As Variant) As Long
    If IsNumeric(v) And Trim(CStr(v)) <> "" Then SafeLng = CLng(v) Else SafeLng = 0
End Function

Public Function SafeDate(ByVal v As Variant) As Date
    If IsDate(v) Then SafeDate = CDate(v) Else SafeDate = DateSerial(1900, 1, 1)
End Function

Public Function CurrentUser() As String
    CurrentUser = Application.UserName
    If Trim(CurrentUser) = "" Then CurrentUser = Environ$("USERNAME")
End Function

Public Function Tbl(ByVal sheetName As String, ByVal tableName As String) As ListObject
    Set Tbl = ThisWorkbook.Worksheets(sheetName).ListObjects(tableName)
End Function

Public Function ColIdx(ByVal lo As ListObject, ByVal colName As String) As Long
    ColIdx = lo.ListColumns(colName).Index
End Function

' ---------- employee search ----------
' Search by ID (exact) or by name (exact first, then partial).
' Returns the table row Range, or Nothing. msg explains failures.
Public Function FindEmployee(ByVal empID As String, ByVal empName As String, _
                             ByRef msg As String) As Range
    Dim lo As ListObject, r As Range, hits As Long, partialHit As Range
    Set lo = Tbl("Employees_DB", "Tbl_Main")
    msg = ""
    If lo.DataBodyRange Is Nothing Then msg = "Employee database is empty.": Exit Function

    If Trim(empID) <> "" Then
        For Each r In lo.DataBodyRange.Rows
            If SafeLng(r.Cells(ColIdx(lo, "EmpID")).Value) = SafeLng(empID) Then
                Set FindEmployee = r: Exit Function
            End If
        Next r
        msg = "Employee not found.": Exit Function
    End If

    For Each r In lo.DataBodyRange.Rows
        Dim nm As String
        nm = LCase(Trim(CStr(r.Cells(ColIdx(lo, "EmpName")).Value)))
        If nm <> "" Then
            If nm = LCase(Trim(empName)) Then Set FindEmployee = r: Exit Function
            If InStr(1, nm, LCase(Trim(empName)), vbTextCompare) > 0 Then
                hits = hits + 1
                If partialHit Is Nothing Then Set partialHit = r
            End If
        End If
    Next r

    If hits = 1 Then
        Set FindEmployee = partialHit
    ElseIf hits > 1 Then
        msg = hits & " employees match this name. Please type the full name or use the ID."
    Else
        msg = "Employee not found."
    End If
End Function

Public Function EmpStatusOf(ByVal empRow As Range) As String
    Dim lo As ListObject
    Set lo = Tbl("Employees_DB", "Tbl_Main")
    EmpStatusOf = LCase(Trim(CStr(empRow.Cells(ColIdx(lo, "EmpStatus")).Value)))
End Function

' Latest row for an employee in any table, by a date column
Public Function LatestRowFor(ByVal lo As ListObject, ByVal empID As Long, _
                             ByVal dateCol As String) As Range
    Dim r As Range, best As Date, d As Date
    best = DateSerial(1900, 1, 1)
    If lo.DataBodyRange Is Nothing Then Exit Function
    For Each r In lo.DataBodyRange.Rows
        If SafeLng(r.Cells(ColIdx(lo, "EmpID")).Value) = empID Then
            d = SafeDate(r.Cells(ColIdx(lo, dateCol)).Value)
            If d >= best Then best = d: Set LatestRowFor = r
        End If
    Next r
End Function

Public Function NextID(ByVal lo As ListObject, ByVal idCol As String) As Long
    If lo.DataBodyRange Is Nothing Then
        NextID = 1
    Else
        NextID = Application.WorksheetFunction.Max(lo.ListColumns(idCol).DataBodyRange) + 1
    End If
End Function

' ---------- audit ----------
Public Sub StampCreated(ByVal rowRange As Range, ByVal lo As ListObject)
    On Error Resume Next
    rowRange.Cells(ColIdx(lo, "CreatedBy")).Value = CurrentUser()
    rowRange.Cells(ColIdx(lo, "CreatedAt")).Value = Now
    On Error GoTo 0
End Sub

Public Sub LogAction(ByVal action As String, ByVal tableName As String, _
                     ByVal recordID As Variant, ByVal details As String)
    Dim ws As Worksheet, lo As ListObject, nr As ListRow
    Set ws = ThisWorkbook.Worksheets(AUDIT_SHEET)
    Set lo = ws.ListObjects("Tbl_Audit")
    ws.Unprotect APP_PASSWORD
    Set nr = lo.ListRows.Add
    With nr.Range
        .Cells(1).Value = Now
        .Cells(2).Value = CurrentUser()
        .Cells(3).Value = action
        .Cells(4).Value = tableName
        .Cells(5).Value = recordID
        .Cells(6).Value = details
    End With
    ws.Protect APP_PASSWORD, UserInterfaceOnly:=True, AllowFiltering:=True
End Sub

' ---------- protection ----------
Public Sub UnlockData()
    Dim n As Variant
    For Each n In Array("Employees_DB", "Employees_Status", "Violations", "Leaves")
        ThisWorkbook.Worksheets(n).Unprotect APP_PASSWORD
    Next n
End Sub

Public Sub LockData()
    Dim n As Variant
    For Each n In Array("Employees_DB", "Employees_Status", "Violations", "Leaves", AUDIT_SHEET)
        ThisWorkbook.Worksheets(n).Protect APP_PASSWORD, UserInterfaceOnly:=True, _
            AllowFiltering:=True, AllowSorting:=True
    Next n
End Sub

Public Function Confirm(ByVal text As String) As Boolean
    Confirm = (MsgBox(text, vbQuestion + vbYesNo, "Confirm") = vbYes)
End Function
