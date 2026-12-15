' =====================================================================
' frmLeaves (Leaves) - v2
' Code-behind of the Leaves form.
' Search loads the employee's latest leave; Edit/Delete act on it.
' =====================================================================
Option Explicit

Private isEmployeeLoaded As Boolean
Private isEmployeeActive As Boolean
Private curLeave As Range

Private Sub UserForm_Initialize()
    ' Arabic captions set in code (the VBA editor can't store Arabic text)
    btnEdit.Caption = ChrW(1578) & ChrW(1593) & ChrW(1583) & ChrW(1610) & ChrW(1604)   ' Edit
    btnDelete.Caption = ChrW(1581) & ChrW(1584) & ChrW(1601)                          ' Delete
    ClearAll
End Sub

Private Sub ClearAll()
    txtEmpID.Locked = False: txtEmpName.Locked = False: txtPhone.Locked = False
    cboJobTitle.Locked = False: cboShift.Locked = False
    txtEmpID.Value = "": txtEmpName.Value = "": txtPhone.Value = ""
    cboJobTitle.Value = "": cboShift.Value = ""
    ClearLeaveFields
    isEmployeeLoaded = False: isEmployeeActive = False
    Set curLeave = Nothing
    btnEdit.Enabled = False: btnDelete.Enabled = False
End Sub

Private Sub ClearLeaveFields()
    cboLeaveType.Value = "": txtLeaveDate.Value = "": txtDailyCount.Value = ""
    chkApproved.Value = False: chkRejected.Value = False: txtNotes.Value = ""
End Sub

Private Sub btnSearch_Click()
    Dim emp As Range, msg As String, loE As ListObject, loS As ListObject, loL As ListObject
    Dim st As Range, s As String, ls As String

    If Trim(txtEmpID.Value) = "" And Trim(txtEmpName.Value) = "" Then
        MsgBox "Please enter Employee ID or Employee Name.", vbExclamation: Exit Sub
    End If
    If Trim(txtEmpID.Value) <> "" And Trim(txtEmpName.Value) <> "" Then
        MsgBox "Search by Employee ID OR Name, not both.", vbExclamation: Exit Sub
    End If
    If Trim(txtEmpID.Value) <> "" And Not IsNumeric(txtEmpID.Value) Then
        MsgBox "Employee ID must be numeric.", vbCritical: Exit Sub
    End If

    Set emp = FindEmployee(txtEmpID.Value, txtEmpName.Value, msg)
    If emp Is Nothing Then MsgBox msg, vbCritical: Exit Sub

    Set loE = Tbl("Employees_DB", "Tbl_Main")
    txtEmpID.Value = emp.Cells(ColIdx(loE, "EmpID")).Value
    txtEmpName.Value = emp.Cells(ColIdx(loE, "EmpName")).Value
    txtPhone.Value = emp.Cells(ColIdx(loE, "Phone")).Value
    s = EmpStatusOf(emp)
    isEmployeeActive = Not (s = "inactive" Or s = "terminated")
    isEmployeeLoaded = True

    Set loS = Tbl("Employees_Status", "Tbl_Emp_Status")
    Set st = LatestRowFor(loS, SafeLng(txtEmpID.Value), "StatusDate")
    If Not st Is Nothing Then
        cboShift.Value = st.Cells(ColIdx(loS, "Shift")).Value
        cboJobTitle.Value = st.Cells(ColIdx(loS, "JobTitle")).Value
    Else
        MsgBox "Employee has no status history.", vbExclamation, "Warning"
    End If
    txtEmpID.Locked = True: txtEmpName.Locked = True: txtPhone.Locked = True
    cboShift.Locked = True: cboJobTitle.Locked = True

    Set loL = Tbl("Leaves", "Tbl_Leaves")
    Set curLeave = LatestRowFor(loL, SafeLng(txtEmpID.Value), "LeaveDate")
    ClearLeaveFields
    If Not curLeave Is Nothing Then
        cboLeaveType.Value = curLeave.Cells(ColIdx(loL, "LeaveType")).Value
        txtLeaveDate.Value = curLeave.Cells(ColIdx(loL, "LeaveDate")).Value
        txtDailyCount.Value = curLeave.Cells(ColIdx(loL, "DailyCount")).Value
        txtNotes.Value = curLeave.Cells(ColIdx(loL, "Notes")).Value
        ls = LCase(CStr(curLeave.Cells(ColIdx(loL, "LeaveStatus")).Value))
        chkApproved.Value = (ls = "approved")
        chkRejected.Value = (ls = "rejected")
    End If
    btnEdit.Enabled = isEmployeeActive And Not curLeave Is Nothing
    btnDelete.Enabled = Not curLeave Is Nothing

    If Not isEmployeeActive Then
        MsgBox "Employee is " & s & ". You can view data but cannot add or edit.", vbInformation
    End If
End Sub

Private Function ValidEntry() As Boolean
    If Trim(cboLeaveType.Value) = "" Then MsgBox "Please select Leave Type.", vbExclamation: Exit Function
    If Not IsDate(txtLeaveDate.Value) Then MsgBox "Please enter a valid Leave Date.", vbExclamation: Exit Function
    If Not IsNumeric(txtDailyCount.Value) Then MsgBox "Daily Count must be a number.", vbExclamation: Exit Function
    If CDbl(txtDailyCount.Value) <= 0 Then MsgBox "Daily Count must be greater than zero.", vbExclamation: Exit Function
    If chkApproved.Value And chkRejected.Value Then
        MsgBox "Leave cannot be Approved and Rejected at the same time.", vbExclamation: Exit Function
    End If
    ValidEntry = True
End Function

Private Function LeaveStatusText() As String
    If chkApproved.Value Then
        LeaveStatusText = "Approved"
    ElseIf chkRejected.Value Then
        LeaveStatusText = "Rejected"
    Else
        LeaveStatusText = "Pending"
    End If
End Function

Private Function IsDuplicate(ByVal lo As ListObject, ByVal skipRow As Range) As Boolean
    Dim r As Range
    If lo.DataBodyRange Is Nothing Then Exit Function
    For Each r In lo.DataBodyRange.Rows
        If skipRow Is Nothing Then GoTo CheckIt
        If r.Row = skipRow.Row Then GoTo NextRow
CheckIt:
        If SafeLng(r.Cells(ColIdx(lo, "EmpID")).Value) = SafeLng(txtEmpID.Value) _
           And SafeDate(r.Cells(ColIdx(lo, "LeaveDate")).Value) = CDate(txtLeaveDate.Value) _
           And LCase(Trim(r.Cells(ColIdx(lo, "LeaveType")).Value)) = LCase(Trim(cboLeaveType.Value)) Then
            IsDuplicate = True: Exit Function
        End If
NextRow:
    Next r
End Function

Private Sub WriteFields(ByVal rw As Range, ByVal lo As ListObject)
    With rw
        .Cells(ColIdx(lo, "LeaveType")).Value = cboLeaveType.Value
        .Cells(ColIdx(lo, "LeaveDate")).Value = CDate(txtLeaveDate.Value)
        .Cells(ColIdx(lo, "DailyCount")).Value = CDbl(txtDailyCount.Value)
        .Cells(ColIdx(lo, "LeaveStatus")).Value = LeaveStatusText()
        .Cells(ColIdx(lo, "Notes")).Value = txtNotes.Value
    End With
End Sub

Private Sub btnAdd_Click()
    Dim lo As ListObject, nr As ListRow, newID As Long
    If Not isEmployeeLoaded Then MsgBox "Please search for employee first.", vbExclamation: Exit Sub
    If Not isEmployeeActive Then MsgBox "Cannot add leave for Inactive or Terminated employee.", vbCritical: Exit Sub
    If Not ValidEntry() Then Exit Sub
    Set lo = Tbl("Leaves", "Tbl_Leaves")
    If IsDuplicate(lo, Nothing) Then MsgBox "This leave already exists for this employee.", vbCritical: Exit Sub

    newID = NextID(lo, "LeaveID")
    UnlockData
    Set nr = lo.ListRows.Add
    With nr.Range
        .Cells(ColIdx(lo, "LeaveID")).Value = newID
        .Cells(ColIdx(lo, "EmpID")).Value = SafeLng(txtEmpID.Value)
        .Cells(ColIdx(lo, "EmpName")).Value = txtEmpName.Value
    End With
    WriteFields nr.Range, lo
    StampCreated nr.Range, lo
    LockData
    LogAction "Add", "Leaves", newID, txtEmpID.Value & " - " & cboLeaveType.Value

    Set curLeave = nr.Range
    btnEdit.Enabled = True: btnDelete.Enabled = True
    MsgBox "Leave #" & newID & " added successfully.", vbInformation
End Sub

Private Sub btnEdit_Click()
    Dim lo As ListObject, id As Variant
    If curLeave Is Nothing Then MsgBox "No leave loaded to edit.", vbExclamation: Exit Sub
    If Not ValidEntry() Then Exit Sub
    Set lo = Tbl("Leaves", "Tbl_Leaves")
    If IsDuplicate(lo, curLeave) Then MsgBox "Another leave with the same date and type exists.", vbCritical: Exit Sub
    id = curLeave.Cells(ColIdx(lo, "LeaveID")).Value
    If Not Confirm("Save changes to leave #" & id & "?") Then Exit Sub
    UnlockData
    WriteFields curLeave, lo
    LockData
    LogAction "Edit", "Leaves", id, cboLeaveType.Value & " / " & LeaveStatusText()
    MsgBox "Leave #" & id & " updated.", vbInformation
End Sub

Private Sub btnDelete_Click()
    Dim lo As ListObject, id As Variant
    If curLeave Is Nothing Then MsgBox "No leave loaded to delete.", vbExclamation: Exit Sub
    Set lo = Tbl("Leaves", "Tbl_Leaves")
    id = curLeave.Cells(ColIdx(lo, "LeaveID")).Value
    If Not Confirm("Delete leave #" & id & "?" & vbCrLf & "This cannot be undone.") Then Exit Sub
    UnlockData
    lo.ListRows(curLeave.Row - lo.HeaderRowRange.Row).Delete
    LockData
    LogAction "Delete", "Leaves", id, txtEmpID.Value
    MsgBox "Leave #" & id & " deleted.", vbInformation
    Dim empID As String: empID = txtEmpID.Value
    Call ClearAll: txtEmpID.Value = empID: btnSearch_Click
End Sub

Private Sub btnBack_Click()
    ClearAll
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub
