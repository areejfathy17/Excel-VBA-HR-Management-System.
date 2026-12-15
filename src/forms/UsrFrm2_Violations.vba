' =====================================================================
' UsrFrm2 (Monthly Violations) - v2
' Code-behind of the Monthly Violations form.
' Search loads the employee's latest violation; Edit/Delete act on it.
' =====================================================================
Option Explicit

Private isEmployeeLoaded As Boolean
Private isEmployeeActive As Boolean
Private curViolation As Range

Private Sub UserForm_Initialize()
    ' Arabic captions set in code (the VBA editor can't store Arabic text)
    btnEdit.Caption = ChrW(1578) & ChrW(1593) & ChrW(1583) & ChrW(1610) & ChrW(1604)   ' Edit
    btnDelete.Caption = ChrW(1581) & ChrW(1584) & ChrW(1601)                          ' Delete
    ClearForm
End Sub

Private Sub ClearForm()
    txtEmpID.Locked = False: txtEmpName.Locked = False
    cboJobTitle.Locked = False: cboShift.Locked = False
    txtEmpID.Value = "": txtEmpName.Value = ""
    cboJobTitle.Value = "": cboShift.Value = ""
    ClearViolationFields
    isEmployeeLoaded = False: isEmployeeActive = False
    Set curViolation = Nothing
    btnEdit.Enabled = False: btnDelete.Enabled = False
End Sub

Private Sub ClearViolationFields()
    cboViolationType.Value = "": txtViolationLocation.Value = ""
    txtViolationDate.Value = "": chkIsSigned.Value = False: TextBoxNotes.Value = ""
End Sub

Private Sub btnSearch_Click()
    Dim emp As Range, msg As String, loE As ListObject, loS As ListObject, loV As ListObject
    Dim st As Range, s As String

    If Trim(txtEmpID.Value) = "" And Trim(txtEmpName.Value) = "" Then
        MsgBox "Please enter Employee ID or Employee Name.", vbExclamation, "Search": Exit Sub
    End If
    If Trim(txtEmpID.Value) <> "" And Trim(txtEmpName.Value) <> "" Then
        MsgBox "Please search by Employee ID or Name, not both.", vbExclamation, "Search": Exit Sub
    End If
    If Trim(txtEmpID.Value) <> "" And Not IsNumeric(txtEmpID.Value) Then
        MsgBox "Employee ID must be numeric.", vbCritical, "Invalid Input": Exit Sub
    End If

    Set emp = FindEmployee(txtEmpID.Value, txtEmpName.Value, msg)
    If emp Is Nothing Then MsgBox msg, vbCritical, "Search Result": Exit Sub

    Set loE = Tbl("Employees_DB", "Tbl_Main")
    txtEmpID.Value = emp.Cells(ColIdx(loE, "EmpID")).Value
    txtEmpName.Value = emp.Cells(ColIdx(loE, "EmpName")).Value
    cboJobTitle.Value = emp.Cells(ColIdx(loE, "JobTitle")).Value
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
    txtEmpID.Locked = True: txtEmpName.Locked = True
    cboShift.Locked = True: cboJobTitle.Locked = True

    Set loV = Tbl("Violations", "Tbl_Violations")
    Set curViolation = LatestRowFor(loV, SafeLng(txtEmpID.Value), "ViolationDate")
    If Not curViolation Is Nothing Then
        cboViolationType.Value = curViolation.Cells(ColIdx(loV, "ViolationType")).Value
        txtViolationLocation.Value = curViolation.Cells(ColIdx(loV, "ViolationLocation")).Value
        txtViolationDate.Value = curViolation.Cells(ColIdx(loV, "ViolationDate")).Value
        chkIsSigned.Value = CBool(curViolation.Cells(ColIdx(loV, "IsSigned")).Value)
        TextBoxNotes.Value = curViolation.Cells(ColIdx(loV, "Notes")).Value
    Else
        ClearViolationFields
    End If
    btnEdit.Enabled = isEmployeeActive And Not curViolation Is Nothing
    btnDelete.Enabled = Not curViolation Is Nothing

    If Not isEmployeeActive Then
        MsgBox "Employee is " & s & ". You can view data but cannot add or edit.", vbInformation
    End If
End Sub

Private Function ValidEntry() As Boolean
    If Trim(cboViolationType.Value) = "" Then MsgBox "Please select a violation type.", vbExclamation: Exit Function
    If Trim(txtViolationDate.Value) = "" Then txtViolationDate.Value = FormatDateTime(Date, vbShortDate)
    If Not IsDate(txtViolationDate.Value) Then MsgBox "Please enter a valid violation date.", vbExclamation: Exit Function
    ValidEntry = True
End Function

Private Sub WriteFields(ByVal rw As Range, ByVal lo As ListObject)
    With rw
        .Cells(ColIdx(lo, "ViolationType")).Value = cboViolationType.Value
        .Cells(ColIdx(lo, "ViolationLocation")).Value = txtViolationLocation.Value
        .Cells(ColIdx(lo, "ViolationDate")).Value = CDate(txtViolationDate.Value)
        .Cells(ColIdx(lo, "IsSigned")).Value = chkIsSigned.Value
        .Cells(ColIdx(lo, "Notes")).Value = TextBoxNotes.Value
    End With
End Sub

Private Sub btnAdd_Click()
    Dim lo As ListObject, nr As ListRow, newID As Long
    If Not isEmployeeLoaded Then MsgBox "Please search for an employee first.", vbExclamation: Exit Sub
    If Not isEmployeeActive Then MsgBox "Cannot add record. Employee is not active.", vbCritical: Exit Sub
    If Not ValidEntry() Then Exit Sub

    Set lo = Tbl("Violations", "Tbl_Violations")
    newID = NextID(lo, "ViolationID")
    UnlockData
    Set nr = lo.ListRows.Add
    With nr.Range
        .Cells(ColIdx(lo, "ViolationID")).Value = newID
        .Cells(ColIdx(lo, "EmpID")).Value = SafeLng(txtEmpID.Value)
        .Cells(ColIdx(lo, "EmpName")).Value = txtEmpName.Value
        .Cells(ColIdx(lo, "JobTitle")).Value = cboJobTitle.Value
        .Cells(ColIdx(lo, "Shift")).Value = cboShift.Value
    End With
    WriteFields nr.Range, lo
    StampCreated nr.Range, lo
    LockData
    LogAction "Add", "Violations", newID, txtEmpID.Value & " - " & cboViolationType.Value

    Set curViolation = nr.Range
    btnEdit.Enabled = True: btnDelete.Enabled = True
    MsgBox "Violation #" & newID & " added successfully.", vbInformation, "Success"
End Sub

Private Sub btnEdit_Click()
    Dim lo As ListObject, id As Variant
    If curViolation Is Nothing Then MsgBox "No violation loaded to edit.", vbExclamation: Exit Sub
    If Not ValidEntry() Then Exit Sub
    Set lo = Tbl("Violations", "Tbl_Violations")
    id = curViolation.Cells(ColIdx(lo, "ViolationID")).Value
    If Not Confirm("Save changes to violation #" & id & "?") Then Exit Sub
    UnlockData
    WriteFields curViolation, lo
    LockData
    LogAction "Edit", "Violations", id, cboViolationType.Value
    MsgBox "Violation #" & id & " updated.", vbInformation, "Success"
End Sub

Private Sub btnDelete_Click()
    Dim lo As ListObject, id As Variant
    If curViolation Is Nothing Then MsgBox "No violation loaded to delete.", vbExclamation: Exit Sub
    Set lo = Tbl("Violations", "Tbl_Violations")
    id = curViolation.Cells(ColIdx(lo, "ViolationID")).Value
    If Not Confirm("Delete violation #" & id & "?" & vbCrLf & "This cannot be undone.") Then Exit Sub
    UnlockData
    lo.ListRows(curViolation.Row - lo.HeaderRowRange.Row).Delete
    LockData
    LogAction "Delete", "Violations", id, txtEmpID.Value
    MsgBox "Violation #" & id & " deleted.", vbInformation, "Done"
    Dim empID As String: empID = txtEmpID.Value
    Call ClearForm: txtEmpID.Value = empID: btnSearch_Click
End Sub

Private Sub btnBack_Click()
    ClearForm
    txtEmpID.SetFocus
End Sub

Private Sub btnCancell_Click()
    Unload Me
End Sub
