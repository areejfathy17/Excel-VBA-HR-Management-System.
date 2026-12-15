' =====================================================================
' UsrFrm1 (Employee Status) - v2
' Code-behind of the Employee Status form: search, add, edit, delete, audit.
' =====================================================================
Option Explicit

Private isEmployeeLoaded As Boolean
Private isEmployeeActive As Boolean
Private lastLoadedStatusDate As Date
Private lastStatusRow As Range

Private Sub UserForm_Initialize()
    ' Arabic captions set in code (the VBA editor can't store Arabic text)
    btnEdit.Caption = ChrW(1578) & ChrW(1593) & ChrW(1583) & ChrW(1610) & ChrW(1604)   ' Edit
    btnDelete.Caption = ChrW(1581) & ChrW(1584) & ChrW(1601)                          ' Delete
    ClearAll
End Sub

Private Sub UserForm_Activate()
    TextBox1.SetFocus
End Sub

Private Sub ClearAll()
    TextBox1.Locked = False: TextBox2.Locked = False
    TextBox1.Value = "": TextBox2.Value = ""
    ComboBox1.Value = "": cboJobTitle.Value = ""
    txtJoinDate.Value = "": txtStatDate.Value = ""
    txtNum.Value = "": txtEmail.Value = "": txtNotes.Value = ""
    isEmployeeLoaded = False: isEmployeeActive = False
    lastLoadedStatusDate = DateSerial(1900, 1, 1)
    Set lastStatusRow = Nothing
    btnAdd.Enabled = False: btnEdit.Enabled = False: btnDelete.Enabled = False
End Sub

Private Sub btnSearch_Click()
    Dim emp As Range, msg As String, loE As ListObject, loS As ListObject, st As String

    If Trim(TextBox1.Value) = "" And Trim(TextBox2.Value) = "" Then
        MsgBox "Please enter Employee ID or Employee Name.", vbExclamation, "Search": Exit Sub
    End If
    If Trim(TextBox1.Value) <> "" And Trim(TextBox2.Value) <> "" Then
        MsgBox "Search by Employee ID or Name, not both.", vbExclamation, "Search": Exit Sub
    End If
    If Trim(TextBox1.Value) <> "" And Not IsNumeric(TextBox1.Value) Then
        MsgBox "Employee ID must be numeric.", vbCritical, "Invalid Input": Exit Sub
    End If

    Set emp = FindEmployee(TextBox1.Value, TextBox2.Value, msg)
    If emp Is Nothing Then MsgBox msg, vbCritical, "Search Result": Exit Sub

    Set loE = Tbl("Employees_DB", "Tbl_Main")
    TextBox1.Value = emp.Cells(ColIdx(loE, "EmpID")).Value          ' fixes search-by-name crash
    TextBox2.Value = emp.Cells(ColIdx(loE, "EmpName")).Value
    txtJoinDate.Value = emp.Cells(ColIdx(loE, "JoinDate")).Value
    txtNum.Value = emp.Cells(ColIdx(loE, "Phone")).Value
    txtEmail.Value = emp.Cells(ColIdx(loE, "Email")).Value
    TextBox1.Locked = True: TextBox2.Locked = True

    st = EmpStatusOf(emp)
    isEmployeeLoaded = True
    isEmployeeActive = Not (st = "inactive" Or st = "terminated")

    Set loS = Tbl("Employees_Status", "Tbl_Emp_Status")
    Set lastStatusRow = LatestRowFor(loS, SafeLng(TextBox1.Value), "StatusDate")
    If Not lastStatusRow Is Nothing Then
        ComboBox1.Value = lastStatusRow.Cells(ColIdx(loS, "Shift")).Value
        cboJobTitle.Value = lastStatusRow.Cells(ColIdx(loS, "JobTitle")).Value
        txtStatDate.Value = lastStatusRow.Cells(ColIdx(loS, "StatusDate")).Value
        txtNotes.Value = lastStatusRow.Cells(ColIdx(loS, "Notes")).Value
        lastLoadedStatusDate = SafeDate(txtStatDate.Value)               ' fixes date check
    Else
        lastLoadedStatusDate = DateSerial(1900, 1, 1)
    End If

    btnAdd.Enabled = isEmployeeActive
    btnEdit.Enabled = isEmployeeActive And Not lastStatusRow Is Nothing
    btnDelete.Enabled = Not lastStatusRow Is Nothing

    If Not isEmployeeActive Then
        MsgBox "Employee status is: " & st & vbCrLf & _
               "You can view data but cannot add or edit.", vbInformation, "Employee Status"
    End If
End Sub

Private Function ValidEntry() As Boolean
    If Trim(ComboBox1.Value) = "" Then MsgBox "Please select a shift.", vbExclamation: Exit Function
    If Trim(cboJobTitle.Value) = "" Then MsgBox "Please select a job title.", vbExclamation: Exit Function
    If Not IsDate(txtStatDate.Value) Then MsgBox "Please enter a valid status date.", vbCritical: Exit Function
    ValidEntry = True
End Function

Private Sub btnAdd_Click()
    Dim lo As ListObject, nr As ListRow
    If Not isEmployeeLoaded Then MsgBox "Please search for an employee first.", vbExclamation: Exit Sub
    If Not isEmployeeActive Then MsgBox "Employee is not active.", vbCritical: Exit Sub
    If Not ValidEntry() Then Exit Sub
    If CDate(txtStatDate.Value) <= lastLoadedStatusDate Then
        MsgBox "Status date must be later than the last status date (" & _
               FormatDateTime(lastLoadedStatusDate, vbShortDate) & ").", vbCritical, "Invalid Date": Exit Sub
    End If

    Set lo = Tbl("Employees_Status", "Tbl_Emp_Status")
    UnlockData
    Set nr = lo.ListRows.Add
    With nr.Range
        .Cells(ColIdx(lo, "EmpID")).Value = SafeLng(TextBox1.Value)
        .Cells(ColIdx(lo, "EmpName")).Value = TextBox2.Value
        .Cells(ColIdx(lo, "Shift")).Value = ComboBox1.Value
        .Cells(ColIdx(lo, "JobTitle")).Value = cboJobTitle.Value
        .Cells(ColIdx(lo, "JoinDate")).Value = txtJoinDate.Value
        .Cells(ColIdx(lo, "StatusDate")).Value = CDate(txtStatDate.Value)
        .Cells(ColIdx(lo, "Phone")).Value = txtNum.Value
        .Cells(ColIdx(lo, "Email")).Value = txtEmail.Value
        .Cells(ColIdx(lo, "Notes")).Value = txtNotes.Value
    End With
    StampCreated nr.Range, lo
    LockData
    LogAction "Add", "Employees_Status", TextBox1.Value, ComboBox1.Value & " / " & cboJobTitle.Value

    Set lastStatusRow = nr.Range
    lastLoadedStatusDate = CDate(txtStatDate.Value)
    btnEdit.Enabled = True: btnDelete.Enabled = True
    MsgBox "Employee status added successfully.", vbInformation, "Success"
End Sub

Private Sub btnEdit_Click()
    Dim lo As ListObject
    If lastStatusRow Is Nothing Then MsgBox "No status record to edit.", vbExclamation: Exit Sub
    If Not isEmployeeActive Then MsgBox "Employee is not active.", vbCritical: Exit Sub
    If Not ValidEntry() Then Exit Sub
    If Not Confirm("Save changes to the latest status record?") Then Exit Sub

    Set lo = Tbl("Employees_Status", "Tbl_Emp_Status")
    UnlockData
    With lastStatusRow
        .Cells(ColIdx(lo, "Shift")).Value = ComboBox1.Value
        .Cells(ColIdx(lo, "JobTitle")).Value = cboJobTitle.Value
        .Cells(ColIdx(lo, "StatusDate")).Value = CDate(txtStatDate.Value)
        .Cells(ColIdx(lo, "Notes")).Value = txtNotes.Value
    End With
    LockData
    LogAction "Edit", "Employees_Status", TextBox1.Value, ComboBox1.Value & " / " & cboJobTitle.Value
    lastLoadedStatusDate = CDate(txtStatDate.Value)
    MsgBox "Status record updated.", vbInformation, "Success"
End Sub

Private Sub btnDelete_Click()
    Dim lo As ListObject
    If lastStatusRow Is Nothing Then MsgBox "No status record to delete.", vbExclamation: Exit Sub
    If Not Confirm("Delete the latest status record of employee " & TextBox1.Value & "?" & vbCrLf & _
                   "This cannot be undone.") Then Exit Sub
    Set lo = Tbl("Employees_Status", "Tbl_Emp_Status")
    UnlockData
    lo.ListRows(lastStatusRow.Row - lo.HeaderRowRange.Row).Delete
    LockData
    LogAction "Delete", "Employees_Status", TextBox1.Value, "Latest status removed"
    MsgBox "Status record deleted.", vbInformation, "Done"
    Dim id As String: id = TextBox1.Value
    Call ClearAll: TextBox1.Value = id: btnSearch_Click     ' reload previous status
End Sub

Private Sub btnBack_Click()
    ClearAll
    TextBox1.SetFocus
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub
