Attribute VB_Name = "modNav"
Option Explicit
' =====================================================================
' modNav - start-menu navigation: Exit, Employees DB, Settings.
' Run NavSetup once: wires the existing start-menu buttons and adds
' a "back to menu" button on the Employees_DB and Data sheets.
' =====================================================================

Public Sub ExitApp()
    If MsgBox("Save and close the system?", vbQuestion + vbYesNo, "Exit") = vbNo Then Exit Sub
    ThisWorkbook.Save
    ThisWorkbook.Close SaveChanges:=False
End Sub

Public Sub OpenEmployeesDB()
    With ThisWorkbook.Worksheets("Employees_DB")
        .Activate
        .Range("A1").Select
    End With
End Sub

Public Sub OpenSettings()
    With ThisWorkbook.Worksheets("Data")
        .Activate
        .Range("A1").Select
    End With
End Sub

Public Sub NavSetup()
    Dim s As Shape, t As String, n As Long
    For Each s In ThisWorkbook.Worksheets("Sheet1").Shapes
        t = ""
        On Error Resume Next
        t = s.TextFrame2.TextRange.Text
        If s.Type = msoGroup Then t = t & GroupText(s)
        t = Replace(Replace(Replace(t, ChrW(&H640), ""), " ", ""), ChrW(160), "")   ' ignore tatweel and spaces
        On Error GoTo 0
        If InStr(t, AR("062E 0631 0648 062C")) > 0 Then s.OnAction = "ExitApp": n = n + 1
        If InStr(t, AR("0627 0644 0627 0639 062F 0627 062F 0627 062A")) > 0 Then s.OnAction = "OpenSettings": n = n + 1
        If InStr(t, AR("0642 0627 0639 062F 0629 0628 064A 0627 0646 0627 062A 0627 0644 0645 0648 0638 0641 064A 0646")) > 0 Then s.OnAction = "OpenEmployeesDB": n = n + 1
    Next s

    ThisWorkbook.Worksheets("Employees_DB").Unprotect APP_PASSWORD
    AddBackButton ThisWorkbook.Worksheets("Employees_DB"), "A1"
    AddBackButton ThisWorkbook.Worksheets("Data"), "K2"
    LockData
    MsgBox n & " menu buttons wired. Back buttons added.", vbInformation
End Sub

Private Function GroupText(ByVal g As Shape) As String
    Dim i As Long
    On Error Resume Next
    For i = 1 To g.GroupItems.Count
        GroupText = GroupText & g.GroupItems(i).TextFrame2.TextRange.Text
    Next i
End Function

Private Sub AddBackButton(ByVal ws As Worksheet, ByVal anchor As String)
    Dim s As Shape
    On Error Resume Next
    ws.Shapes("btnBackMenu").Delete
    On Error GoTo 0
    Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range(anchor).Left, ws.Range(anchor).Top + 2, 140, 30)
    With s
        .Name = "btnBackMenu"
        .Adjustments(1) = 0.5
        .Fill.ForeColor.RGB = RGB(21, 96, 128)
        .Line.Visible = msoFalse
        With .TextFrame2
            .TextRange.Text = AR("0627 0644 0642 0627 0626 0645 0629 0020 0627 0644 0631 0626 064A 0633 064A 0629")
            .TextRange.Font.Size = 12
            .TextRange.Font.Bold = msoTrue
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .VerticalAnchor = msoAnchorMiddle
        End With
        .OnAction = "GoHome"
        .Placement = xlFreeFloating
    End With
End Sub
