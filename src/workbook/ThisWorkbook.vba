' ThisWorkbook module: re-applies protection and opens the main menu on startup
Option Explicit

Private Sub Workbook_Open()
    ' UserInterfaceOnly protection is not saved with the file,
    ' so it is re-applied every time the workbook opens.
    On Error Resume Next
    LockData
    ThisWorkbook.Worksheets("Dashboard").Protect APP_PASSWORD, UserInterfaceOnly:=True
    ThisWorkbook.Worksheets("Sheet1").Activate
End Sub
