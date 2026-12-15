Attribute VB_Name = "modDashboard"
Option Explicit
' =====================================================================
' modDashboard (v2.1) - modern dark dashboard.
' Builds two sheets:
'   Dashboard : the visual page (cards, charts, year filter)
'   DashCalc  : hidden helper sheet with live formulas on the tables
' Numbers update automatically after every add / edit / delete.
' Arabic text is stored as Unicode code points (the VBA editor can't
' store Arabic), decoded by AR().
' =====================================================================

Private Const DASH As String = "Dashboard"
Private Const CALC As String = "DashCalc"

' palette
Private BG As Long, CCARD As Long, CCARD2 As Long, CTXT As Long, MUTED As Long
Private TEAL As Long, GOLD As Long, CORAL As Long, BLUE As Long, GRID As Long

Private Sub InitPalette()
    BG = RGB(13, 27, 42)        ' page
    CCARD = RGB(22, 38, 59)      ' cards
    CCARD2 = RGB(30, 52, 80)     ' header
    CTXT = RGB(240, 244, 248)
    MUTED = RGB(140, 160, 185)
    TEAL = RGB(46, 196, 182)
    GOLD = RGB(255, 191, 70)
    CORAL = RGB(255, 107, 107)
    BLUE = RGB(77, 150, 255)
    GRID = RGB(45, 66, 94)
End Sub

' Decode "0627 0644 ..." into a Unicode string
Public Function AR(ByVal hexList As String) As String
    Dim p As Variant, s As String
    For Each p In Split(hexList, " ")
        If p <> "" Then s = s & ChrW(CLng("&H" & p))
    Next p
    AR = s
End Function

Public Sub ShowDashboard()
    With ThisWorkbook.Worksheets(DASH)
        .Activate
        .Calculate
    End With
    ActiveWindow.Zoom = 85
    ActiveWindow.ScrollRow = 1: ActiveWindow.ScrollColumn = 1
End Sub

Public Sub GoHome()
    ThisWorkbook.Worksheets("Sheet1").Activate
End Sub

' ---------------------------------------------------------------------
Public Sub BuildDashboard()
    Dim ws As Worksheet, yr As Range
    InitPalette
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(DASH).Delete
    ThisWorkbook.Worksheets(CALC).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
    ws.Name = DASH
    ws.DisplayRightToLeft = False
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ws.Cells.Interior.Color = BG
    ws.Cells.Font.Color = CTXT
    ws.Columns.ColumnWidth = 3
    ws.Rows.RowHeight = 15
    ws.Tab.Color = TEAL

    ' ---- year selector (a real cell, so formulas can use it) ----
    Set yr = ws.Range("C3:G4")
    yr.Merge
    yr.Value = Year(Date)
    With yr
        .Interior.Color = TEAL
        .Font.Color = RGB(13, 27, 42): .Font.Bold = True: .Font.Size = 16: .Font.Name = "Segoe UI"
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Locked = False
        .Validation.Delete
        .Validation.Add Type:=xlValidateList, Formula1:=YearList()
    End With
    ThisWorkbook.Names.Add Name:="DashYear", RefersTo:="=" & DASH & "!$C$3"

    BuildCalcSheet

    ' ---- layout ----
    Dim L As Double, R As Double, W As Double, gap As Double, y As Double
    L = yr.Left: R = L + 1000: W = R - L: gap = 14

    ' header
    Dim hx As Double
    hx = yr.Left + yr.Width + 12
    Card ws, hx, yr.Top - 14, R - hx, 60, CCARD2, "hdr"
    Txt ws, hx + 150, yr.Top - 10, R - hx - 165, 30, AR("0644 0648 062D 0629 0020 0645 062A 0627 0628 0639 0629 0020 0634 0624 0648 0646 0020 0627 0644 0645 0648 0638 0641 064A 0646"), 20, CTXT, True, msoAlignRight
    Txt ws, hx + 150, yr.Top + 18, R - hx - 165, 20, AR("0645 0624 0634 0631 0627 062A 0020 0627 0644 0645 0648 0638 0641 064A 0646 0020 0648 0627 0644 0645 062E 0627 0644 0641 0627 062A 0020 0648 0627 0644 0625 062C 0627 0632 0627 062A 0020 062D 0633 0628 0020 0627 0644 0633 0646 0629"), 10, MUTED, False, msoAlignRight
    Txt ws, L, yr.Top - 22, yr.Width, 16, AR("0627 0644 0633 0646 0629"), 9, MUTED, False, msoAlignCenter
    Btn ws, hx + 14, yr.Top + 2, 120, 26, AR("0627 0644 0642 0627 0626 0645 0629 0020 0627 0644 0631 0626 064A 0633 064A 0629"), "GoHome"

    ' KPI cards (right to left)
    Dim cw As Double, ky As Double
    cw = (W - 3 * gap) / 4: ky = yr.Top + 62
    Kpi ws, R - cw, ky, cw, AR("0625 062C 0645 0627 0644 064A 0020 0627 0644 0645 0648 0638 0641 064A 0646"), CALC & "!$B$2", CALC & "!$C$2", TEAL
    Kpi ws, R - 2 * cw - gap, ky, cw, AR("0627 0644 0645 0648 0638 0641 0648 0646 0020 0627 0644 0646 0634 0637 0648 0646"), CALC & "!$B$3", CALC & "!$C$3", BLUE
    Kpi ws, R - 3 * cw - 2 * gap, ky, cw, AR("0627 0644 0645 062E 0627 0644 0641 0627 062A"), CALC & "!$B$4", CALC & "!$C$4", CORAL
    Kpi ws, L, ky, cw, AR("0623 064A 0627 0645 0020 0627 0644 0625 062C 0627 0632 0627 062A 0020 0627 0644 0645 0639 062A 0645 062F 0629"), CALC & "!$B$5", CALC & "!$C$5", GOLD

    ' chart row 1
    Dim c1 As Double, ch As Double
    y = ky + 100 + gap: ch = 250: c1 = W * 0.6
    ChartCard ws, L, y, c1, ch, AR("0623 064A 0627 0645 0020 0627 0644 0625 062C 0627 0632 0627 062A 0020 0627 0644 0645 0639 062A 0645 062F 0629 0020 062D 0633 0628 0020 0627 0644 0634 0647 0631"), "months"
    ChartCard ws, L + c1 + gap, y, W - c1 - gap, ch, AR("062D 0627 0644 0629 0020 0627 0644 0645 0648 0638 0641 064A 0646"), "status"
    ' chart row 2
    y = y + ch + gap
    ChartCard ws, L, y, c1, ch, AR("0627 0644 0645 062E 0627 0644 0641 0627 062A 0020 062D 0633 0628 0020 0627 0644 0646 0648 0639"), "viol"
    ChartCard ws, L + c1 + gap, y, W - c1 - gap, ch, AR("0637 0644 0628 0627 062A 0020 0627 0644 0625 062C 0627 0632 0627 062A 0020 062D 0633 0628 0020 0627 0644 062D 0627 0644 0629"), "lstat"

    Txt ws, L, y + ch + 6, W, 16, AR("062A 062A 062D 062F 0651 062B 0020 0627 0644 0623 0631 0642 0627 0645 0020 062A 0644 0642 0627 0626 064A 064B 0627 0020 0645 0639 0020 0643 0644 0020 0625 0636 0627 0641 0629 0020 0623 0648 0020 062A 0639 062F 064A 0644 0020 0623 0648 0020 062D 0630 0641"), 9, MUTED, False, msoAlignRight

    ws.Protect APP_PASSWORD, UserInterfaceOnly:=True, DrawingObjects:=True
    Application.ScreenUpdating = True
    ShowDashboard
End Sub

Private Function YearList() As String
    Dim y As Long, s As String
    For y = Year(Date) - 4 To Year(Date) + 1
        s = s & IIf(s = "", "", ",") & y
    Next y
    YearList = s
End Function

' ---------------------------------------------------------------------
' DashCalc: every number the dashboard shows
Private Sub BuildCalcSheet()
    Dim c As Worksheet, i As Long, items As Variant, r As Long
    Set c = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    c.Name = CALC

    c.Range("A1").Value = "Year":            c.Range("B1").Formula = "=DashYear"
    ' KPI values (B) and footnotes (C)
    c.Range("A2").Value = "Employees":       c.Range("B2").Formula = "=COUNTA(Tbl_Main[EmpID])"
    c.Range("A3").Value = "Active":          c.Range("B3").Formula = "=COUNTIFS(Tbl_Main[EmpStatus],""Active"")"
    c.Range("A4").Value = "Violations":      c.Range("B4").Formula = "=COUNTIFS(" & InYear("Tbl_Violations[ViolationDate]") & ")"
    c.Range("A5").Value = "Leave days":      c.Range("B5").Formula = "=SUMIFS(Tbl_Leaves[DailyCount],Tbl_Leaves[LeaveStatus],""Approved""," & InYear("Tbl_Leaves[LeaveDate]") & ")"
    c.Range("A6").Value = "Signed":          c.Range("B6").Formula = "=COUNTIFS(Tbl_Violations[IsSigned],TRUE," & InYear("Tbl_Violations[ViolationDate]") & ")"
    c.Range("A7").Value = "Leave requests":  c.Range("B7").Formula = "=COUNTIFS(" & InYear("Tbl_Leaves[LeaveDate]") & ")"

    c.Range("C2").Formula = "=""" & AR("0646 0634 0637 0020") & """&B3&""" & AR("0020 0020 0020 007C 0020 0020 0020 063A 064A 0631 0020 0646 0634 0637 0020") & """&(B2-B3)"
    c.Range("C3").Formula = "=""" & AR("0646 0633 0628 0629 0020 0627 0644 0646 0634 0637 064A 0646 0020") & """&TEXT(B3/MAX(B2,1),""0%"")"
    c.Range("C4").Formula = "=""" & AR("0645 0648 0642 0651 0639 0629 0020 0645 0646 0020 0627 0644 0645 0648 0638 0641 0020") & """&TEXT(B6/MAX(B4,1),""0%"")"
    c.Range("C5").Formula = "=""" & AR("0639 062F 062F 0020 0637 0644 0628 0627 062A 0020 0627 0644 0625 062C 0627 0632 0629 0020") & """&B7"

    ' months (E:F)
    Dim m As Variant
    m = Array(AR("064A 0646 0627 064A 0631"), AR("0641 0628 0631 0627 064A 0631"), AR("0645 0627 0631 0633"), AR("0623 0628 0631 064A 0644"), AR("0645 0627 064A 0648"), AR("064A 0648 0646 064A 0648"), AR("064A 0648 0644 064A 0648"), AR("0623 063A 0633 0637 0633"), AR("0633 0628 062A 0645 0628 0631"), AR("0623 0643 062A 0648 0628 0631"), AR("0646 0648 0641 0645 0628 0631"), AR("062F 064A 0633 0645 0628 0631"))
    c.Range("E1:F1").Value = Array("Month", "Days")
    For i = 1 To 12
        c.Cells(i + 1, 5).Value = m(i - 1)
        c.Cells(i + 1, 6).Formula = "=SUMIFS(Tbl_Leaves[DailyCount],Tbl_Leaves[LeaveStatus],""Approved""," & _
            "Tbl_Leaves[LeaveDate],"">=""&DATE(DashYear," & i & ",1),Tbl_Leaves[LeaveDate],""<""&DATE(DashYear," & i + 1 & ",1))"
    Next i

    ' employee status (H:I)
    c.Range("H1:I1").Value = Array("Status", "Count")
    c.Range("H2").Value = AR("0646 0634 0637"):   c.Range("I2").Formula = "=COUNTIFS(Tbl_Main[EmpStatus],""Active"")"
    c.Range("H3").Value = AR("063A 064A 0631 0020 0646 0634 0637"): c.Range("I3").Formula = "=COUNTIFS(Tbl_Main[EmpStatus],""Inactive"")"
    c.Range("H4").Value = AR("0645 0646 062A 0647 064A 0020 0627 0644 062E 062F 0645 0629"):     c.Range("I4").Formula = "=COUNTIFS(Tbl_Main[EmpStatus],""Terminated"")"

    ' violations by type (K:M)  K = raw type, L = label, M = count
    c.Range("K1:M1").Value = Array("Type", "Label", "Count")
    items = DataList("G")
    For i = 0 To UBound(items)
        r = i + 2
        c.Cells(r, 11).Value = items(i)
        c.Cells(r, 12).Value = VLabel(CStr(items(i)))
        c.Cells(r, 13).Formula = "=COUNTIFS(Tbl_Violations[ViolationType],K" & r & "," & InYear("Tbl_Violations[ViolationDate]") & ")"
    Next i
    ThisWorkbook.Names.Add Name:="ViolLast", RefersTo:="=" & CALC & "!$M$" & (UBound(items) + 2)

    ' leave requests by status (O:P)
    c.Range("O1:P1").Value = Array("Status", "Count")
    c.Range("O2").Value = AR("0645 0639 062A 0645 062F 0629"): c.Range("P2").Formula = "=COUNTIFS(Tbl_Leaves[LeaveStatus],""Approved""," & InYear("Tbl_Leaves[LeaveDate]") & ")"
    c.Range("O3").Value = AR("0645 0631 0641 0648 0636 0629"):  c.Range("P3").Formula = "=COUNTIFS(Tbl_Leaves[LeaveStatus],""Rejected""," & InYear("Tbl_Leaves[LeaveDate]") & ")"
    c.Range("O4").Value = AR("0642 064A 062F 0020 0627 0644 0645 0631 0627 062C 0639 0629"): c.Range("P4").Formula = "=COUNTIFS(Tbl_Leaves[LeaveStatus],""Pending""," & InYear("Tbl_Leaves[LeaveDate]") & ")"

    ' centre labels for doughnuts
    c.Range("R1").Formula = "=B2&CHAR(10)&""" & AR("0645 0648 0638 0641") & """"
    c.Range("R2").Formula = "=B7&CHAR(10)&""" & AR("0637 0644 0628") & """"

    c.Visible = xlSheetHidden
End Sub

Private Function InYear(ByVal dateCol As String) As String
    InYear = dateCol & ","">=""&DATE(DashYear,1,1)," & dateCol & ",""<""&DATE(DashYear+1,1,1)"
End Function

Private Function DataList(ByVal colLetter As String) As Variant
    Dim d As Worksheet, i As Long, out() As String, n As Long
    Set d = ThisWorkbook.Worksheets("Data")
    ReDim out(0 To 0)
    For i = 3 To 52
        If Trim(CStr(d.Range(colLetter & i).Value)) <> "" Then
            ReDim Preserve out(0 To n)
            out(n) = d.Range(colLetter & i).Value
            n = n + 1
        End If
    Next i
    DataList = out
End Function

Private Function VLabel(ByVal t As String) As String
    VLabel = t
    Select Case LCase(Trim(t))
        Case "late attendance": VLabel = AR("062A 0623 062E 064A 0631")
        Case "absence without notice": VLabel = AR("063A 064A 0627 0628 0020 0628 062F 0648 0646 0020 0625 0630 0646")
        Case "misconduct": VLabel = AR("0633 0648 0621 0020 0633 0644 0648 0643")
        Case "policy violation": VLabel = AR("0645 062E 0627 0644 0641 0629 0020 0633 064A 0627 0633 0629")
        Case "safety violation": VLabel = AR("0645 062E 0627 0644 0641 0629 0020 0633 0644 0627 0645 0629")
        Case "unauthorized leave": VLabel = AR("0645 063A 0627 062F 0631 0629 0020 0628 062F 0648 0646 0020 0625 0630 0646")
        Case "written warning": VLabel = AR("0625 0646 0630 0627 0631 0020 0643 062A 0627 0628 064A")
        Case "final warning": VLabel = AR("0625 0646 0630 0627 0631 0020 0646 0647 0627 0626 064A")
    End Select
End Function

' ---------------------------------------------------------------------
' drawing helpers
Private Function Card(ByVal ws As Worksheet, ByVal x As Double, ByVal y As Double, _
                      ByVal w As Double, ByVal h As Double, ByVal col As Long, ByVal nm As String) As Shape
    Dim s As Shape
    Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
    With s
        .Name = "card_" & nm
        .Adjustments(1) = 0.08
        .Fill.ForeColor.RGB = col
        .Line.Visible = msoFalse
        .Shadow.Visible = msoTrue
        .Shadow.ForeColor.RGB = RGB(0, 0, 0)
        .Shadow.Transparency = 0.6
        .Shadow.Blur = 12
        .Shadow.OffsetX = 0: .Shadow.OffsetY = 3
        .Placement = xlFreeFloating
    End With
    Set Card = s
End Function

Private Function Txt(ByVal ws As Worksheet, ByVal x As Double, ByVal y As Double, ByVal w As Double, _
                     ByVal h As Double, ByVal t As String, ByVal sz As Single, ByVal col As Long, _
                     ByVal bold As Boolean, ByVal align As MsoParagraphAlignment) As Shape
    Dim s As Shape
    Set s = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, w, h)
    With s
        .Fill.Visible = msoFalse
        .Line.Visible = msoFalse
        With .TextFrame2
            .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
            .WordWrap = msoTrue
            .TextRange.Text = t
            .TextRange.Font.Size = sz
            .TextRange.Font.Name = "Segoe UI"
            .TextRange.Font.Bold = IIf(bold, msoTrue, msoFalse)
            .TextRange.Font.Fill.ForeColor.RGB = col
            .TextRange.ParagraphFormat.Alignment = align
            .TextRange.ParagraphFormat.TextDirection = msoTextDirectionRightToLeft
        End With
        .Placement = xlFreeFloating
    End With
    Set Txt = s
End Function

Private Sub LinkTxt(ByVal s As Shape, ByVal ref As String, ByVal sz As Single, _
                    ByVal col As Long, ByVal bold As Boolean, ByVal align As MsoParagraphAlignment)
    ' linking text to a cell resets its format, so format again afterwards
    s.DrawingObject.Formula = "=" & ref
    With s.TextFrame2.TextRange
        .Font.Name = "Segoe UI"
        .Font.Size = sz
        .Font.Bold = IIf(bold, msoTrue, msoFalse)
        .Font.Fill.ForeColor.RGB = col
        .ParagraphFormat.Alignment = align
        .ParagraphFormat.TextDirection = msoTextDirectionRightToLeft
    End With
End Sub

Private Sub Btn(ByVal ws As Worksheet, ByVal x As Double, ByVal y As Double, ByVal w As Double, _
                ByVal h As Double, ByVal t As String, ByVal macro As String)
    Dim s As Shape
    Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
    With s
        .Adjustments(1) = 0.5
        .Fill.Visible = msoFalse
        .Line.ForeColor.RGB = TEAL: .Line.Weight = 1.25
        With .TextFrame2
            .TextRange.Text = t
            .TextRange.Font.Size = 10: .TextRange.Font.Name = "Segoe UI"
            .TextRange.Font.Fill.ForeColor.RGB = TEAL
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .VerticalAnchor = msoAnchorMiddle
        End With
        .OnAction = macro
        .Placement = xlFreeFloating
    End With
End Sub

Private Sub Kpi(ByVal ws As Worksheet, ByVal x As Double, ByVal y As Double, ByVal w As Double, _
                ByVal caption As String, ByVal valRef As String, ByVal noteRef As String, ByVal accent As Long)
    Dim s As Shape
    Card ws, x, y, w, 100, CCARD, "kpi" & ws.Shapes.Count
    ' accent strip on the right edge
    Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, x + w - 6, y + 16, 4, 68)
    s.Fill.ForeColor.RGB = accent: s.Line.Visible = msoFalse: s.Adjustments(1) = 0.5
    ' accent dot (left)
    Set s = ws.Shapes.AddShape(msoShapeOval, x + 18, y + 18, 34, 34)
    s.Fill.ForeColor.RGB = accent: s.Fill.Transparency = 0.75: s.Line.Visible = msoFalse
    Set s = ws.Shapes.AddShape(msoShapeOval, x + 29, y + 29, 12, 12)
    s.Fill.ForeColor.RGB = accent: s.Line.Visible = msoFalse

    Txt ws, x + 60, y + 14, w - 80, 18, caption, 11, MUTED, False, msoAlignRight
    Set s = Txt(ws, x + 60, y + 34, w - 80, 36, "", 26, CTXT, True, msoAlignRight)
    LinkTxt s, valRef, 28, CTXT, True, msoAlignRight
    Set s = Txt(ws, x + 14, y + 74, w - 34, 16, "", 9, accent, False, msoAlignRight)
    LinkTxt s, noteRef, 9.5, accent, False, msoAlignRight
End Sub

Private Sub ChartCard(ByVal ws As Worksheet, ByVal x As Double, ByVal y As Double, ByVal w As Double, _
                      ByVal h As Double, ByVal title As String, ByVal kind As String)
    Dim co As ChartObject, c As Worksheet, s As Shape
    Set c = ThisWorkbook.Worksheets(CALC)
    Card ws, x, y, w, h, CCARD, kind
    Txt ws, x + 16, y + 12, w - 32, 20, title, 12, CTXT, True, msoAlignRight

    Set co = ws.ChartObjects.Add(x + 8, y + 38, w - 16, h - 46)
    co.Placement = xlFreeFloating
    With co.Chart
        Select Case kind
        Case "months"
            .ChartType = xlColumnClustered
            .SetSourceData c.Range("E1:F13")
            Gradient .SeriesCollection(1), TEAL, RGB(20, 110, 130), msoGradientHorizontal
            .ChartGroups(1).GapWidth = 55
            AddLabels .SeriesCollection(1), CTXT
            .HasLegend = False
            .Axes(xlValue).HasMajorGridlines = False
            .Axes(xlValue).Delete
        Case "viol"
            .ChartType = xlBarClustered
            .SetSourceData c.Range("L1", c.Range("ViolLast"))
            Gradient .SeriesCollection(1), CORAL, RGB(150, 60, 90), msoGradientVertical
            .ChartGroups(1).GapWidth = 45
            AddLabels .SeriesCollection(1), CTXT
            .HasLegend = False
            .Axes(xlValue).HasMajorGridlines = False
            .Axes(xlValue).Delete
            .Axes(xlCategory).ReversePlotOrder = True
        Case "status"
            .ChartType = xlDoughnut
            .SetSourceData c.Range("H1:I4")
            Slices .SeriesCollection(1), Array(TEAL, GOLD, CORAL)
            .ChartGroups(1).DoughnutHoleSize = 68
            SetLegend co.Chart
        Case "lstat"
            .ChartType = xlDoughnut
            .SetSourceData c.Range("O1:P4")
            Slices .SeriesCollection(1), Array(TEAL, CORAL, GOLD)
            .ChartGroups(1).DoughnutHoleSize = 68
            SetLegend co.Chart
        End Select
        .HasTitle = False
        .ChartArea.Format.Fill.Visible = msoFalse
        .ChartArea.Format.Line.Visible = msoFalse
        .PlotArea.Format.Fill.Visible = msoFalse
        .ChartArea.Font.Name = "Segoe UI"
        .ChartArea.Font.Color = MUTED
        .ChartArea.Font.Size = 9
        If kind = "months" Or kind = "viol" Then
            With .Axes(xlCategory)
                .Format.Line.ForeColor.RGB = GRID
                .MajorTickMark = xlNone
                .TickLabels.Font.Color = MUTED
            End With
        End If
    End With

    ' centre label for doughnuts
    If kind = "status" Or kind = "lstat" Then
        Set s = Txt(ws, x + 8 + (w - 16) / 2 - 50, y + 38 + (h - 46 - 30) / 2 - 22, 100, 44, "", 18, CTXT, True, msoAlignCenter)
        LinkTxt s, CALC & IIf(kind = "status", "!$R$1", "!$R$2"), 16, CTXT, True, msoAlignCenter
    End If
End Sub

Private Sub AddLabels(ByVal sr As Series, ByVal col As Long)
    sr.HasDataLabels = True
    With sr.DataLabels
        .Font.Color = col
        .Font.Size = 9
        .Font.Bold = True
        .NumberFormat = "0;;;"
    End With
End Sub

Private Sub Gradient(ByVal sr As Series, ByVal c1 As Long, ByVal c2 As Long, ByVal style As MsoGradientStyle)
    With sr.Format.Fill
        .Visible = msoTrue
        .TwoColorGradient style, 1
        .ForeColor.RGB = c1
        .BackColor.RGB = c2
    End With
End Sub

Private Sub Slices(ByVal sr As Series, ByVal cols As Variant)
    Dim i As Long
    For i = 1 To sr.Points.Count
        sr.Points(i).Format.Fill.ForeColor.RGB = cols((i - 1) Mod (UBound(cols) + 1))
        sr.Points(i).Format.Line.ForeColor.RGB = CCARD
        sr.Points(i).Format.Line.Weight = 2
    Next i
End Sub

Private Sub SetLegend(ByVal ch As Chart)
    ch.HasLegend = True
    ch.Legend.Position = xlLegendPositionBottom
    ch.Legend.Font.Color = MUTED
    ch.Legend.Font.Size = 9
End Sub

' Adds a "Dashboard" pill button to the start sheet header (run once)
Public Sub AddMenuButton()
    Dim s As Shape
    On Error Resume Next
    ThisWorkbook.Worksheets("Sheet1").Shapes("btnDashboard").Delete
    On Error GoTo 0
    Set s = ThisWorkbook.Worksheets("Sheet1").Shapes.AddShape(msoShapeRoundedRectangle, 853, 20, 150, 38)
    With s
        .Name = "btnDashboard"
        .Adjustments(1) = 0.5
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Line.Visible = msoFalse
        With .TextFrame2
            .TextRange.Text = AR("0644 0648 062D 0629 0020 0627 0644 062A 062D 0643 0645")
            .TextRange.Font.Size = 16
            .TextRange.Font.Bold = msoTrue
            .TextRange.Font.Fill.ForeColor.RGB = RGB(21, 96, 128)
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .VerticalAnchor = msoAnchorMiddle
        End With
        .OnAction = "ShowDashboard"
    End With
End Sub
