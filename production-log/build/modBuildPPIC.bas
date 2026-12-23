Attribute VB_Name = "modBuildPPIC"
' Build step only (not shipped): lays out PPIC.xlsm (Dashboard, SPK, Search, Monthly) and creates the New SPK form.
Option Explicit

Public Sub BuildPPIC(ByVal codeDir As String)
    Dim wb As Workbook
    Set wb = ThisWorkbook
    Application.ScreenUpdating = False
    Do While wb.Worksheets.Count < 7: wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count): Loop
    wb.Worksheets(6).Name = "Lists"
    BuildDashboard wb.Worksheets(1)
    BuildSpk wb.Worksheets(2)
    BuildSearch wb.Worksheets(3)
    BuildMonthlySheet wb.Worksheets(4)
    BuildTutorial wb.Worksheets(5)
    BuildSpkForm wb.Worksheets(7)
    RefreshLists                               ' named lists, so the dropdowns below have something to point at
    AddDropdowns
    wb.Worksheets("Lists").Visible = xlSheetHidden
    wb.Worksheets("SPK form").Visible = xlSheetHidden
    BuildSpkDialog codeDir
    SetCode wb.VBProject.VBComponents(wb.CodeName), codeDir & "\ThisWorkbook.vb"
    wb.Worksheets("Dashboard").Activate
    wb.Worksheets("Dashboard").Range("A1").Select
    Application.ScreenUpdating = True
End Sub

Private Sub BuildDashboard(ByVal ws As Worksheet)
    PrepSheet ws, "Dashboard", Array(11, 14, 22, 11, 10, 11, 13, 12, 26, 7), C_ACCENT
    ActiveWindow.Zoom = 85
    Title ws.Range("B2"), "Production today"
    Muted ws.Range("B3"), "Date"
    InputCell ws.Range("C3")
    ws.Range("C3").NumberFormat = "d mmm yyyy"
    ws.Range("C3").Value = Date
    AddButton ws, "btnPause", "Pause", ws.Range("I2").Left + 40, ws.Range("B2").Top + 2, 80, 26, "ToggleAuto", False
    AddButton ws, "btnRefresh", "Refresh", ws.Range("I2").Left + 128, ws.Range("B2").Top + 2, 80, 26, "RefreshNow", False
    Kpi ws.Range("B5"), "Good", "#,##0", K_GREEN
    Kpi ws.Range("D5"), "Reject", "0.0%", K_RED
    Kpi ws.Range("F5"), "Downtime (min)", "#,##0", K_AMBER
    Kpi ws.Range("H5"), "Entries", "#,##0", C_ACCENT
    Kpi ws.Range("J5"), "Open SPK", "#,##0", K_PURPLE
    Section ws.Range("B8"), "By line", 9
    HeaderRow ws.Range("B9"), Array("Line", "SPK", "Product", "Good", "Reject %", "Downtime", "SPK done", "Last entry", "Status"), Array(4, 5, 6, 7, 8)
    DataRows ws.Range("B10:J13")
    ws.Range("E10:E13,G10:G13").NumberFormat = "#,##0"
    ws.Range("F10:F13").NumberFormat = "0.0%"
    ws.Range("H10:H13").NumberFormat = "0%"
    ws.Range("I10:I13").NumberFormat = "hh:mm"
    ws.Range("I10:I13").HorizontalAlignment = xlRight
    DataBar ws.Range("E10:E13")
    DataBar ws.Range("H10:H13")
    Indent ws.Range("J9:J13")
    Section ws.Range("B16"), "Latest entries", 10
    HeaderRow ws.Range("B17"), Array("Time", "Line", "Product", "Good", "Reject", "Downtime", "SPK", "Operator", "Reason", ""), Array(4, 5, 6)
    DataRows ws.Range("B18:K32")
    ws.Range("B18").Select
    With ws.Range("B18:K32").FormatConditions.Add(Type:=xlExpression, Formula1:="=$K18=""NEW""")
        .Interior.Color = C_NEW
        .Font.Bold = True
        .StopIfTrue = True
        .SetFirstPriority
    End With
    Indent ws.Range("H17:H32")
    ws.Range("B18:B32").NumberFormat = "hh:mm"
    ws.Range("B18:B32").HorizontalAlignment = xlLeft
    ws.Range("E18:G32").NumberFormat = "#,##0"
    ws.Range("K18:K32").Font.Color = C_ACCENT
    ws.Range("K18:K32").Font.Size = 9
    PrintSetup ws
End Sub

Private Sub BuildSpk(ByVal ws As Worksheet)
    PrepSheet ws, "SPK", Array(15, 13, 8, 22, 10, 10, 10, 11, 12, 9, 24), C_TEAL
    Title ws.Range("B2"), "Work orders (SPK)"
    Muted ws.Range("B3"), "Show"
    InputCell ws.Range("C3")
    ws.Range("C3").Value = "Open"
    AddButton ws, "btnNewSpk", "New SPK", ws.Range("E2").Left, ws.Range("B2").Top + 2, 100, 28, "NewSpk", True
    AddButton ws, "btnPrintSpk", "Print SPK", ws.Range("E2").Left + 110, ws.Range("B2").Top + 2, 100, 28, "PrintSpk", False
    AddButton ws, "btnCloseSpk", "Close SPK", ws.Range("E2").Left + 220, ws.Range("B2").Top + 2, 100, 28, "CloseSpk", False
    HeaderRow ws.Range("B5"), Array("SPK", "Issued", "Line", "Product", "Target", "Done", "Left", "Progress", "Due", "Status", "Note"), Array(5, 6, 7, 8)
    DataRows ws.Range("B6:L400")
    ws.Range("C6:C400").NumberFormat = "d mmm hh:mm"
    ws.Range("C6:C400").HorizontalAlignment = xlLeft
    ws.Range("F6:H400").NumberFormat = "#,##0"
    ws.Range("I6:I400").NumberFormat = "0%"
    ws.Range("J6:J400").NumberFormat = "d mmm yyyy"
    ws.Range("J6:J400").HorizontalAlignment = xlLeft
    DataBar ws.Range("I6:I400")
    Indent ws.Range("J5:J400")
    ws.Activate
    ws.Range("A6").Select
    ActiveWindow.FreezePanes = True
    PrintSetup ws
    ws.PageSetup.PrintTitleRows = "$5:$5"
End Sub

Private Sub BuildSearch(ByVal ws As Worksheet)
    Dim c As Variant
    PrepSheet ws, "Search", Array(12, 11, 8, 9, 12, 14, 20, 10, 10, 15, 11, 17, 26), C_TEAL
    Title ws.Range("B2"), "Search"
    For Each c In Array(Array("B", "From"), Array("C", "To"), Array("D", "Shift"), Array("E", "Line"), Array("F", "Operator"), _
                        Array("G", "SPK"), Array("H", "Product"), Array("K", "Reason"))
        ws.Range(c(0) & "4").Value = c(1)
        ws.Range(c(0) & "4").Font.Bold = True
        ws.Range(c(0) & "4").Font.Color = C_NAVY
        InputCell ws.Range(c(0) & "5")
        ws.Range(c(0) & "5").Value = "All"
    Next c
    ws.Range("B5:C5").NumberFormat = "d mmm yy"
    ws.Range("B5").Value = DateSerial(Year(Date), Month(Date), 1)
    ws.Range("C5").Value = Date
    ws.Range("D5:H5,K5").NumberFormat = "@"
    ws.Rows(7).RowHeight = 32
    AddButton ws, "btnSearch", "Search", ws.Range("B7").Left, ws.Range("B7").Top + 2, 100, 28, "RunSearch", True
    AddButton ws, "btnClear", "Clear", ws.Range("B7").Left + 110, ws.Range("B7").Top + 2, 80, 28, "ClearSearch", False
    AddButton ws, "btnPdf", "Export PDF", ws.Range("B7").Left + 200, ws.Range("B7").Top + 2, 100, 28, "ExportSearchPdf", False
    AddButton ws, "btnXlsx", "Export Excel", ws.Range("B7").Left + 310, ws.Range("B7").Top + 2, 110, 28, "ExportSearchExcel", False
    ws.Range("B9").Font.Bold = True
    HeaderRow ws.Range("B11"), Array("Date", "Time", "Shift", "Line", "Operator", "SPK", "Product", "Good", "Reject", "Reject reason", _
                                     "Downtime", "Downtime reason", "Note"), Array(8, 9, 11)
    DataRows ws.Range("B12:N3000")
    ws.Range("B12:B3000").NumberFormat = "d mmm yyyy"
    ws.Range("B12:B3000").HorizontalAlignment = xlLeft
    ws.Range("C12:C3000").NumberFormat = "hh:mm"
    ws.Range("C12:C3000").HorizontalAlignment = xlLeft
    ws.Range("D12:D3000").HorizontalAlignment = xlLeft
    ws.Range("I12:J3000,L12:L3000").NumberFormat = "#,##0"
    Indent ws.Range("K11:K3000")
    Indent ws.Range("M11:M3000")
    PrintSetup ws
End Sub

Private Sub BuildMonthlySheet(ByVal ws As Worksheet)
    Dim co As ChartObject, s As Series
    PrepSheet ws, "Monthly", Array(22, 11, 11, 10, 14, 10, 10, 20, 10), C_ACCENT
    Title ws.Range("B2"), "Monthly recap"
    Muted ws.Range("B3"), "Month"
    InputCell ws.Range("C3")
    ws.Range("C3").NumberFormat = "@"
    ws.Range("C3").Value = Format(Date, "yyyy-mm")
    ws.Range("B4").Font.Color = C_MUTED
    AddButton ws, "btnBuild", "Build", ws.Range("E2").Left, ws.Range("B2").Top + 2, 90, 28, "BuildMonthly", True
    AddButton ws, "btnMonthPdf", "Export PDF", ws.Range("E2").Left + 100, ws.Range("B2").Top + 2, 100, 28, "ExportMonthlyPdf", False
    AddButton ws, "btnMail", "E-mail draft", ws.Range("E2").Left + 210, ws.Range("B2").Top + 2, 110, 28, "EmailMonthly", False
    Kpi ws.Range("B5"), "Good", "#,##0", K_GREEN
    Kpi ws.Range("D5"), "Reject", "0.0%", K_RED
    Kpi ws.Range("F5"), "Downtime (h)", "#,##0.0", K_AMBER
    Kpi ws.Range("H5"), "SPK done", "#,##0", C_ACCENT
    Kpi ws.Range("J5"), "Entries", "#,##0", K_PURPLE
    Section ws.Range("B8"), "By line", 6
    HeaderRow ws.Range("B9"), Array("Line", "Good", "Reject", "Reject %", "Downtime (min)", "SPK done"), Array(2, 3, 4, 5, 6)
    DataRows ws.Range("B10:G13")
    ws.Range("C10:D13,F10:G13").NumberFormat = "#,##0"
    ws.Range("E10:E13").NumberFormat = "0.0%"
    Section ws.Range("I8"), "Top reject reasons", 2
    HeaderRow ws.Range("I9"), Array("Reason", "Qty"), Array(2)
    DataRows ws.Range("I10:J14")
    ws.Range("J10:J14").NumberFormat = "#,##0"
    Section ws.Range("B15"), "By product", 3
    HeaderRow ws.Range("B16"), Array("Product", "Good", "Reject %"), Array(2, 3)
    DataRows ws.Range("B17:D22")
    ws.Range("C17:C22").NumberFormat = "#,##0"
    ws.Range("D17:D22").NumberFormat = "0.0%"
    Section ws.Range("I15"), "Top downtime reasons", 2
    HeaderRow ws.Range("I16"), Array("Reason", "Minutes"), Array(2)
    DataRows ws.Range("I17:J22")
    ws.Range("J17:J22").NumberFormat = "#,##0"

    ' Daily chart, fed from the hidden columns M:N.
    ws.Columns("M:N").Hidden = True
    Section ws.Range("B24"), "Good output per day", 9
    Set co = ws.ChartObjects.Add(ws.Range("B25").Left, ws.Range("B25").Top + 4, ws.Range("K1").Left - ws.Range("B1").Left, 220)
    co.Name = "chtDaily"
    With co.Chart
        .ChartType = xlColumnClustered
        .PlotVisibleOnly = False
        Set s = .SeriesCollection.NewSeries
        s.Values = ws.Range("N5:N35")
        s.XValues = ws.Range("M5:M35")
        s.Format.Fill.ForeColor.RGB = C_ACCENT
        .ChartGroups(1).GapWidth = 40
        .HasLegend = False
        .HasTitle = False
        .Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = C_LINE
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
        .Axes(xlValue).TickLabels.Font.Color = C_MUTED
        .Axes(xlCategory).TickLabels.Font.Color = C_MUTED
        .Axes(xlValue).Format.Line.Visible = msoFalse
        .ChartArea.Format.Line.Visible = msoFalse
        .ChartArea.Font.Name = "Calibri"
    End With
    PrintSetup ws
    ws.PageSetup.FitToPagesTall = 1
End Sub

Private Sub BuildTutorial(ByVal ws As Worksheet)
    Tutorial ws, Array( _
        "# Before you start", _
        "Keep this file, Operator.xlsm and ""Production data.accdb"" in one folder on the shared drive. Open with Enable Content.", _
        "Operators send their counts from Operator.xlsm. This file reads the same data file; nobody opens the .accdb itself.", _
        "# Dashboard", _
        "Shows the day in the blue Date cell: today when the file opens. It checks the data file every 10 seconds and redraws when something changed.", _
        "Pause stops the checks (for example while you read), Resume starts them again. Refresh reads the data file right now.", _
        "Status per line: High reject above 3%, SPK late after its due date, No entry 2 h+ when a line has gone quiet. Rows sent in the last 5 minutes are marked NEW.", _
        "# SPK", _
        "New SPK: pick the line and product, type the target and due date. The number is given for you and operators on that line can pick it straight away.", _
        "Select a row and press Print SPK for a PDF to hand to the line, or Close SPK to stop it early. An SPK turns Done by itself when its target is reached.", _
        "Show (blue cell) switches between Open, Done, Closed and All.", _
        "# Search", _
        "Fill the blue cells (All means no filter) and press Search. Reason finds both reject and downtime reasons.", _
        "Export PDF and Export Excel save the result in the Exports folder next to this file.", _
        "# Monthly", _
        "Pick the month in the blue cell; the recap builds itself. Export PDF saves it; E-mail draft opens Outlook with the PDF attached and does not send anything.", _
        "# Corrections", _
        "Operators can cancel their own last entry within 5 minutes. Older corrections: open the data file in Access, or ask whoever looks after it.")
End Sub

Private Sub BuildSpkForm(ByVal ws As Worksheet)
    Dim labels As Variant, i As Long
    PrepSheet ws, "SPK form", Array(18, 16, 14, 12, 12, 12, 14), , False
    ws.Range("B2").Value = "WORK ORDER (SPK)"
    ws.Range("B2").Font.Size = 18
    ws.Range("B2").Font.Bold = True
    Muted ws.Range("B3"), "Sample factory  ·  made-up data"
    labels = Array("SPK no.", "Issued", "Line", "Product", "Target", "Due date", "Notes")
    For i = 0 To UBound(labels)
        ws.Cells(5 + i, 2).Value = labels(i)
        ws.Cells(5 + i, 2).Font.Bold = True
        ws.Rows(5 + i).RowHeight = 22
    Next i
    With ws.Range("B5:H11").Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous: .Color = C_LINE
    End With
    With ws.Range("B5:H11").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous: .Color = C_LINE
    End With
    ws.Range("C5").Font.Size = 14
    ws.Range("C5").Font.Bold = True
    ws.Range("C6").NumberFormat = "d mmm yyyy hh:mm"
    ws.Range("C10").NumberFormat = "d mmm yyyy"
    ws.Range("C5:C11").HorizontalAlignment = xlLeft
    ws.Range("B14").Value = "Issued by (PPIC)"
    ws.Range("F14").Value = "Received by (production)"
    ws.Rows(15).RowHeight = 40
    ws.Range("B16:D16").Borders(xlEdgeTop).Color = C_TEXT
    ws.Range("F16:H16").Borders(xlEdgeTop).Color = C_TEXT
    Muted ws.Range("B16"), "Name and date"
    Muted ws.Range("F16"), "Name and date"
    Section ws.Range("B19"), "Shift reports"
    HeaderRow ws.Range("B20"), Array("Date", "Shift", "Operator", "Good", "Reject", "Downtime", "Sign"), Array(4, 5, 6)
    With ws.Range("B21:H30")
        .Borders.LineStyle = xlContinuous
        .Borders.Color = C_LINE
        .RowHeight = 24
    End With
    With ws.PageSetup
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .PrintArea = "$B$2:$H$30"
    End With
End Sub

Private Sub AddDropdowns()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Search")
    Dropdown ws.Range("D5"), "lstShifts"
    Dropdown ws.Range("E5"), "lstLines"
    Dropdown ws.Range("F5"), "lstOperators"
    Dropdown ws.Range("G5"), "lstSpk"
    Dropdown ws.Range("H5"), "lstProducts"
    Dropdown ws.Range("K5"), "lstReasons"
    Dropdown ThisWorkbook.Worksheets("SPK").Range("C3"), "lstStatus"
    Dropdown ThisWorkbook.Worksheets("Monthly").Range("C3"), "lstMonths"
End Sub

Private Sub BuildSpkDialog(ByVal codeDir As String)
    Dim vc As Object, c As Object
    Set vc = NewForm("frmSPK", "New SPK", 330, 346)
    AddCtl vc, "Label", "lblTitle", 18, 10, 200, 24, "New SPK", 16, True
    AddCtl vc, "Label", "lblNo", 18, 38, 200, 18, "", 12, True, C_ACCENT
    AddCtl vc, "Label", "capLine", 18, 70, 100, 14, "Line", 10, False, C_MUTED
    AddCtl vc, "Label", "capProduct", 130, 70, 100, 14, "Product", 10, False, C_MUTED
    Set c = AddCtl(vc, "ComboBox", "cboLine", 18, 84, 100, 22, , 12): c.TabIndex = 0
    Set c = AddCtl(vc, "ComboBox", "cboProduct", 130, 84, 170, 22, , 12)
    c.TabIndex = 1: c.ColumnCount = 2: c.ColumnWidths = "52 pt;150 pt": c.ListWidth = 210: c.TextColumn = 1: c.BoundColumn = 1
    AddCtl vc, "Label", "lblProduct", 130, 110, 170, 16, "", 10, False, C_MUTED
    AddCtl vc, "Label", "capTarget", 18, 134, 100, 14, "Target qty", 10, False, C_MUTED
    AddCtl vc, "Label", "capDue", 130, 134, 100, 14, "Due date", 10, False, C_MUTED
    Set c = AddCtl(vc, "TextBox", "txtTarget", 18, 148, 100, 24, , 13, True): c.TabIndex = 2: c.TextAlign = 3
    Set c = AddCtl(vc, "TextBox", "txtDue", 130, 148, 170, 24, , 12): c.TabIndex = 3
    AddCtl vc, "Label", "capNote", 18, 182, 100, 14, "Note", 10, False, C_MUTED
    Set c = AddCtl(vc, "TextBox", "txtNote", 18, 196, 282, 22, , 11): c.TabIndex = 4: c.MaxLength = 255
    Set c = AddCtl(vc, "CommandButton", "btnSave", 18, 234, 140, 34, "Save", 13, True, C_ACCENT): c.TabIndex = 5: c.Default = True
    Set c = AddCtl(vc, "CommandButton", "btnCancel", 168, 234, 90, 34, "Cancel", 12): c.TabIndex = 6: c.Cancel = True
    Set c = AddCtl(vc, "Label", "lblStatus", 18, 278, 282, 30, "", 11, True): c.WordWrap = True
    SetCode vc, codeDir & "\frmSPK.vb"
End Sub
