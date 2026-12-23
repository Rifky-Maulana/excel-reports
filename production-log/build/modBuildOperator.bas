Attribute VB_Name = "modBuildOperator"
' Build step only (not shipped): lays out Operator.xlsm and creates its entry form.
Option Explicit

Public Sub BuildOperator(ByVal codeDir As String)
    Dim ws As Worksheet, b As Shape
    Application.ScreenUpdating = False
    Do While ThisWorkbook.Worksheets.Count < 2: ThisWorkbook.Worksheets.Add After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count): Loop

    Set ws = PrepSheet(ThisWorkbook.Worksheets(1), "Entry", Array(13, 9, 12, 14, 10, 9, 9, 11, 11), C_ACCENT)
    Title ws.Range("B2"), "Production entry"
    ws.Rows(4).RowHeight = 42
    AddButton ws, "btnNew", "New entry", ws.Range("B4").Left, ws.Range("B4").Top + 2, 160, 38, "NewEntry", True
    AddButton ws, "btnUndo", "Undo last", ws.Range("B4").Left + 172, ws.Range("B4").Top + 2, 110, 38, "UndoLast", False
    Section ws.Range("B8"), "Sent from this PC", 9
    HeaderRow ws.Range("B9"), Array("Time", "Line", "Operator", "SPK", "Product", "Good", "Reject", "Downtime", "Status"), Array(6, 7, 8)
    DataRows ws.Range("B10:J21")
    ws.Range("B10:B21").NumberFormat = "d mmm hh:mm"
    ws.Range("B10:B21").HorizontalAlignment = xlLeft
    ws.Range("G10:I21").NumberFormat = "#,##0"
    ws.Range("B23").Font.Color = C_MUTED
    Indent ws.Range("J9:J21")
    PrintSetup ws

    Tutorial ThisWorkbook.Worksheets(2), Array( _
        "# Before you start", _
        "Keep this file in the same folder as ""Production data.accdb"" (on the shared drive). PPIC.xlsm reads the same data file.", _
        "Open the file with Enable Content, so the buttons work.", _
        "# Send your counts", _
        "Press New entry. Choose your line and your name the first time; the file remembers them on this PC.", _
        "The shift and the date fill in from the clock. Change the shift only when you send counts for an earlier shift.", _
        "Pick the SPK you are working on. Its product and how much is left show next to it.", _
        "Type the good quantity. Type rejects and downtime only when there were any, and pick a reason for each.", _
        "Press Send (or Enter). ""Sent"" with the time means PPIC can see it within 10 seconds.", _
        "Send every 2 hours and at the end of the shift.", _
        "# Made a mistake?", _
        "Press Undo last within 5 minutes to cancel the last entry from this PC, then send it again.", _
        "After 5 minutes, ask PPIC to correct it.", _
        "# If it doesn't connect", _
        "The line under the table says whether the data file was found. If not, check the shared drive and that the file sits next to this one.")

    ' The entry form.
    Dim vc As Object, c As Object
    Set vc = NewForm("frmEntry", "Production entry", 380, 462)
    AddCtl vc, "Label", "lblTitle", 18, 10, 300, 24, "Production entry", 16, True
    AddCtl vc, "Label", "capDate", 18, 46, 100, 14, "Date", 10, False, C_MUTED
    AddCtl vc, "Label", "capShift", 150, 46, 100, 14, "Shift", 10, False, C_MUTED
    AddCtl vc, "Label", "lblDate", 18, 63, 120, 20, "", 12, True
    Set c = AddCtl(vc, "ComboBox", "cboShift", 150, 60, 60, 22, , 12): c.TabIndex = 2
    AddCtl vc, "Label", "capLine", 18, 94, 100, 14, "Line", 10, False, C_MUTED
    AddCtl vc, "Label", "capOperator", 150, 94, 100, 14, "Operator", 10, False, C_MUTED
    Set c = AddCtl(vc, "ComboBox", "cboLine", 18, 108, 120, 22, , 12): c.TabIndex = 0
    Set c = AddCtl(vc, "ComboBox", "cboOperator", 150, 108, 198, 22, , 12): c.TabIndex = 1
    AddCtl vc, "Label", "capSpk", 18, 142, 100, 14, "SPK", 10, False, C_MUTED
    Set c = AddCtl(vc, "ComboBox", "cboSPK", 18, 156, 120, 22, , 12)
    c.TabIndex = 3: c.ColumnCount = 2: c.ColumnWidths = "84 pt;150 pt": c.ListWidth = 250: c.TextColumn = 1: c.BoundColumn = 1
    AddCtl vc, "Label", "lblProduct", 150, 154, 210, 18, "", 12, True
    AddCtl vc, "Label", "lblSpkInfo", 150, 172, 210, 16, "", 10, False, C_MUTED
    AddCtl vc, "Label", "capGood", 18, 200, 90, 14, "Good", 10, False, C_MUTED
    AddCtl vc, "Label", "capReject", 120, 200, 70, 14, "Reject", 10, False, C_MUTED
    AddCtl vc, "Label", "capRejectReason", 204, 200, 140, 14, "Reject reason", 10, False, C_MUTED
    Set c = AddCtl(vc, "TextBox", "txtGood", 18, 214, 90, 26, , 14, True): c.TabIndex = 4: c.TextAlign = 3
    Set c = AddCtl(vc, "TextBox", "txtReject", 120, 214, 72, 26, , 14): c.TabIndex = 5: c.TextAlign = 3
    Set c = AddCtl(vc, "ComboBox", "cboRejectReason", 204, 214, 144, 26, , 12): c.TabIndex = 6
    AddCtl vc, "Label", "capDowntime", 18, 252, 100, 14, "Downtime (min)", 10, False, C_MUTED
    AddCtl vc, "Label", "capDowntimeReason", 120, 252, 140, 14, "Downtime reason", 10, False, C_MUTED
    Set c = AddCtl(vc, "TextBox", "txtDowntime", 18, 266, 90, 26, , 14): c.TabIndex = 7: c.TextAlign = 3
    Set c = AddCtl(vc, "ComboBox", "cboDowntimeReason", 120, 266, 228, 26, , 12): c.TabIndex = 8
    AddCtl vc, "Label", "capNote", 18, 304, 100, 14, "Note", 10, False, C_MUTED
    Set c = AddCtl(vc, "TextBox", "txtNote", 18, 318, 330, 22, , 11): c.TabIndex = 9: c.MaxLength = 255
    Set c = AddCtl(vc, "CommandButton", "btnSend", 18, 356, 170, 36, "Send", 13, True, C_ACCENT): c.TabIndex = 10: c.Default = True
    Set c = AddCtl(vc, "CommandButton", "btnClose", 198, 356, 90, 36, "Close", 12): c.TabIndex = 11: c.Cancel = True
    AddCtl vc, "Label", "lblStatus", 18, 402, 330, 20, "", 11, True
    SetCode vc, codeDir & "\frmEntry.vb"

    SetCode ThisWorkbook.VBProject.VBComponents(ThisWorkbook.CodeName), codeDir & "\ThisWorkbook.vb"
    ThisWorkbook.Worksheets("Entry").Activate
    ThisWorkbook.Worksheets("Entry").Range("A1").Select
    Application.ScreenUpdating = True
End Sub
