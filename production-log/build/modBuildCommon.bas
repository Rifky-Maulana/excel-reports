Attribute VB_Name = "modBuildCommon"
' Build step only (not shipped): sheet styling, buttons and UserForms, following DESIGN.md.
Option Explicit

Public Function PrepSheet(ByVal ws As Worksheet, ByVal nm As String, ByVal widths As Variant) As Worksheet
    Dim i As Long
    ws.Name = nm
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 11
    ws.Cells.Font.Color = C_TEXT
    ws.Cells.VerticalAlignment = xlCenter
    ws.Columns(1).ColumnWidth = 2
    For i = 0 To UBound(widths)
        ws.Columns(i + 2).ColumnWidth = widths(i)
    Next i
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.Zoom = 100
    Set PrepSheet = ws
End Function

Public Sub Title(ByVal cell As Range, ByVal text As String)
    cell.Value = text
    cell.Font.Size = 16
    cell.Font.Bold = True
    cell.RowHeight = 26
End Sub

Public Sub Section(ByVal cell As Range, ByVal text As String)
    cell.Value = text
    cell.Font.Size = 12
    cell.Font.Bold = True
End Sub

Public Sub Muted(ByVal cell As Range, ByVal text As String)
    cell.Value = text
    cell.Font.Color = C_MUTED
End Sub

' Header row: blue fill, white bold text; numeric columns (1-based positions in the row) right-aligned.
Public Sub HeaderRow(ByVal first As Range, ByVal labels As Variant, Optional ByVal numeric As Variant)
    Dim i As Long, n As Long
    n = UBound(labels) + 1
    first.Resize(1, n).Value = labels
    With first.Resize(1, n)
        .Interior.Color = C_ACCENT
        .Font.Color = vbWhite
        .Font.Bold = True
        .RowHeight = 20
        .IndentLevel = 0
    End With
    If Not IsMissing(numeric) Then
        For i = 0 To UBound(numeric)
            first.Offset(0, numeric(i) - 1).HorizontalAlignment = xlRight
        Next i
    End If
End Sub

' Data rows: a thin light-grey line under each filled row and a band on every other one.
' Conditional, keyed on the first column, so empty rows stay blank on screen and on paper.
Public Sub DataRows(ByVal rng As Range)
    Dim key As String
    key = rng.Cells(1, 1).Address(RowAbsolute:=False, ColumnAbsolute:=True) & "<>"""""
    rng.FormatConditions.Delete
    rng.Worksheet.Activate                ' relative references in a rule count from the selected cell
    rng.Cells(1, 1).Select
    With rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND(MOD(ROW(),2)=0," & key & ")")
        .Interior.Color = C_BAND
        .Borders(xlBottom).LineStyle = xlContinuous
        .Borders(xlBottom).Color = C_LINE
        .StopIfTrue = False
    End With
    With rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=" & key)
        .Borders(xlBottom).LineStyle = xlContinuous
        .Borders(xlBottom).Color = C_LINE
        .StopIfTrue = False
    End With
End Sub

' Text column right after a number column: a small indent so the two headers don't run together.
Public Sub Indent(ByVal rng As Range)
    rng.HorizontalAlignment = xlLeft
    rng.IndentLevel = 1
End Sub

Public Sub InputCell(ByVal cell As Range)
    cell.Interior.Color = C_INPUT
    cell.Font.Color = C_ACCENT
    cell.Font.Bold = True
    cell.Locked = False
    cell.HorizontalAlignment = xlLeft
End Sub

Public Sub Kpi(ByVal labelCell As Range, ByVal label As String, ByVal fmt As String)
    labelCell.Value = label
    labelCell.Font.Color = C_MUTED
    With labelCell.Offset(1, 0)
        .NumberFormat = fmt
        .Font.Size = 20
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
        .RowHeight = 32
    End With
End Sub

Public Sub DataBar(ByVal rng As Range)
    Dim db As Databar
    Set db = rng.FormatConditions.AddDatabar
    db.BarColor.Color = 16702399     ' #BFDBFE
    db.BarFillType = xlDataBarFillSolid
    db.MinPoint.Modify newtype:=xlConditionValueNumber, newvalue:=0
    db.BarBorder.Type = xlDataBarBorderNone
End Sub

Public Function AddButton(ByVal ws As Worksheet, ByVal nm As String, ByVal cap As String, ByVal x As Single, ByVal y As Single, _
                          ByVal w As Single, ByVal h As Single, ByVal macro As String, ByVal primary As Boolean) As Shape
    Dim s As Shape
    Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
    s.Name = nm
    s.Adjustments.Item(1) = 0.2
    s.Shadow.Visible = msoFalse
    If primary Then
        s.Fill.ForeColor.RGB = C_ACCENT
        s.Line.Visible = msoFalse
    Else
        s.Fill.ForeColor.RGB = vbWhite
        s.Line.ForeColor.RGB = C_ACCENT
        s.Line.Weight = 1
    End If
    With s.TextFrame2
        .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .WordWrap = msoFalse
        .TextRange.Text = cap
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .TextRange.Font.Name = "Calibri"
        .TextRange.Font.Size = 12
        .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = IIf(primary, vbWhite, C_ACCENT)
    End With
    s.Placement = xlFreeFloating
    s.OnAction = macro
    Set AddButton = s
End Function

Public Sub Tutorial(ByVal ws As Worksheet, ByVal lines As Variant)
    Dim i As Long, r As Long, t As String
    PrepSheet ws, "Tutorial", Array(100)
    Title ws.Range("B2"), "How to use this file"
    r = 4
    For i = 0 To UBound(lines)
        t = lines(i)
        If Left$(t, 2) = "# " Then
            r = r + 1
            Section ws.Cells(r, 2), Mid$(t, 3)
        Else
            ws.Cells(r, 2).Value = t
            ws.Cells(r, 2).WrapText = True
        End If
        r = r + 1
    Next i
    With ws.PageSetup
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintArea = ws.Range(ws.Cells(2, 2), ws.Cells(r, 2)).Address
    End With
End Sub

Public Sub PrintSetup(ByVal ws As Worksheet)
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterFooter = "&8&P / &N"
    End With
End Sub

' ---------- UserForms ----------

Public Function NewForm(ByVal nm As String, ByVal cap As String, ByVal w As Single, ByVal h As Single) As Object
    Dim vc As Object
    Set vc = ThisWorkbook.VBProject.VBComponents.Add(3)
    vc.Name = nm
    vc.Properties("Caption") = cap
    vc.Properties("Width") = w
    vc.Properties("Height") = h
    vc.Properties("BackColor") = vbWhite
    vc.Properties("StartUpPosition") = 1
    Set NewForm = vc
End Function

Public Function AddCtl(ByVal vc As Object, ByVal kind As String, ByVal nm As String, ByVal x As Single, ByVal y As Single, _
                       ByVal w As Single, ByVal h As Single, Optional ByVal cap As String = "", _
                       Optional ByVal sz As Single = 11, Optional ByVal bld As Boolean = False, Optional ByVal color As Long = C_TEXT) As Object
    Dim c As Object
    Set c = vc.Designer.Controls.Add("Forms." & kind & ".1", nm)
    c.Left = x: c.Top = y: c.Width = w: c.Height = h
    c.Font.Name = "Calibri"
    c.Font.Size = sz
    c.Font.Bold = bld
    Select Case kind
        Case "Label"
            c.Caption = cap
            c.ForeColor = color
            c.BackStyle = 0
        Case "ComboBox"
            c.Style = 2
            c.ListRows = 12
            c.BackColor = C_INPUT
            c.ForeColor = C_ACCENT
            c.SpecialEffect = 0
            c.BorderStyle = 1
            c.BorderColor = C_LINE
        Case "TextBox"
            c.BackColor = C_INPUT
            c.ForeColor = C_ACCENT
            c.SpecialEffect = 0
            c.BorderStyle = 1
            c.BorderColor = C_LINE
        Case "CommandButton"
            c.Caption = cap
            c.BackColor = IIf(color = C_ACCENT, C_ACCENT, vbWhite)
            c.ForeColor = IIf(color = C_ACCENT, vbWhite, C_ACCENT)
            c.TakeFocusOnClick = False
    End Select
    Set AddCtl = c
End Function

Public Sub SetCode(ByVal component As Object, ByVal file As String)
    With component.CodeModule
        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
        .AddFromFile file
    End With
End Sub
