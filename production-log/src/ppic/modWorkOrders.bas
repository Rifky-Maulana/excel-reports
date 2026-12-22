Attribute VB_Name = "modWorkOrders"
' SPK sheet: every work order with its progress. New SPK, print it as a PDF, or close it early.
Option Explicit

Private Const FIRST_ROW As Long = 6
Private Const LAST_COL As Long = 12      ' column L

Private Function Sheet() As Worksheet
    Set Sheet = ThisWorkbook.Worksheets("SPK")
End Function

Public Sub RefreshSpkSheet()
    Dim rows As Variant, doneRows As Variant, done As Object, i As Long, out() As Variant, show As String
    Dim ws As Worksheet, last As Long, flag As String, qtyDone As Double
    Set ws = Sheet
    show = CStr(ws.Range("C3").Value)
    If show = "" Then show = "Open": ws.Range("C3").Value = show
    On Error GoTo Fail
    If show = "All" Then
        rows = GetRows("SELECT w.SPKNo, w.IssuedAt, w.LineID, p.ProductName, w.TargetQty, w.DueDate, w.Status, w.Notes FROM WorkOrders w " & _
                       "INNER JOIN Products p ON w.ProductCode = p.ProductCode ORDER BY w.IssuedAt DESC")
    Else
        rows = GetRows("SELECT w.SPKNo, w.IssuedAt, w.LineID, p.ProductName, w.TargetQty, w.DueDate, w.Status, w.Notes FROM WorkOrders w " & _
                       "INNER JOIN Products p ON w.ProductCode = p.ProductCode WHERE w.Status = ? ORDER BY w.IssuedAt DESC", show)
    End If
    doneRows = GetRows("SELECT SPKNo, SUM(QtyGood) FROM Entries WHERE Cancelled = False GROUP BY SPKNo")
    Set done = CreateObject("Scripting.Dictionary")
    If Not IsEmpty(doneRows) Then
        For i = 1 To UBound(doneRows): done(doneRows(i, 1)) = NzNum(doneRows(i, 2)): Next i
    End If

    Application.ScreenUpdating = False
    last = Application.WorksheetFunction.Max(FIRST_ROW, ws.Cells(ws.Rows.Count, 2).End(xlUp).Row)
    ws.Range(ws.Cells(FIRST_ROW, 2), ws.Cells(last, LAST_COL)).ClearContents
    ws.Range(ws.Cells(FIRST_ROW, 2), ws.Cells(last, LAST_COL)).Font.Color = C_TEXT
    If IsEmpty(rows) Then
        ws.Cells(FIRST_ROW, 2).Value = "No " & LCase$(show) & " SPK."
        Application.ScreenUpdating = True
        Exit Sub
    End If
    ReDim out(1 To UBound(rows), 1 To 11)
    For i = 1 To UBound(rows)
        qtyDone = 0
        If done.Exists(rows(i, 1)) Then qtyDone = done(rows(i, 1))
        out(i, 1) = rows(i, 1)
        out(i, 2) = rows(i, 2)
        out(i, 3) = rows(i, 3)
        out(i, 4) = rows(i, 4)
        out(i, 5) = rows(i, 5)
        out(i, 6) = qtyDone
        out(i, 7) = IIf(rows(i, 5) - qtyDone > 0, rows(i, 5) - qtyDone, 0)
        out(i, 8) = qtyDone / rows(i, 5)
        out(i, 9) = rows(i, 6)
        out(i, 10) = rows(i, 7)
        flag = ""
        If rows(i, 7) = "Open" And rows(i, 6) < ProdDateOf(Now) Then flag = ChrW(9650) & " Late"
        If rows(i, 7) = "Open" And qtyDone = 0 Then flag = IIf(flag = "", "Waiting", flag & " · waiting")
        out(i, 11) = IIf(flag = "", NzText(rows(i, 8)), flag)
    Next i
    ws.Cells(FIRST_ROW, 2).Resize(UBound(rows), 11).Value = out
    For i = 1 To UBound(rows)
        If Left$(out(i, 11), 1) = ChrW(9650) Then ws.Cells(FIRST_ROW + i - 1, LAST_COL).Font.Color = C_WARN
        If out(i, 10) <> "Open" Then ws.Range(ws.Cells(FIRST_ROW + i - 1, 2), ws.Cells(FIRST_ROW + i - 1, LAST_COL)).Font.Color = C_MUTED
    Next i
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    ShowError "Couldn't read the SPK list."
End Sub

' The SPK on the row of the selected cell.
Private Function SelectedSpk() As String
    If ActiveSheet.Name <> "SPK" Then Exit Function
    If ActiveCell.Row < FIRST_ROW Then Exit Function
    If Left$(Sheet.Cells(ActiveCell.Row, 2).Value, 4) = "SPK-" Then SelectedSpk = Sheet.Cells(ActiveCell.Row, 2).Value
End Function

Public Sub NewSpk()
    frmSPK.Show
End Sub

Public Function NextSpkNo() As String
    Dim prefix As String, last As String
    prefix = "SPK-" & Format(Date, "yymm") & "-"
    last = NzText(GetValue("SELECT MAX(SPKNo) FROM WorkOrders WHERE SPKNo LIKE ?", "", prefix & "%"))
    NextSpkNo = prefix & Format(IIf(last = "", 0, Val(Right$(last, 3))) + 1, "000")
End Function

Public Sub PrintSpk(Optional ByVal spk As String = "")
    Dim info As Variant, ws As Worksheet, f As String
    If spk = "" Then spk = SelectedSpk()
    If spk = "" Then MsgBox "Select an SPK in the list first.", vbInformation, "Print SPK": Exit Sub
    On Error GoTo Fail
    info = GetRows("SELECT w.SPKNo, w.IssuedAt, w.LineID, p.ProductCode, p.ProductName, w.TargetQty, p.Unit, w.DueDate, w.Notes, w.IssuedBy " & _
                   "FROM WorkOrders w INNER JOIN Products p ON w.ProductCode = p.ProductCode WHERE w.SPKNo = ?", spk)
    Set ws = ThisWorkbook.Worksheets("SPK form")
    ws.Range("C5").Value = info(1, 1)
    ws.Range("C6").Value = info(1, 2)
    ws.Range("C7").Value = info(1, 3)
    ws.Range("C8").Value = info(1, 4) & "  " & info(1, 5)
    ws.Range("C9").Value = Format(info(1, 6), "#,##0") & " " & info(1, 7)
    ws.Range("C10").Value = info(1, 8)
    ws.Range("C11").Value = NzText(info(1, 9))
    f = ExportFolder() & Application.PathSeparator & spk & ".pdf"
    Application.ScreenUpdating = False
    ws.Visible = xlSheetVisible
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=f, Quality:=xlQualityStandard, OpenAfterPublish:=True
    ws.Visible = xlSheetHidden
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    ThisWorkbook.Worksheets("SPK form").Visible = xlSheetHidden
    Application.ScreenUpdating = True
    ShowError "Couldn't make the SPK PDF."
End Sub

Public Sub CloseSpk()
    Dim spk As String
    spk = SelectedSpk()
    If spk = "" Then MsgBox "Select an SPK in the list first.", vbInformation, "Close SPK": Exit Sub
    If MsgBox("Close " & spk & " now? Operators won't see it any more.", vbQuestion + vbYesNo, "Close SPK") = vbNo Then Exit Sub
    On Error GoTo Fail
    RunSql "UPDATE WorkOrders SET Status = 'Closed', ClosedAt = ? WHERE SPKNo = ?", Now, spk
    RefreshSpkSheet
    Exit Sub
Fail:
    ShowError "Couldn't close the SPK."
End Sub
