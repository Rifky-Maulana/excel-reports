Attribute VB_Name = "modMonthly"
' Monthly recap: one month per line, per product and per reason, a daily chart, a PDF and an e-mail draft.
Option Explicit

Private Function Sheet() As Worksheet
    Set Sheet = ThisWorkbook.Worksheets("Monthly")
End Function

Private Function MonthRange(ByRef first As Date, ByRef last As Date) As Boolean
    Dim v As String
    v = CStr(Sheet.Range("C3").Value)
    If Len(v) <> 7 Or Mid$(v, 5, 1) <> "-" Then Exit Function
    first = DateSerial(CLng(Left$(v, 4)), CLng(Right$(v, 2)), 1)
    last = DateSerial(Year(first), Month(first) + 1, 0)
    MonthRange = True
End Function

Private Function Share(ByVal part As Double, ByVal whole As Double) As Double
    If whole > 0 Then Share = part / whole
End Function

Public Sub BuildMonthly()
    Dim first As Date, last As Date, k As Variant, rows As Variant, i As Long, ws As Worksheet, d As Date
    Set ws = Sheet
    If Not MonthRange(first, last) Then MsgBox "Pick a month.", vbExclamation, "Monthly recap": Exit Sub
    On Error GoTo Fail
    Application.ScreenUpdating = False
    ws.Range("B6:K6,B10:G13,B17:D22,I10:J14,I17:J22,M5:N35").ClearContents

    k = GetRows("SELECT SUM(QtyGood), SUM(QtyReject), SUM(DowntimeMin), COUNT(*) FROM Entries " & _
                "WHERE Cancelled = False AND ProdDate >= ? AND ProdDate <= ?", first, last)
    ws.Range("B6").Value = NzNum(k(1, 1))
    ws.Range("D6").Value = Share(NzNum(k(1, 2)), NzNum(k(1, 1)) + NzNum(k(1, 2)))
    ws.Range("F6").Value = NzNum(k(1, 3)) / 60
    ws.Range("H6").Value = NzNum(GetValue("SELECT COUNT(*) FROM WorkOrders WHERE Status = 'Done' AND ClosedAt >= ? AND ClosedAt < ?", 0, first, last + 1))
    ws.Range("J6").Value = NzNum(k(1, 4))

    rows = GetRows("SELECT LineID, SUM(QtyGood), SUM(QtyReject), SUM(DowntimeMin) FROM Entries " & _
                   "WHERE Cancelled = False AND ProdDate >= ? AND ProdDate <= ? GROUP BY LineID ORDER BY LineID", first, last)
    If Not IsEmpty(rows) Then
        For i = 1 To Application.WorksheetFunction.Min(UBound(rows), 4)
            ws.Cells(9 + i, 2).Value = rows(i, 1)
            ws.Cells(9 + i, 3).Value = NzNum(rows(i, 2))
            ws.Cells(9 + i, 4).Value = NzNum(rows(i, 3))
            ws.Cells(9 + i, 5).Value = Share(NzNum(rows(i, 3)), NzNum(rows(i, 2)) + NzNum(rows(i, 3)))
            ws.Cells(9 + i, 6).Value = NzNum(rows(i, 4))
            ws.Cells(9 + i, 7).Value = NzNum(GetValue("SELECT COUNT(*) FROM WorkOrders WHERE LineID = ? AND Status = 'Done' AND ClosedAt >= ? AND ClosedAt < ?", 0, rows(i, 1), first, last + 1))
        Next i
    End If

    rows = GetRows("SELECT p.ProductName, SUM(e.QtyGood), SUM(e.QtyReject) FROM Entries e INNER JOIN Products p ON e.ProductCode = p.ProductCode " & _
                   "WHERE e.Cancelled = False AND e.ProdDate >= ? AND e.ProdDate <= ? GROUP BY p.ProductName ORDER BY SUM(e.QtyGood) DESC", first, last)
    If Not IsEmpty(rows) Then
        For i = 1 To Application.WorksheetFunction.Min(UBound(rows), 6)
            ws.Cells(16 + i, 2).Value = rows(i, 1)
            ws.Cells(16 + i, 3).Value = NzNum(rows(i, 2))
            ws.Cells(16 + i, 4).Value = Share(NzNum(rows(i, 3)), NzNum(rows(i, 2)) + NzNum(rows(i, 3)))
        Next i
    End If

    rows = GetRows("SELECT RejectReason, SUM(QtyReject) FROM Entries WHERE Cancelled = False AND ProdDate >= ? AND ProdDate <= ? " & _
                   "AND RejectReason Is Not Null GROUP BY RejectReason ORDER BY SUM(QtyReject) DESC", first, last)
    If Not IsEmpty(rows) Then
        For i = 1 To Application.WorksheetFunction.Min(UBound(rows), 5)
            ws.Cells(9 + i, 9).Value = rows(i, 1): ws.Cells(9 + i, 10).Value = NzNum(rows(i, 2))
        Next i
    End If

    rows = GetRows("SELECT DowntimeReason, SUM(DowntimeMin) FROM Entries WHERE Cancelled = False AND ProdDate >= ? AND ProdDate <= ? " & _
                   "AND DowntimeReason Is Not Null GROUP BY DowntimeReason ORDER BY SUM(DowntimeMin) DESC", first, last)
    If Not IsEmpty(rows) Then
        For i = 1 To Application.WorksheetFunction.Min(UBound(rows), 6)
            ws.Cells(16 + i, 9).Value = rows(i, 1): ws.Cells(16 + i, 10).Value = NzNum(rows(i, 2))
        Next i
    End If

    ' Daily good output for the chart (columns M:N, hidden).
    rows = GetRows("SELECT ProdDate, SUM(QtyGood) FROM Entries WHERE Cancelled = False AND ProdDate >= ? AND ProdDate <= ? " & _
                   "GROUP BY ProdDate ORDER BY ProdDate", first, last)
    For d = first To last
        ws.Cells(5 + Day(d) - 1, 13).Value = Day(d)
    Next d
    If Not IsEmpty(rows) Then
        For i = 1 To UBound(rows)
            ws.Cells(5 + Day(rows(i, 1)) - 1, 14).Value = NzNum(rows(i, 2))
        Next i
    End If
    ws.Range("B24").Value = "Good output per day, " & Format(first, "mmmm yyyy")
    ws.Range("B4").Value = Format(first, "mmmm yyyy") & "  ·  " & Format(first, "d mmm") & " to " & Format(last, "d mmm yyyy")
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    ShowError "The recap didn't build."
End Sub

Private Function RecapPdf() As String
    Dim f As String
    f = ExportFolder() & Application.PathSeparator & "Production recap " & Sheet.Range("C3").Value & ".pdf"
    Sheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=f, Quality:=xlQualityStandard, OpenAfterPublish:=False
    RecapPdf = f
End Function

Public Sub ExportMonthlyPdf()
    Dim f As String
    If Sheet.Range("B6").Value = "" Then BuildMonthly
    f = RecapPdf()
    ThisWorkbook.FollowHyperlink f
End Sub

' Opens a new Outlook e-mail with the recap attached. Nothing is sent until the user presses Send.
Public Sub EmailMonthly()
    Dim f As String, ol As Object, mail As Object, ws As Worksheet
    Set ws = Sheet
    If ws.Range("B6").Value = "" Then BuildMonthly
    f = RecapPdf()
    On Error GoTo NoOutlook
    Set ol = CreateObject("Outlook.Application")
    Set mail = ol.CreateItem(0)
    With mail
        .Subject = "Production recap " & ws.Range("B4").Value
        .Body = "Hello," & vbLf & vbLf & "The production recap for " & Format(DateSerial(Left$(ws.Range("C3").Value, 4), Right$(ws.Range("C3").Value, 2), 1), "mmmm yyyy") & " is attached." & vbLf & _
                "Good output: " & Format(ws.Range("B6").Value, "#,##0") & vbLf & _
                "Reject: " & Format(ws.Range("D6").Value, "0.0%") & vbLf & _
                "Downtime: " & Format(ws.Range("F6").Value, "#,##0.0") & " hours" & vbLf & vbLf & "Regards,"
        .Attachments.Add f
        .Display
    End With
    Exit Sub
NoOutlook:
    MsgBox "Outlook isn't available on this PC. The PDF is saved here:" & vbLf & f, vbInformation, "E-mail draft"
End Sub
