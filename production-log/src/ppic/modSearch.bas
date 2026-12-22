Attribute VB_Name = "modSearch"
' Search: filter every entry by date, shift, line, product, SPK, operator or reason, then export the result.
Option Explicit

Private Const HEAD_ROW As Long = 11
Private Const FIRST_ROW As Long = 12
Private Const LAST_COL As Long = 14      ' column N

Private Function Sheet() As Worksheet
    Set Sheet = ThisWorkbook.Worksheets("Search")
End Function

Private Function Pick(ByVal addr As String) As String
    Pick = Trim$(CStr(Sheet.Range(addr).Value))
    If Pick = "All" Then Pick = ""
End Function

Public Sub ClearSearch()
    With Sheet
        .Range("B5").Value = DateSerial(Year(Date), Month(Date), 1)
        .Range("C5").Value = Date
        .Range("D5:H5,K5").Value = "All"
    End With
    ClearResults
End Sub

Private Sub ClearResults()
    Dim last As Long
    With Sheet
        last = Application.WorksheetFunction.Max(FIRST_ROW, .Cells(.Rows.Count, 2).End(xlUp).Row)
        .Range(.Cells(FIRST_ROW, 2), .Cells(last, LAST_COL)).ClearContents
        .Range("B9").Value = ""
    End With
End Sub

Public Sub RunSearch()
    Dim sql As String, args As Collection, where As String, v As String, rows As Variant, i As Long, list() As Variant
    Dim good As Double, rej As Double, dtm As Double, out() As Variant, ws As Worksheet
    Set ws = Sheet
    Set args = New Collection
    If Not IsDate(ws.Range("B5").Value) Or Not IsDate(ws.Range("C5").Value) Then
        MsgBox "Type a From and a To date.", vbExclamation, "Search": Exit Sub
    End If
    where = "e.Cancelled = False AND e.ProdDate >= ? AND e.ProdDate <= ?"
    args.Add CDate(Int(ws.Range("B5").Value)): args.Add CDate(Int(ws.Range("C5").Value))
    v = Pick("D5"): If v <> "" Then where = where & " AND e.Shift = ?": args.Add CLng(v)
    v = Pick("E5"): If v <> "" Then where = where & " AND e.LineID = ?": args.Add v
    v = Pick("F5"): If v <> "" Then where = where & " AND e.OperatorName = ?": args.Add v
    v = Pick("G5"): If v <> "" Then where = where & " AND e.SPKNo = ?": args.Add v
    v = Pick("H5"): If v <> "" Then where = where & " AND e.ProductCode = ?": args.Add v
    v = Pick("K5"): If v <> "" Then where = where & " AND (e.RejectReason = ? OR e.DowntimeReason = ?)": args.Add v: args.Add v

    sql = "SELECT e.ProdDate, e.EnteredAt, e.Shift, e.LineID, e.OperatorName, e.SPKNo, p.ProductName, e.QtyGood, e.QtyReject, " & _
          "e.RejectReason, e.DowntimeMin, e.DowntimeReason, e.[Note] FROM Entries e INNER JOIN Products p ON e.ProductCode = p.ProductCode " & _
          "WHERE " & where & " ORDER BY e.EnteredAt"
    ReDim list(0 To args.Count - 1)
    For i = 1 To args.Count: list(i - 1) = args(i): Next i

    On Error GoTo Fail
    Application.ScreenUpdating = False
    ClearResults
    rows = GetRowsList(sql, list)
    If IsEmpty(rows) Then
        ws.Range("B9").Value = "No entries match."
        Application.ScreenUpdating = True
        Exit Sub
    End If
    ReDim out(1 To UBound(rows), 1 To 13)
    For i = 1 To UBound(rows)
        out(i, 1) = rows(i, 1): out(i, 2) = rows(i, 2) - Int(rows(i, 2)): out(i, 3) = rows(i, 3)
        out(i, 4) = rows(i, 4): out(i, 5) = rows(i, 5): out(i, 6) = rows(i, 6): out(i, 7) = rows(i, 7)
        out(i, 8) = rows(i, 8): out(i, 9) = rows(i, 9): out(i, 10) = NzText(rows(i, 10))
        out(i, 11) = rows(i, 11): out(i, 12) = NzText(rows(i, 12)): out(i, 13) = NzText(rows(i, 13))
        good = good + NzNum(rows(i, 8)): rej = rej + NzNum(rows(i, 9)): dtm = dtm + NzNum(rows(i, 11))
    Next i
    ws.Cells(FIRST_ROW, 2).Resize(UBound(rows), 13).Value = out
    ws.Range("B9").Value = Format(UBound(rows), "#,##0") & " entries  ·  " & Format(good, "#,##0") & " good  ·  " & _
                           Format(IIf(good + rej > 0, rej / IIf(good + rej > 0, good + rej, 1), 0), "0.0%") & " reject  ·  " & _
                           Format(dtm, "#,##0") & " min downtime"
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    ShowError "The search didn't run."
End Sub

Private Function LastRow() As Long
    LastRow = Application.WorksheetFunction.Max(FIRST_ROW, Sheet.Cells(Sheet.Rows.Count, 2).End(xlUp).Row)
End Function

Public Sub ExportSearchPdf()
    Dim f As String
    If Sheet.Cells(FIRST_ROW, 2).Value = "" Then MsgBox "Run a search first.", vbInformation, "Export": Exit Sub
    f = ExportFolder() & Application.PathSeparator & "Search " & Format(Now, "yyyy-mm-dd hhmm") & ".pdf"
    With Sheet.PageSetup
        .PrintArea = Sheet.Range(Sheet.Cells(2, 2), Sheet.Cells(LastRow(), LAST_COL)).Address
        .PrintTitleRows = "$" & HEAD_ROW & ":$" & HEAD_ROW
    End With
    Sheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=f, Quality:=xlQualityStandard, OpenAfterPublish:=True
End Sub

Public Sub ExportSearchExcel()
    Dim wb As Workbook, n As Long, f As String
    If Sheet.Cells(FIRST_ROW, 2).Value = "" Then MsgBox "Run a search first.", vbInformation, "Export": Exit Sub
    n = LastRow() - HEAD_ROW + 1
    Set wb = Workbooks.Add(xlWBATWorksheet)
    With wb.Worksheets(1)
        .Name = "Search"
        .Range("A1").Resize(n, LAST_COL - 1).Value = Sheet.Cells(HEAD_ROW, 2).Resize(n, LAST_COL - 1).Value
        .Range("A:A").NumberFormat = "d mmm yyyy"
        .Range("B:B").NumberFormat = "hh:mm"
        .Range("H:I,K:K").NumberFormat = "#,##0"
        .ListObjects.Add(xlSrcRange, .Range("A1").Resize(n, LAST_COL - 1), , xlYes).TableStyle = "TableStyleLight9"
        .Columns.AutoFit
    End With
    f = ExportFolder() & Application.PathSeparator & "Search " & Format(Now, "yyyy-mm-dd hhmm") & ".xlsx"
    wb.SaveAs f, xlOpenXMLWorkbook
End Sub
