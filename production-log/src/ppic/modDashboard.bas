Attribute VB_Name = "modDashboard"
' Dashboard: today's output per line and the latest entries. Checks the data file every 10 seconds
' and only redraws when something changed.
Option Explicit

Public Const REFRESH_SECONDS As Long = 10
Private Const LINE_ROW As Long = 10      ' first row of the By line table
Private Const LINE_ROWS As Long = 4
Private Const FEED_ROW As Long = 18      ' first row of Latest entries
Private Const FEED_ROWS As Long = 15
Private Const REJECT_ALERT As Double = 0.03
Private Const QUIET_MINUTES As Long = 150

Public AutoOn As Boolean
Private nextTick As Date
Private lastSig As String

Private Function Sheet() As Worksheet
    Set Sheet = ThisWorkbook.Worksheets("Dashboard")
End Function

Private Function TickName() As String
    TickName = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!Tick"
End Function

Public Sub StartAuto()
    AutoOn = True
    nextTick = Now + TimeSerial(0, 0, REFRESH_SECONDS)
    Application.OnTime nextTick, TickName
    ShowLive True
End Sub

Public Sub StopAuto()
    On Error Resume Next
    Application.OnTime nextTick, TickName, , False
    AutoOn = False
    ShowLive True
End Sub

Public Sub ToggleAuto()
    If AutoOn Then
        StopAuto
    Else
        RefreshDashboard True
        StartAuto
    End If
End Sub

Public Sub Tick()
    If Not AutoOn Then Exit Sub
    RefreshDashboard False
    nextTick = Now + TimeSerial(0, 0, REFRESH_SECONDS)
    Application.OnTime nextTick, TickName
End Sub

Public Sub RefreshNow()
    RefreshDashboard True
End Sub

Private Function DashDate() As Date
    Dim v As Variant
    v = Sheet.Range("C3").Value
    If IsDate(v) Then DashDate = Int(CDate(v)) Else DashDate = ProdDateOf(Now): Sheet.Range("C3").Value = DashDate
End Function

Public Sub RefreshDashboard(Optional ByVal force As Boolean = True)
    Dim d As Date, sig As String
    On Error GoTo Offline
    d = DashDate()
    sig = d & "|" & RowText(GetRows("SELECT MAX(EntryID), SUM(IIF(Cancelled, 1, 0)), COUNT(*) FROM Entries")) & "|" & _
          RowText(GetRows("SELECT COUNT(*), SUM(IIF(Status = 'Open', 1, 0)) FROM WorkOrders"))
    If force Or sig <> lastSig Then
        Application.ScreenUpdating = False
        DrawKpis d
        DrawLines d
        DrawFeed d
        If lastSig <> "" Then RefreshSpkSheet     ' keeps SPK progress live as well
        Application.ScreenUpdating = True
        lastSig = sig
    End If
    ShowLive True
    Exit Sub
Offline:
    Application.ScreenUpdating = True
    ShowLive False
End Sub

' The first row of a query as one line of text, to tell whether anything changed.
Private Function RowText(ByVal rows As Variant) As String
    Dim c As Long
    If IsEmpty(rows) Then Exit Function
    For c = 1 To UBound(rows, 2): RowText = RowText & NzText(rows(1, c)) & "|": Next c
End Function

Private Function Share(ByVal part As Double, ByVal whole As Double) As Double
    If whole > 0 Then Share = part / whole
End Function

Private Sub ShowLive(ByVal reached As Boolean)
    With Sheet.Range("E3")
        If Not reached Then
            .Value = ChrW(9650) & " Can't reach the data file. Trying again in " & REFRESH_SECONDS & " s"
            .Font.Color = C_WARN
        ElseIf AutoOn Then
            .Value = ChrW(9679) & " Live  ·  updated " & Format(Now, "hh:mm:ss") & "  ·  every " & REFRESH_SECONDS & " s"
            .Font.Color = C_GOOD
        Else
            .Value = "Paused  ·  updated " & Format(Now, "hh:mm:ss")
            .Font.Color = C_MUTED
        End If
    End With
    On Error Resume Next
    Sheet.Shapes("btnPause").TextFrame2.TextRange.Text = IIf(AutoOn, "Pause", "Resume")
End Sub

Private Sub DrawKpis(ByVal d As Date)
    Dim k As Variant, good As Double, rej As Double
    k = GetRows("SELECT SUM(QtyGood), SUM(QtyReject), SUM(DowntimeMin), COUNT(*) FROM Entries WHERE ProdDate = ? AND Cancelled = False", d)
    good = NzNum(k(1, 1)): rej = NzNum(k(1, 2))
    With Sheet
        .Range("B6").Value = good
        .Range("D6").Value = Share(rej, good + rej)
        .Range("D6").Font.Color = IIf(Share(rej, good + rej) > REJECT_ALERT, C_WARN, C_TEXT)
        .Range("F6").Value = NzNum(k(1, 3))
        .Range("H6").Value = NzNum(k(1, 4))
        .Range("J6").Value = NzNum(GetValue("SELECT COUNT(*) FROM WorkOrders WHERE Status = 'Open'", 0))
    End With
End Sub

Private Sub DrawLines(ByVal d As Date)
    Dim lines As Variant, today As Variant, i As Long, j As Long, r As Long, spk As Variant, info As Variant
    Dim good As Double, rej As Double, last As Variant, status As String, ws As Worksheet, isToday As Boolean
    Set ws = Sheet
    isToday = (d = ProdDateOf(Now))
    ws.Range(ws.Cells(LINE_ROW, 2), ws.Cells(LINE_ROW + LINE_ROWS - 1, 10)).ClearContents
    lines = GetRows("SELECT LineID FROM Lines ORDER BY SortNo")
    today = GetRows("SELECT LineID, SUM(QtyGood), SUM(QtyReject), SUM(DowntimeMin), MAX(EnteredAt) FROM Entries " & _
                    "WHERE ProdDate = ? AND Cancelled = False GROUP BY LineID", d)
    For i = 1 To Application.WorksheetFunction.Min(UBound(lines), LINE_ROWS)
        r = LINE_ROW + i - 1
        good = 0: rej = 0: last = Empty: status = ""
        ws.Cells(r, 2).Value = lines(i, 1)
        ws.Cells(r, 7).Value = 0
        If Not IsEmpty(today) Then
            For j = 1 To UBound(today)
                If today(j, 1) = lines(i, 1) Then
                    good = NzNum(today(j, 2)): rej = NzNum(today(j, 3)): last = today(j, 5)
                    ws.Cells(r, 7).Value = NzNum(today(j, 4))
                End If
            Next j
        End If
        ws.Cells(r, 5).Value = good
        ws.Cells(r, 6).Value = Share(rej, good + rej)
        If Not IsEmpty(last) Then ws.Cells(r, 9).Value = last

        ' The order the line is working on: the SPK of its latest entry.
        spk = GetValue("SELECT TOP 1 SPKNo FROM Entries WHERE LineID = ? AND Cancelled = False AND ProdDate <= ? ORDER BY EntryID DESC", Null, lines(i, 1), d)
        If Not IsNull(spk) Then
            info = GetRows("SELECT p.ProductName, w.TargetQty, w.DueDate, w.Status FROM WorkOrders w INNER JOIN Products p " & _
                           "ON w.ProductCode = p.ProductCode WHERE w.SPKNo = ?", spk)
            ws.Cells(r, 3).Value = spk
            ws.Cells(r, 4).Value = info(1, 1)
            ws.Cells(r, 8).Value = SpkDone(CStr(spk)) / info(1, 2)
            If info(1, 4) = "Open" And info(1, 3) < ProdDateOf(Now) Then status = status & " · " & ChrW(9650) & " SPK late"
        End If
        If Share(rej, good + rej) > REJECT_ALERT Then status = status & " · " & ChrW(9650) & " High reject"
        If isToday And Not IsEmpty(last) Then
            If Now - last > TimeSerial(0, QUIET_MINUTES, 0) Then status = status & " · " & ChrW(9660) & " No entry 2 h+"
        ElseIf isToday And Now - ShiftStart(d, 1) > TimeSerial(0, QUIET_MINUTES, 0) Then
            status = status & " · " & ChrW(9660) & " No entry today"
        End If
        If status = "" Then
            ws.Cells(r, 10).Value = "OK"
            ws.Cells(r, 10).Font.Color = C_GOOD
            ws.Cells(r, 6).Font.Color = C_TEXT
        Else
            ws.Cells(r, 10).Value = Mid$(status, 4)
            ws.Cells(r, 10).Font.Color = C_WARN
            ws.Cells(r, 6).Font.Color = IIf(InStr(status, "High reject") > 0, C_WARN, C_TEXT)
        End If
    Next i
End Sub

Private Sub DrawFeed(ByVal d As Date)
    Dim rows As Variant, i As Long, r As Long, out() As Variant, reason As String, ws As Worksheet, fresh As Boolean
    Set ws = Sheet
    With ws.Range(ws.Cells(FEED_ROW, 2), ws.Cells(FEED_ROW + FEED_ROWS - 1, 11))
        .ClearContents
        .Interior.Pattern = xlNone
        .Font.Bold = False
    End With
    rows = GetRows("SELECT TOP " & FEED_ROWS & " e.EnteredAt, e.LineID, p.ProductName, e.QtyGood, e.QtyReject, e.DowntimeMin, " & _
                   "e.SPKNo, e.OperatorName, e.RejectReason, e.DowntimeReason FROM Entries e INNER JOIN Products p ON e.ProductCode = p.ProductCode " & _
                   "WHERE e.ProdDate = ? AND e.Cancelled = False ORDER BY e.EntryID DESC", d)
    If IsEmpty(rows) Then
        ws.Cells(FEED_ROW, 2).Value = "No entries yet for this day."
        Exit Sub
    End If
    ReDim out(1 To UBound(rows), 1 To 10)
    For i = 1 To UBound(rows)
        For r = 1 To 8: out(i, r) = rows(i, r): Next r
        reason = NzText(rows(i, 9))
        If NzText(rows(i, 10)) <> "" Then reason = IIf(reason = "", "", reason & ", ") & rows(i, 10)
        out(i, 9) = reason
        out(i, 10) = ""
    Next i
    ws.Cells(FEED_ROW, 2).Resize(UBound(rows), 10).Value = out
    For i = 1 To UBound(rows)
        fresh = (Now - rows(i, 1) <= TimeSerial(0, 5, 0))
        If fresh Then
            r = FEED_ROW + i - 1
            ws.Cells(r, 11).Value = "NEW"
            ws.Range(ws.Cells(r, 2), ws.Cells(r, 11)).Interior.Color = C_NEW
            ws.Range(ws.Cells(r, 2), ws.Cells(r, 11)).Font.Bold = True
        End If
    Next i
End Sub
