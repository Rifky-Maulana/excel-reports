Attribute VB_Name = "modBuildDb"
' Build step only (not shipped): creates "Production data.accdb" with the tables and 45 days of made-up production.
' A fictional plastic houseware factory: 4 injection machines, 3 shifts, one operator per machine per shift.
Option Explicit

Private cn As Object
Private spkCount As Long, spkMonth As String

Private Type LineState
    id As String
    products As Variant
    nextProduct As Long
    spk As String
    product As String
    target As Long
    done As Long
    rate As Long
    lastProduct As String
End Type

Public Sub BuildDb(ByVal path As String, ByVal untilTime As Date)
    If Dir(path) <> "" Then Kill path
    Dim cat As Object
    Set cat = CreateObject("ADOX.Catalog")
    cat.Create "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & path & ";"
    cat.ActiveConnection.Close
    Set cat = Nothing

    Set cn = OpenDb(path)
    MakeTables
    AddReferenceData
    cn.BeginTrans
    Simulate untilTime
    cn.CommitTrans
    cn.Close
    Set cn = Nothing
End Sub

Private Sub MakeTables()
    cn.Execute "CREATE TABLE Lines (LineID TEXT(10) CONSTRAINT pkLines PRIMARY KEY, LineName TEXT(40), SortNo SHORT)"
    cn.Execute "CREATE TABLE Products (ProductCode TEXT(10) CONSTRAINT pkProducts PRIMARY KEY, ProductName TEXT(60), Unit TEXT(10), RatePerHour LONG)"
    cn.Execute "CREATE TABLE Operators (OperatorName TEXT(50) CONSTRAINT pkOperators PRIMARY KEY, LineID TEXT(10), Shift SHORT, Active YESNO)"
    cn.Execute "CREATE TABLE Reasons (Kind TEXT(10), Reason TEXT(40), SortNo SHORT)"
    cn.Execute "CREATE TABLE WorkOrders (SPKNo TEXT(20) CONSTRAINT pkWorkOrders PRIMARY KEY, IssuedAt DATETIME, LineID TEXT(10), " & _
               "ProductCode TEXT(10), TargetQty LONG, DueDate DATETIME, Status TEXT(10), ClosedAt DATETIME, IssuedBy TEXT(50), Notes TEXT(255))"
    cn.Execute "CREATE TABLE Entries (EntryID COUNTER CONSTRAINT pkEntries PRIMARY KEY, EnteredAt DATETIME, ProdDate DATETIME, Shift SHORT, " & _
               "LineID TEXT(10), OperatorName TEXT(50), SPKNo TEXT(20), ProductCode TEXT(10), QtyGood LONG, QtyReject LONG, " & _
               "RejectReason TEXT(40), DowntimeMin LONG, DowntimeReason TEXT(40), [Note] TEXT(255), Cancelled YESNO, PC TEXT(40))"
    cn.Execute "CREATE INDEX idxEntriesDate ON Entries (ProdDate)"
    cn.Execute "CREATE INDEX idxEntriesSPK ON Entries (SPKNo)"
    cn.Execute "CREATE INDEX idxWorkOrdersStatus ON WorkOrders (Status)"
End Sub

Private Sub Exec(ByVal sql As String, ParamArray args() As Variant)
    MakeCommand(cn, sql, args).Execute
End Sub

Private Sub AddReferenceData()
    Dim i As Long, v As Variant
    For i = 1 To 4
        Exec "INSERT INTO Lines VALUES (?, ?, ?)", "INJ-" & i, "Injection " & i, i
    Next i
    For Each v In Array( _
        Array("BK-12", "Bucket 12 L", "pcs", 120), Array("DT-05", "Dustbin 5 L", "pcs", 140), _
        Array("FC-10", "Food container 1 L", "pcs", 360), Array("HG-10", "Hanger, pack of 10", "pack", 300), _
        Array("CH-01", "Plastic chair", "pcs", 60), Array("BS-40", "Basin 40 cm", "pcs", 150))
        Exec "INSERT INTO Products VALUES (?, ?, ?, ?)", v(0), v(1), v(2), v(3)
    Next v
    Dim names As Variant
    names = Array("Andi", "Budi", "Citra", "Dewi", "Eko", "Fajar", "Gita", "Hadi", "Indra", "Joko", "Kurnia", "Lestari")
    For i = 0 To 11
        Exec "INSERT INTO Operators VALUES (?, ?, ?, ?)", names(i), "INJ-" & (i \ 3 + 1), (i Mod 3) + 1, True
    Next i
    i = 0
    For Each v In Array("Short shot", "Flash", "Sink mark", "Color off", "Crack", "Other")
        i = i + 1: Exec "INSERT INTO Reasons VALUES (?, ?, ?)", "Reject", v, i
    Next v
    i = 0
    For Each v In Array("Mold change", "Breakdown", "Waiting material", "Cleaning", "Power cut", "Other")
        i = i + 1: Exec "INSERT INTO Reasons VALUES (?, ?, ?)", "Downtime", v, i
    Next v
End Sub

Private Function RateOf(ByVal code As String) As Long
    Select Case code
        Case "BK-12": RateOf = 120
        Case "DT-05": RateOf = 140
        Case "FC-10": RateOf = 360
        Case "HG-10": RateOf = 300
        Case "CH-01": RateOf = 60
        Case "BS-40": RateOf = 150
    End Select
End Function

Private Function NewSpkNo(ByVal issued As Date) As String
    If Format(issued, "yymm") <> spkMonth Then spkMonth = Format(issued, "yymm"): spkCount = 0
    spkCount = spkCount + 1
    NewSpkNo = "SPK-" & spkMonth & "-" & Format(spkCount, "000")
End Function

Private Sub StartSpk(ByRef L As LineState, ByVal issued As Date)
    Dim days As Long
    L.product = L.products(L.nextProduct)
    L.nextProduct = (L.nextProduct + 1) Mod (UBound(L.products) + 1)
    L.rate = RateOf(L.product)
    days = 3 + Int(Rnd * 4)
    L.target = Application.WorksheetFunction.MRound(L.rate * 24 * 0.8 * days, 500)
    L.done = 0
    L.spk = NewSpkNo(issued)
    Exec "INSERT INTO WorkOrders (SPKNo, IssuedAt, LineID, ProductCode, TargetQty, DueDate, Status, IssuedBy) VALUES (?, ?, ?, ?, ?, ?, ?, ?)", _
         L.spk, issued, L.id, L.product, L.target, Int(issued) + days + 1, "Open", "PPIC"
End Sub

Private Function Pick(ByVal options As Variant, ByVal weights As Variant) As String
    Dim r As Double, i As Long, acc As Double
    r = Rnd
    For i = 0 To UBound(options)
        acc = acc + weights(i)
        If r < acc Then Pick = options(i): Exit Function
    Next i
    Pick = options(UBound(options))
End Function

Private Sub Simulate(ByVal untilTime As Date)
    Rnd -1: Randomize 7
    Dim lines(1 To 4) As LineState, i As Long
    lines(1).id = "INJ-1": lines(1).products = Array("BK-12", "DT-05")
    lines(2).id = "INJ-2": lines(2).products = Array("FC-10", "HG-10")
    lines(3).id = "INJ-3": lines(3).products = Array("CH-01", "BS-40")
    lines(4).id = "INJ-4": lines(4).products = Array("BS-40", "DT-05", "BK-12")

    Dim ops As Variant
    ops = Array("Andi", "Budi", "Citra", "Dewi", "Eko", "Fajar", "Gita", "Hadi", "Indra", "Joko", "Kurnia", "Lestari")

    Dim firstDay As Date, lastDay As Date, d As Date, s As Integer, slot As Integer, t As Date
    lastDay = ProdDateOf(untilTime)
    firstDay = lastDay - 44
    Dim good As Long, rej As Long, dt As Long, dtReason As String, rejReason As String, raw As Double, rejRate As Double, eff As Double
    Dim stopAll As Boolean, firstOfSpk As Boolean

    For i = 1 To 4
        StartSpk lines(i), firstDay - 1 + TimeSerial(9, 0, 0)
    Next i

    For d = firstDay To lastDay
        For s = 1 To 3
            For slot = 1 To 4
                t = ShiftStart(d, s) + TimeSerial(slot * 2, 0, 0) - TimeSerial(0, Int(Rnd * 20), 0)
                If t > untilTime - TimeSerial(0, 5, 0) Then stopAll = True: Exit For
                For i = 1 To 4
                    firstOfSpk = False
                    If lines(i).spk = "" Then StartSpk lines(i), t - TimeSerial(2, 0, 0): firstOfSpk = True
                    If lines(i).done = 0 And lines(i).product <> lines(i).lastProduct And lines(i).lastProduct <> "" Then firstOfSpk = True

                    dt = 0: dtReason = ""
                    If firstOfSpk Then
                        dt = 45 + 5 * Int(Rnd * 10): dtReason = "Mold change"
                    ElseIf Rnd < 0.2 Then
                        dt = 10 + 5 * Int(Rnd * 10)
                        dtReason = Pick(Array("Breakdown", "Waiting material", "Cleaning", "Power cut", "Other"), Array(0.35, 0.3, 0.2, 0.1, 0.05))
                    End If
                    eff = 0.8 + Rnd * 0.14
                    raw = lines(i).rate * 2 * eff * (120 - dt) / 120
                    rejRate = 0.006 + Rnd * 0.02
                    rejReason = Pick(Array("Short shot", "Flash", "Sink mark", "Color off", "Crack"), Array(0.3, 0.25, 0.2, 0.15, 0.1))
                    If lines(i).id = "INJ-3" And d >= lastDay - 2 Then
                        rejRate = 0.045 + Rnd * 0.025: rejReason = "Sink mark"
                    End If
                    good = CLng(raw * (1 - rejRate))
                    rej = CLng(raw * rejRate)
                    If good > lines(i).target - lines(i).done Then good = lines(i).target - lines(i).done
                    Exec "INSERT INTO Entries (EnteredAt, ProdDate, Shift, LineID, OperatorName, SPKNo, ProductCode, QtyGood, QtyReject, " & _
                         "RejectReason, DowntimeMin, DowntimeReason, [Note], Cancelled, PC) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", _
                         t, d, s, lines(i).id, ops((i - 1) * 3 + s - 1), lines(i).spk, lines(i).product, good, rej, _
                         IIf(rej > 0, rejReason, Null), dt, IIf(dt > 0, dtReason, Null), Null, False, "LINE-PC-" & i
                    lines(i).done = lines(i).done + good
                    lines(i).lastProduct = lines(i).product
                    If lines(i).done >= lines(i).target Then
                        Exec "UPDATE WorkOrders SET Status = 'Done', ClosedAt = ? WHERE SPKNo = ?", t, lines(i).spk
                        lines(i).spk = ""
                    End If
                Next i
            Next slot
            If stopAll Then Exit For
        Next s
        If stopAll Then Exit For
    Next d

    ' The oldest running order is past its due date, and two orders are waiting their turn.
    Dim oldest As String
    oldest = cn.Execute("SELECT TOP 1 SPKNo FROM WorkOrders WHERE Status = 'Open' ORDER BY IssuedAt, SPKNo").Fields(0).Value
    Exec "UPDATE WorkOrders SET DueDate = ? WHERE SPKNo = ?", lastDay - 1, oldest
    StartQueued "INJ-1", "DT-05", untilTime
    StartQueued "INJ-4", "CH-01", untilTime
End Sub

Private Sub StartQueued(ByVal lineId As String, ByVal product As String, ByVal untilTime As Date)
    Dim issued As Date
    issued = ProdDateOf(untilTime) + TimeSerial(8, 0, 0)
    If issued > untilTime Then issued = untilTime - TimeSerial(1, 0, 0)
    Exec "INSERT INTO WorkOrders (SPKNo, IssuedAt, LineID, ProductCode, TargetQty, DueDate, Status, IssuedBy) VALUES (?, ?, ?, ?, ?, ?, ?, ?)", _
         NewSpkNo(issued), issued, lineId, product, 5000, Int(issued) + 7, "Open", "PPIC"
End Sub
